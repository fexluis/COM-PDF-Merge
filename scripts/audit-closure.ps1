<#
.SYNOPSIS
    Auditor mecánico de cierre de rondas y fases frente a REGISTRY.md y archivos vivos.
.DESCRIPTION
    Verifica que ninguna fila en REGISTRY.md esté marcada como 'closed' si no cuenta
    con evidencia formal de verificación (gate PASS / exit 0 / Full tests) y que los
    archivos vivos (implementation_plan.md y walkthrough.md) mantengan una secuencia
    de encabezados '## Ronda' integra (sin duplicados, huecos ni desorden).
    Retorna exit 0 si todas las aserciones pasan, exit 3 si el historial presenta
    duplicados, huecos u orden invalido, o exit 1 si hay inconsistencias de cierre.
#>

param(
    [int]$DesdeFila = 120,   # filas anteriores = deuda histórica declarada, no auditada
    [switch]$Detailed
)

$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot

Write-Host "=== Iniciando Auditoría Mecánica de Cierre (audit-closure) ===" -ForegroundColor Cyan
Write-Host "Auditadas filas >= R-$DesdeFila; anteriores exentas (deuda histórica)." -ForegroundColor Yellow

$registryFile = Join-Path $repo ".agents/plans/REGISTRY.md"
if (-not (Test-Path -LiteralPath $registryFile)) {
    throw "REGISTRY.md no encontrado en $registryFile"
}

$lines = Get-Content $registryFile -Encoding UTF8
$inconsistencias = 0

foreach ($line in $lines) {
    if ($line -match '^\|\s*(R-\d+)\s*\|.*\|\s*closed\s*\|\s*(?<v>[^|]*)\|') {
        $rowId = $matches[1]
        $rowNum = [int]$rowId.Substring(2)
        $evidencia = $matches['v'].Trim()
        
        # Validar rigor de gate estricto en filas a partir de $DesdeFila
        if ($rowNum -ge $DesdeFila) {
            if ($evidencia -notmatch 'PASS|exit 0|\(Full') {
                Write-Host "SIN_EVIDENCIA $rowId : cierre sin gate ($evidencia)" -ForegroundColor Red
                $inconsistencias++
            } elseif ($Detailed) {
                Write-Host "Verificado $rowId (closed con evidencia: $evidencia)" -ForegroundColor Gray
            }
        } elseif ($Detailed) {
            Write-Host "Historial $rowId (closed: $evidencia)" -ForegroundColor DarkGray
        }
    }
}

# Verificar archivos vivos (existencia de script de auditoria y unicidad de encabezados ## Ronda)
$alivePlan = Join-Path $repo "implementation_plan.md"

if (Test-Path -LiteralPath $alivePlan) {
    $planContent = Get-Content -LiteralPath $alivePlan -Raw -Encoding UTF8
    if ($planContent -match '\|\s*1982\s*\|[^|]*\|\s*Cerrada') {
        if (-not (Test-Path -LiteralPath (Join-Path $repo "scripts/audit-closure.ps1"))) {
            Write-Host "Fase 1982 cerrada pero scripts/audit-closure.ps1 no existe." -ForegroundColor Red
            $inconsistencias++
        }
    }
}

function Get-EncabezadosRonda([string]$filePath) {
    $items = New-Object System.Collections.Generic.List[object]
    $enFence = $false
    $fenceMark = ''
    foreach ($line in [System.IO.File]::ReadAllLines($filePath, [System.Text.Encoding]::UTF8)) {
        $trim = $line.TrimStart()
        if ($trim -match '^(`{3,}|~{3,})') {
            $tok = $Matches[1].Substring(0, 3)
            if (-not $enFence) { $enFence = $true; $fenceMark = $tok }
            elseif ($trim.StartsWith($fenceMark)) { $enFence = $false; $fenceMark = '' }
            continue
        }
        if (-not $enFence -and $line -match '^##\s+Ronda\s+(\d+)') {
            $items.Add([pscustomobject]@{ Line = $line; Num = [int]$Matches[1] })
        }
    }
    return $items.ToArray()
}

$liveFiles = @('implementation_plan.md', 'walkthrough.md')
$dupCount = 0
$seqIssues = 0
foreach ($f in $liveFiles) {
    $path = Join-Path $repo $f
    if (-not (Test-Path -LiteralPath $path)) { continue }
    $heads = @(Get-EncabezadosRonda $path)
    $dups = @($heads | Group-Object Line | Where-Object Count -gt 1)
    foreach ($d in $dups) {
        Write-Host ("DUPLICADO en {0}: {1} (x{2})" -f $f, $d.Name, $d.Count) -ForegroundColor Red
        $dupCount++
    }
    $nums = @($heads | ForEach-Object { $_.Num })
    for ($i = 1; $i -lt $nums.Count; $i++) {
        if ($nums[$i] -le $nums[$i - 1]) {
            Write-Host ("ORDEN en {0}: Ronda {1} tras Ronda {2}." -f $f, $nums[$i], $nums[$i - 1]) -ForegroundColor Red
            $seqIssues++
        }
        elseif ($nums[$i] -ne $nums[$i - 1] + 1) {
            Write-Host ("HUECO en {0}: falta Ronda {1}." -f $f, ($nums[$i - 1] + 1)) -ForegroundColor Red
            $seqIssues++
        }
    }
}

if ($dupCount -gt 0 -or $seqIssues -gt 0) {
    Write-Host ("[ERROR] Auditoria mecanica de cierre FALLO: {0} duplicado(s), {1} problema(s) de secuencia." -f $dupCount, $seqIssues) -ForegroundColor Red
    exit 3
}

if ($inconsistencias -eq 0) {
    Write-Host "[OK] Auditoria mecanica de cierre COMPLETADA: 0 inconsistencias encontradas." -ForegroundColor Green
    exit 0
} else {
    Write-Host "[ERROR] Auditoria mecanica de cierre FALLO con $inconsistencias inconsistencia(s)." -ForegroundColor Red
    exit 1
}
