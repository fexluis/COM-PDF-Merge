#Requires -Version 5.1
<#
.SYNOPSIS
    Escritor idempotente (append-if-absent) para rondas nuevas en implementation_plan.md y walkthrough.md.
.DESCRIPTION
    Garantiza el invariante append-only + encabezado '## Ronda <N>' unico y monotonico:
    - Ignora bloques de codigo cercados (``` / ~~~) al inspeccionar encabezados '## Ronda'.
    - Verifica que el bloque inicie con '## Ronda <N>:' y contenga un unico encabezado de ronda (exit 3 si no).
    - Verifica monotonia estricta respecto a la ultima ronda existente en el archivo ($Ronda > ultima, exit 3 si no).
    - Rechaza la escritura con exit 3 si '## Ronda <N>' ya existe en el archivo destino.
    - Escribe en UTF-8 sin BOM preservando el fin de linea existente.
    - Revalida tras escribir; si detecta duplicados, revierte truncando al tamano original y sale con exit 3.
.PARAMETER File
    Ruta relativa al repo (ej. 'implementation_plan.md' o 'walkthrough.md').
.PARAMETER Block
    Contenido Markdown de la ronda a anexar.
.PARAMETER Ronda
    Numero global de la ronda (segun .agents/plans/REGISTRY.md).
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$File,
    [Parameter(Mandatory)][string]$Block,
    [Parameter(Mandatory)][int]$Ronda
)

$ErrorActionPreference = 'Stop'

function Get-EncabezadosRondaLineas([string[]]$lines) {
    $items = New-Object System.Collections.Generic.List[object]
    $enFence = $false
    $fenceMark = ''
    foreach ($line in $lines) {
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

$repo = Split-Path -Parent $PSScriptRoot
$path = Join-Path $repo $File
if (-not (Test-Path -LiteralPath $path)) {
    Write-Host ("ERROR: archivo destino no encontrado: {0}" -f $path) -ForegroundColor Red
    exit 4
}

$header = "## Ronda $Ronda"
$blockLines = @($Block -split "\r?\n")
$primeraLinea = ($blockLines | Where-Object { $_.Trim().Length -gt 0 -and $_.Trim() -ne '---' } | Select-Object -First 1)
if ($primeraLinea -notmatch ('^##\s+Ronda\s+' + $Ronda + '\s*:')) {
    Write-Host ("ERROR: el bloque no inicia con '## Ronda {0}:' (encontrado: '{1}')." -f $Ronda, $primeraLinea) -ForegroundColor Red
    exit 3
}

$encabezadosBloque = @(Get-EncabezadosRondaLineas $blockLines)
if ($encabezadosBloque.Count -ne 1) {
    Write-Host ("ERROR: el bloque debe contener exactamente un encabezado '## Ronda' fuera de fences (encontrados: {0})." -f $encabezadosBloque.Count) -ForegroundColor Red
    exit 3
}

$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
$encabezadosActuales = @(Get-EncabezadosRondaLineas ([System.IO.File]::ReadAllLines($path, $utf8NoBom)))
$previas = @($encabezadosActuales | ForEach-Object { $_.Num })
$ultima = if ($previas.Count -gt 0) { ($previas | Measure-Object -Maximum).Maximum } else { 0 }
if ($ultima -gt 0 -and $Ronda -le $ultima) {
    Write-Host ("ERROR: append no monotonico: Ronda {0} <= ultima Ronda {1} en {2}." -f $Ronda, $ultima, $File) -ForegroundColor Red
    exit 3
}

$existing = @($encabezadosActuales | Where-Object { $_.Num -eq $Ronda })
if ($existing.Count -gt 0) {
    Write-Host ("REFUSED: '{0}' ya existe en {1} ({2} ocurrencia(s))." -f $header, $File, $existing.Count) -ForegroundColor Red
    exit 3
}

$current = [System.IO.File]::ReadAllText($path, $utf8NoBom)
$eol = if ($current.Contains("`r`n")) { "`r`n" } else { "`n" }
$prefix = if ($current.Length -gt 0 -and -not $current.EndsWith("`n")) { $eol } else { '' }
$trimmedBlock = $Block.Trim()
$separator = if ($trimmedBlock.StartsWith('---')) { $eol } else { $eol + '---' + $eol + $eol }
$normalized = ($trimmedBlock -replace "`r?`n", $eol)

$originalLength = (Get-Item -LiteralPath $path).Length
[System.IO.File]::AppendAllText($path, ($prefix + $separator + $normalized + $eol), $utf8NoBom)

$afterHeads = @(Get-EncabezadosRondaLineas ([System.IO.File]::ReadAllLines($path, $utf8NoBom)))
$after = @($afterHeads | Group-Object Line | Where-Object Count -gt 1)
if ($after.Count -gt 0) {
    # Revertir: preservar el invariante append-only integro.
    $fs = [System.IO.File]::Open($path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Write)
    try { $fs.SetLength($originalLength) } finally { $fs.Dispose() }
    Write-Host ("INVARIANTE ROTO: escritura revertida en {0} ({1} duplicado(s))." -f $File, $after.Count) -ForegroundColor Red
    exit 3
}

exit 0
