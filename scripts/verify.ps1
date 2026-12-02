[CmdletBinding()]
param(
    [ValidateSet('Build','Fast','Full')][string]$Mode = 'Fast',
    [string]$Filter,
    [string]$Configuration = 'Debug',
    [string]$Platform = 'x64',
    [switch]$NoRestore,
    [string]$EvidenceRoot = '_evidence',
    [string]$WorkRoot = $(if ($env:LOCALAPPDATA) { Join-Path $env:LOCALAPPDATA 'cpdf-ci' } else { 'C:\cpdf-ci' })
)

# ---------------------------------------------------------------------------
# verify.ps1 - Unico gate de verificacion (Build | Fast | Full)
# Exit codes: 0 OK | 1 Build fallo | 2 Tests fallaron / infraestructura
#             3 Regresion vs baseline / suite reducida / sin baseline / historial duplicado
#             4 Tooling o workspace invalido
# ---------------------------------------------------------------------------

$ErrorActionPreference = 'Stop'

$repo     = Split-Path -Parent $PSScriptRoot
$xllProj  = Join-Path $repo 'ConversorPDF.XLL\ConversorPDF.XLL.csproj'
$testProj = Join-Path $repo 'ConversorPDF.Tests\ConversorPDF.Tests.csproj'
$baseline = Join-Path $repo 'tests\baseline\test_baseline.txt'

$runStart = Get-Date
$stamp    = $runStart.ToString('yyyyMMdd-HHmmss')
$evDir    = Join-Path $repo (Join-Path $EvidenceRoot $stamp)
New-Item -ItemType Directory -Force -Path $evDir | Out-Null
$buildLog = Join-Path $evDir 'build.log'
$testLog  = Join-Path $evDir 'test.log'
$trxPath  = Join-Path $evDir 'test.trx'
$summary  = Join-Path $evDir 'summary.md'

function Write-Step([string]$text, [string]$color = 'Cyan') {
    Write-Host $text -ForegroundColor $color
}

function Get-GitExe {
    $cmd = Get-Command git -ErrorAction SilentlyContinue
    if ($cmd) { return $cmd.Source }
    $candidates = New-Object System.Collections.Generic.List[string]
    if ($env:ProgramFiles) { $candidates.Add((Join-Path $env:ProgramFiles 'Git\cmd\git.exe')) }
    if (${env:ProgramFiles(x86)}) { $candidates.Add((Join-Path ${env:ProgramFiles(x86)} 'Git\cmd\git.exe')) }
    if ($env:LOCALAPPDATA) { $candidates.Add((Join-Path $env:LOCALAPPDATA 'Programs\Git\cmd\git.exe')) }
    foreach ($c in $candidates) { if (Test-Path $c) { return $c } }
    return $null
}

function Get-RepoHead([string]$root) {
    $git = Get-GitExe
    if ($git) {
        $sha = (& $git -C $root rev-parse --short HEAD 2>$null)
        if ($LASTEXITCODE -eq 0 -and $sha) { return ([string]$sha).Trim() }
    }
    $gitDir   = Join-Path $root '.git'
    $headFile = Join-Path $gitDir 'HEAD'
    if (-not (Test-Path $headFile)) { return 'no-git' }
    $head = (Get-Content -LiteralPath $headFile -Raw).Trim()
    if ($head -notmatch '^ref:\s*(.+)$') { return $head }
    $ref     = $Matches[1]
    $refFile = Join-Path $gitDir ($ref -replace '/', '\')
    if (Test-Path $refFile) {
        $sha = (Get-Content -LiteralPath $refFile -Raw).Trim()
        return ('{0} ({1})' -f $sha, $ref)
    }
    $packed = Join-Path $gitDir 'packed-refs'
    if (Test-Path $packed) {
        $hit = Select-String -LiteralPath $packed -Pattern ([regex]::Escape($ref) + '$') | Select-Object -First 1
        if ($hit) { return ('{0} ({1} packed)' -f $hit.Line.Split(' ')[0], $ref) }
    }
    return ($ref + ' (unresolved)')
}

function Get-RepoDirty([string]$root) {
    $git = Get-GitExe
    if (-not $git) { return 'unknown' }
    $lines = @(& $git -C $root status --porcelain 2>$null)
    if ($LASTEXITCODE -ne 0) { return 'unknown' }
    return $lines.Count
}

function Read-Baseline([string]$path) {
    $result = [pscustomobject]@{ Total = 0; Failures = @() }
    if (-not (Test-Path $path)) { return $result }
    foreach ($line in @(Get-Content -LiteralPath $path)) {
        if ($line -match '^\s*TOTAL\s*:\s*(\d+)') { $result.Total = [int]$Matches[1] }
        if ($line -like 'FAILED *') { $result.Failures += $line.Substring(7).Trim() }
    }
    return $result
}

# --- Precondiciones ---------------------------------------------------------
if (-not (Get-Command dotnet -ErrorAction SilentlyContinue)) {
    Write-Step 'ERROR: dotnet no encontrado en PATH' 'Red'
    exit 4
}
if (-not (Test-Path $xllProj) -or -not (Test-Path $testProj)) {
    Write-Step 'ERROR: workspace invalido (faltan ConversorPDF.XLL.csproj o ConversorPDF.Tests.csproj)' 'Red'
    exit 4
}
if ($repo -match 'OneDrive') {
    Write-Step 'AVISO: repo dentro de OneDrive. Riesgo de locks con MSBuild/VSTest.' 'Yellow'
}

$head       = Get-RepoHead $repo
$dirtyCount = Get-RepoDirty $repo

# --- 1. Build XLL -----------------------------------------------------------
Write-Step "[1/3] Build XLL ($Configuration/$Platform)" 'Cyan'
$buildXll = @('build', $xllProj, '-c', $Configuration, "-p:Platform=$Platform", '-v:m')
if ($NoRestore) { $buildXll += '--no-restore' }

$ErrorActionPreference = 'Continue'
$outXll = & dotnet @buildXll 2>&1
$xllExit = $LASTEXITCODE
$ErrorActionPreference = 'Stop'
$outXll | Out-File -FilePath $buildLog -Encoding ASCII
$outXll | ForEach-Object { Write-Host $_ }

if ($xllExit -ne 0) {
    Write-Step 'BUILD_FAILED: la compilacion del XLL fallo (ver build.log)' 'Red'
    exit 1
}

# --- 2. Build tests ---------------------------------------------------------
Write-Step "[2/3] Build tests ($Configuration/$Platform)" 'Cyan'
$buildTests = @('build', $testProj, '-c', $Configuration, "-p:Platform=$Platform", '--no-dependencies', '-v:m')
if ($NoRestore) { $buildTests += '--no-restore' }

$ErrorActionPreference = 'Continue'
$outTests = & dotnet @buildTests 2>&1
$testsExit = $LASTEXITCODE
$ErrorActionPreference = 'Stop'
$outTests | Out-File -FilePath $buildLog -Append -Encoding ASCII
$outTests | ForEach-Object { Write-Host $_ }

if ($testsExit -ne 0) {
    Write-Step 'BUILD_FAILED: la compilacion del proyecto de tests fallo (ver build.log)' 'Red'
    exit 1
}

# Precondicion de cierre: validar integridad mecanica (duplicados, huecos u orden) de ## Ronda en todos los modos (Build/Fast/Full).
$historyDup = $false
$auditClosurePath = Join-Path $repo 'scripts\audit-closure.ps1'
if (Test-Path -LiteralPath $auditClosurePath) {
    $ErrorActionPreference = 'Continue'
    & (Join-Path $PSHOME 'powershell.exe') -NoProfile -ExecutionPolicy Bypass -File $auditClosurePath *> $null
    $closureExit = $LASTEXITCODE
    $ErrorActionPreference = 'Stop'
    $historyDup = ($closureExit -eq 3)   # exit 1 = deuda historica (SIN_EVIDENCIA), no bloqueante
}

if ($Mode -eq 'Build') {
    $buildVerdict = if ($historyDup) { 'HISTORY_DUP' } else { 'PASS' }
    $buildExit    = if ($historyDup) { 3 } else { 0 }
    $buildSummary = @(
        '# Verificacion Build - ' + (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'),
        '',
        '- Configuracion: ' + $Configuration + '/' + $Platform,
        '- HEAD: ' + $head,
        '- Working tree: ' + $dirtyCount + ' archivo(s) con cambios',
        '- Build XLL: OK',
        '- Build tests: OK',
        '- Veredicto: ' + $buildVerdict,
        '- Evidencia: ' + $evDir
    )
    if ($historyDup) {
        $buildSummary += ''
        $buildSummary += '## Notas'
        $buildSummary += '- Historial no integro (duplicados, huecos u orden) en implementation_plan.md/walkthrough.md: cierre no certificable.'
    }
    $buildSummary | Set-Content -LiteralPath $summary -Encoding ASCII
    if ($historyDup) {
        Write-Step ('VEREDICTO: HISTORY_DUP (historial no integro). Evidencia: ' + $evDir) 'Red'
    } else {
        Write-Step ('Build OK. Evidencia: ' + $evDir) 'Green'
    }
    exit $buildExit
}

# --- 3. Tests ---------------------------------------------------------------
# Raiz corta mediante junction en ruta escribible por el usuario para evitar el limite de 260 caracteres de VSTest/xUnit.
$testProjRun = $testProj
$evDirRun    = $evDir
if ($WorkRoot) {
    try {
        if (-not (Test-Path -LiteralPath $WorkRoot)) {
            New-Item -ItemType Junction -Path $WorkRoot -Target $repo -ErrorAction Stop | Out-Null
        }
        else {
            $existing = Get-Item -LiteralPath $WorkRoot -Force -ErrorAction Stop
            $targets  = @($existing.Target)
            $repoNorm = $repo.TrimEnd('\')
            $matchesRepo = @($targets | Where-Object { $_ -and $_.TrimEnd('\') -ieq $repoNorm })
            if ($matchesRepo.Count -eq 0) {
                Write-Step ("ERROR: WorkRoot '{0}' ya existe y no apunta a '{1}'. Use -WorkRoot <ruta corta escribible>." -f $WorkRoot, $repo) 'Red'
                exit 4
            }
        }
        $testProjRun = Join-Path $WorkRoot 'ConversorPDF.Tests\ConversorPDF.Tests.csproj'
        $evDirRun    = Join-Path $WorkRoot (Join-Path $EvidenceRoot $stamp)
    }
    catch {
        Write-Step ("ERROR: no se pudo preparar WorkRoot '{0}': {1}. Use -WorkRoot <ruta corta escribible>." -f $WorkRoot, $_.Exception.Message) 'Red'
        exit 4
    }
}

Write-Step "[3/3] Tests ($Mode)" 'Cyan'
$testArgs = @(
    'test', $testProjRun,
    '-c', $Configuration,
    "-p:Platform=$Platform",
    '--no-build',
    '--logger', 'trx;LogFileName=test.trx',
    '--results-directory', $evDirRun
)
if ($Filter) { $testArgs += @('--filter', $Filter) }

$ErrorActionPreference = 'Continue'
$outTest = & dotnet @testArgs 2>&1
$testExit = $LASTEXITCODE
$ErrorActionPreference = 'Stop'
$outTest | Out-File -FilePath $testLog -Encoding ASCII
$outTest | ForEach-Object { Write-Host $_ }

if (-not (Test-Path $trxPath)) {
    Write-Step ('INFRA_ERROR: no se genero TRX en ' + $trxPath) 'Red'
    exit 2
}
if ((Get-Item -LiteralPath $trxPath).LastWriteTime -lt $runStart.AddSeconds(-2)) {
    Write-Step 'INFRA_ERROR: el TRX es anterior a esta ejecucion (stale)' 'Red'
    exit 2
}

[xml]$doc = Get-Content -LiteralPath $trxPath
$results = @($doc.SelectNodes("//*[local-name()='UnitTestResult']"))
$failedNames = @($results | Where-Object { $_.outcome -eq 'Failed' } | ForEach-Object { [string]$_.testName })
$passedCount = @($results | Where-Object { $_.outcome -eq 'Passed' }).Count
$skippedCount = @($results | Where-Object { $_.outcome -eq 'NotExecuted' }).Count
$total = $results.Count

$base = Read-Baseline $baseline
$regressions = @($failedNames | Where-Object { $base.Failures -notcontains $_ })
# Certificacion Full: exigir presencia efectiva de pruebas xUnit ademas del conteo minimo del baseline.
$xunitRuns = @($results | Where-Object { $_.testName -match 'AsignaturasExcelExporterTests|SemestresExcelExporterTests' }).Count
$missingXunit = ($Mode -eq 'Full' -and $xunitRuns -eq 0)
$belowBaseline = ($base.Total -gt 0 -and $total -lt $base.Total)
$suiteShrunk = $belowBaseline -or $missingXunit

# --- Veredicto --------------------------------------------------------------
$verdict = 'PASS'
$exitCode = 0
$notes = @()

# Priorizar HISTORY_DUP para que no quede enmascarado por SUITE_SHRUNK o REGRESSION.
if ($historyDup) {
    $verdict = 'HISTORY_DUP'
    $exitCode = 3
    $notes += 'Historial no integro (duplicados, huecos u orden) en implementation_plan.md/walkthrough.md: cierre no certificable.'
}
elseif ($total -eq 0) {
    $verdict = 'INFRA_ERROR'
    $exitCode = 2
    $notes += 'El TRX no contiene resultados ejecutados: el test host no corrio la suite.'
}
elseif ($Mode -eq 'Full' -and -not (Test-Path $baseline)) {
    $verdict = 'NO_BASELINE'
    $exitCode = 3
    $notes += 'Full exige baseline: sin tests/baseline/test_baseline.txt no se puede certificar nada.'
}
elseif ($Mode -eq 'Full' -and $suiteShrunk) {
    $verdict = 'SUITE_SHRUNK'
    $exitCode = 3
    if ($missingXunit) {
        $notes += 'El TRX de Full no contiene pruebas xUnit (AsignaturasExcelExporterTests/SemestresExcelExporterTests). Ejecucion no certificable.'
    }
    if ($belowBaseline) {
        $notes += ('La suite se redujo: {0} pruebas ejecutadas vs {1} del baseline. Ejecucion no certificable.' -f $total, $base.Total)
    }
}
elseif ($regressions.Count -gt 0) {
    $verdict = 'REGRESSION'
    $exitCode = 3
}
elseif ($testExit -ne 0 -and $failedNames.Count -eq 0) {
    $verdict = 'INFRA_ERROR'
    $exitCode = 2
    $notes += 'dotnet test fallo sin pruebas marcadas como Failed: fallo de infraestructura.'
}
elseif ($Mode -eq 'Fast' -and $testExit -ne 0) {
    $verdict = 'RED'
    $exitCode = 2
}

# --- Resumen ----------------------------------------------------------------
$summaryLines = New-Object System.Collections.Generic.List[string]
$summaryLines.Add('# Verificacion ' + $Mode + ' - ' + (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'))
$summaryLines.Add('')
$summaryLines.Add('- Modo: ' + $Mode)
$summaryLines.Add('- Configuracion: ' + $Configuration + '/' + $Platform)
$summaryLines.Add('- Filtro: ' + $(if ($Filter) { $Filter } else { '<todos>' }))
$summaryLines.Add('- HEAD: ' + $head)
$summaryLines.Add('- Working tree: ' + $dirtyCount + ' archivo(s) con cambios')
$summaryLines.Add('- Total: ' + $total + ' | Passed: ' + $passedCount + ' | Failed: ' + $failedNames.Count + ' | Skipped: ' + $skippedCount)
$summaryLines.Add('- WorkRoot: ' + $(if ($WorkRoot) { $WorkRoot } else { '<repo>' }) + ' | xUnit clave detectados: ' + $xunitRuns)
$summaryLines.Add('- Baseline: total ' + $base.Total + ' | fallos conocidos ' + $base.Failures.Count)
$summaryLines.Add('- Suite reducida: ' + $(if ($suiteShrunk) { 'SI' } else { 'NO' }))
$summaryLines.Add('- Regresiones: ' + $regressions.Count)
$summaryLines.Add('- Veredicto: ' + $verdict)
$summaryLines.Add('- Evidencia: ' + $evDir)
$summaryLines.Add('')
$summaryLines.Add('## Fallos (' + $failedNames.Count + ')')
if ($failedNames.Count -gt 0) { foreach ($f in $failedNames) { $summaryLines.Add('- ' + $f) } }
else { $summaryLines.Add('- ninguno') }
$summaryLines.Add('')
$summaryLines.Add('## Regresiones no presentes en baseline (' + $regressions.Count + ')')
if ($regressions.Count -gt 0) { foreach ($r in $regressions) { $summaryLines.Add('- ' + $r) } }
else { $summaryLines.Add('- ninguna') }
if ($notes.Count -gt 0) {
    $summaryLines.Add('')
    $summaryLines.Add('## Notas')
    foreach ($n in $notes) { $summaryLines.Add('- ' + $n) }
}

$summaryLines | Set-Content -LiteralPath $summary -Encoding ASCII

$color = switch ($verdict) {
    'PASS'  { 'Green' }
    'RED'   { 'Yellow' }
    default { 'Red' }
}
Write-Step ('VEREDICTO: ' + $verdict) $color
Write-Step ('Evidencia: ' + $evDir) 'Green'

exit $exitCode
