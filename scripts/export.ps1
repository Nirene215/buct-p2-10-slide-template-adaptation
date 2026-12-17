# Explicitly selected Windows export. No profile, no macros, no edits to the source.
param([Parameter(Mandatory=$true)][string]$Deck, [Parameter(Mandatory=$true)][string]$Pdf)
$ErrorActionPreference = 'Stop'
if (Test-Path -LiteralPath $Pdf) { throw 'Export needs a fresh target' }
$app = New-Object -ComObject PowerPoint.Application
$pres = $null
$prior = $app.AutomationSecurity
try {
    $app.AutomationSecurity = 3
    $pres = $app.Presentations.Open((Resolve-Path -LiteralPath $Deck).Path, -1, 0, 0)
    Write-Output ("PowerPoint " + $app.Version)
    $pres.SaveAs($Pdf, 32)
} finally {
    $app.AutomationSecurity = $prior
    if ($null -ne $pres) {
        $pres.Close()
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($pres)
    }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
}
