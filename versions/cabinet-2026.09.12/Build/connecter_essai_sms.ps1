# Configuration initiale reservee a une session Windows d'essai vierge.
[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)][string]$RacineNas,
    [Parameter(Mandatory=$true)][string]$UrlService
)
. (Join-Path $PSScriptRoot 'outils_installation.ps1')
if ($env:OS -ne 'Windows_NT') { throw 'Poste Windows requis.' }
$destination=Join-Path $env:APPDATA 'CabinetCardio'
if (Test-Path -LiteralPath $destination) { throw 'Session deja configuree. Utilisez un autre profil Windows pour le test.' }
$uri=$null
if (-not [Uri]::TryCreate($UrlService,[UriKind]::Absolute,[ref]$uri) -or $uri.Scheme -ne 'https' -or
    $uri.UserInfo -or $uri.Query -or $uri.Fragment -or $UrlService -match '[\r\n]') { throw 'Adresse HTTPS du service d essai incorrecte.' }
if ($RacineNas -notmatch '^\\\\[^\\]+\\[^\\]+' -or $RacineNas -match '[\r\n]' -or
    -not (Test-Path -LiteralPath (Join-Path $RacineNas 'Config\config.ini') -PathType Leaf)) { throw 'Partage d essai non initialise.' }
$base=$uri.AbsoluteUri.TrimEnd('/')
$secret=Read-Host 'Jeton NAS du compte essai-sms, jamais une cle OVHcloud' -AsSecureString
$ptr=[Runtime.InteropServices.Marshal]::SecureStringToBSTR($secret)
try { $jeton=[Runtime.InteropServices.Marshal]::PtrToStringBSTR($ptr) }
finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($ptr) }
try {
    if ($jeton -notmatch '^[A-Za-z0-9_-]{32,}$') { throw 'Jeton invalide.' }
    $rep=Invoke-RestMethod -Method Post -Uri ($base+'/v1/rpc') -Headers @{Authorization=('Bearer '+$jeton)} -ContentType 'application/json' -Body '{"operation":"whoami"}' -MaximumRedirection 0 -TimeoutSec 15
    $compte=$rep.result
    if ($compte.ID -ne 'essai-sms' -or $compte.mode_sms -ne 'simulation' -or $compte.protocole -ne 2 -or
        'secretariat' -notin $compte.roles) { throw 'Compte essai-sms en simulation requis.' }
    $temp=Join-Path $env:APPDATA ('CabinetCardio-essai-'+[guid]::NewGuid().ToString('N'))
    [void][IO.Directory]::CreateDirectory($temp)
    try {
        $utf8=New-Object Text.UTF8Encoding($false)
        $tokenPath=Join-Path $temp 'service.token'
        [IO.File]::WriteAllText($tokenPath,'',$utf8)
        Proteger-FichierLocal $tokenPath
        [IO.File]::WriteAllText($tokenPath,$jeton,$utf8)
        [IO.File]::WriteAllText((Join-Path $temp 'service.url'),$base,$utf8)
        [IO.File]::WriteAllText((Join-Path $temp 'chemin.txt'),$RacineNas.TrimEnd('\'),$utf8)
        [IO.Directory]::Move($temp,$destination)
    } finally {
        if (Test-Path -LiteralPath $temp) { Remove-Item -LiteralPath $temp -Recurse -Force }
    }
} finally { $jeton=$null }
Write-Host 'Session d essai connectee. Lancez Installer.cmd avec le profil Secretariat et le partage d essai.'
