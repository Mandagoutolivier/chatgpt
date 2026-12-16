# Windows : controle du contrat VBA et du decodage COM, sans Office ni reseau.
$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot -Parent
$code=[IO.File]::ReadAllText((Join-Path $root 'Src/Commun/modServiceNas.bas'))
if ($code -match '(?i)\bhttp\.ResponseText\b' -or
    $code -notmatch 'modJson\.JsonParse\(ReponseUtf8\(http\)\)' -or
    $code -notmatch '(?s)http\.ResponseBody.*?flux\.Type = 1.*?flux\.Write octets.*?flux\.Position = 0.*?flux\.Type = 2.*?flux\.Charset = "utf-8".*?flux\.ReadText\(-1\)') {
    throw 'La reponse NAS doit etre decodee en UTF-8 depuis les octets avant le traitement JSON.'
}
if ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT) {
    Write-Host 'Contrat VBA valide. Cas ADODB reserves a Windows.'
    return
}
function Lire-ReponseTest([byte[]]$octets) {
    $flux=New-Object -ComObject ADODB.Stream
    try {
        $flux.Type=1
        $flux.Open()
        $flux.Write($octets)
        $flux.Position=0
        $flux.Type=2
        $flux.Charset='utf-8'
        $texte=$flux.ReadText(-1)
        if ($texte.Length -gt 0 -and $texte[0] -eq [char]0xFEFF){$texte=$texte.Substring(1)}
        return $texte
    } finally {
        if ($flux.State -ne 0){$flux.Close()}
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($flux)
    }
}
# Source ASCII compatible avec Windows PowerShell 5.1, donnees UTF-8 reelles.
$accent='Retrait au secr'+[char]0xE9+'tariat de 8h30 '+[char]0xE0+' 12h30'
$erreur=''+[char]0xC9+'chec de la v'+[char]0xE9+'rification du num'+[char]0xE9+'ro'
$utf8=[Text.UTF8Encoding]::new($true)
foreach ($json in @(('{"result":{"Texte":"'+$accent+'"}}'),('{"error":"'+$erreur+'"}'))) {
    foreach ($bom in @($false,$true)) {
        [byte[]]$body=$utf8.GetBytes($json)
        if ($bom){$body=$utf8.GetPreamble()+$body}
        $lu=Lire-ReponseTest $body
        if ($lu -cne $json){throw "Texte non conserve, BOM=$bom"}
        [void]($lu | ConvertFrom-Json)
    }
}
Write-Host 'PASS : contrat VBA et 4 reponses UTF-8 (succes et erreur, avec et sans BOM).'
