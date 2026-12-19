function Install-Addons([string]$Source, [string]$Payload, [string]$StagePath) {
    $bundle = Join-Path $Source 'addons'
    if (Test-Path -LiteralPath (Join-Path $bundle 'origin\site\origin_pro_mcp\server.py') -PathType Leaf) {
        Write-Host '[1/3] Using bundled WPS Office, MATLAB and Origin connectors.'
        Copy-Item -LiteralPath $bundle -Destination $Payload -Recurse
        return
    }

    Write-Host '[1/3] Fetching the three additional upstream connectors.'
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $addons = Join-Path $Payload 'addons'
    $matlab = Join-Path $addons 'matlab'
    $origin = Join-Path $addons 'origin'
    [void][IO.Directory]::CreateDirectory($matlab)
    [void][IO.Directory]::CreateDirectory($origin)
    $deploy = Join-Path $Source 'deploy'
    $node = Join-Path $Payload 'runtime\node\node.exe'
    $npm = Join-Path $Payload 'runtime\node\node_modules\npm\bin\npm-cli.js'
    $python = Join-Path $Payload 'runtime\python\python.exe'

    $matlabUri = 'https://github.com/matlab/matlab-mcp-server/releases/download/v0.16.2/matlab-mcp-server-windows-x64.exe'
    Get-VerifiedZip $matlabUri '22c1c2bf06629dbff0f0f61c07ee95b3f9a09b622ec798dc97ad3406514b4f0a' (Join-Path $matlab 'matlab-mcp-server-windows-x64.exe')

    $wpsRev = 'a82533662268b3245f93d8685bc45dffede048b6'
    $wpsZip = Join-Path $StagePath 'wps.zip'
    Invoke-WebRequest -Uri "https://codeload.github.com/lc2panda/wps-skills/zip/$wpsRev" -UseBasicParsing -TimeoutSec 120 -OutFile $wpsZip
    [IO.Compression.ZipFile]::ExtractToDirectory($wpsZip, $StagePath)
    $wpsSrc = Join-Path $StagePath "wps-skills-$wpsRev\wps-office-mcp"
    $wps = Join-Path $addons 'wps-office'
    [IO.Directory]::Move($wpsSrc, $wps)
    Copy-Item -LiteralPath (Join-Path $StagePath "wps-skills-$wpsRev\LICENSE") -Destination $wps
    Invoke-Checked $python @('-I','-B',(Join-Path $deploy 'apply-wps-patch.py'),$wps,(Join-Path $deploy 'wps-office.patch'))
    Push-Location -LiteralPath $wps
    try {
        Invoke-Checked $node @($npm,'ci','--ignore-scripts','--no-audit','--no-fund','--registry=https://registry.npmjs.org','--cache',(Join-Path $StagePath 'npm-cache'))
        Invoke-Checked $node @((Join-Path $wps 'node_modules\typescript\bin\tsc'))
        Invoke-Checked $node @($npm,'prune','--omit=dev','--ignore-scripts','--no-audit','--no-fund','--offline','--cache',(Join-Path $StagePath 'npm-cache'))
    } finally { Pop-Location }

    $pipMeta = Invoke-RestMethod -Uri 'https://pypi.org/pypi/pip/25.3/json' -TimeoutSec 30
    $pipInfo = @($pipMeta.urls | Where-Object { $_.filename -eq 'pip-25.3-py3-none-any.whl' })
    if ($pipInfo.Count -ne 1 -or ([Uri]$pipInfo[0].url).Host -ne 'files.pythonhosted.org') {
        throw 'Missing official pip wheel.'
    }
    $pipWheel = Join-Path $StagePath $pipInfo[0].filename
    Get-VerifiedZip $pipInfo[0].url $pipInfo[0].digests.sha256 $pipWheel
    $originSite = Join-Path $origin 'site'
    Invoke-Checked $python @('-I','-B',(Join-Path $deploy 'run-pip.py'),$pipWheel,
        '--isolated','--disable-pip-version-check','install','--index-url','https://pypi.org/simple',
        '--no-cache-dir','--only-binary=:all:','--no-compile','--require-hashes',
        '--target',$originSite,'-r',(Join-Path $deploy 'origin-wheels.lock'))
    Copy-Item -LiteralPath (Join-Path $deploy 'run-origin.py') -Destination (Join-Path $origin 'run.py')
}
