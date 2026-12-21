$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
Set-StrictMode -Version 2
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)
$stage = $null

function Invoke-Checked([string]$File, [string[]]$Arguments) {
    & $File @Arguments
    if ($LASTEXITCODE -ne 0) { throw "Command failed ($LASTEXITCODE): $File" }
}

function Get-VerifiedZip([string]$Url, [string]$Expected, [string]$Target) {
    if ($Expected -notmatch '^[0-9a-fA-F]{64}$') { throw "No valid SHA-256 found: $Url" }
    Invoke-WebRequest -Uri $Url -OutFile $Target -UseBasicParsing -TimeoutSec 180
    $hash = [Security.Cryptography.SHA256]::Create()
    $stream = [IO.File]::OpenRead($Target)
    try { $actual = [BitConverter]::ToString($hash.ComputeHash($stream)).Replace('-', '') }
    finally { $stream.Dispose(); $hash.Dispose() }
    if ($actual -ine $Expected) {
        throw "Download checksum mismatch: $Url"
    }
}

try {
    if ($env:PROCESSOR_ARCHITECTURE -ne 'AMD64') { throw 'This installer requires native 64-bit PowerShell on Windows x64.' }
    if (-not $env:LOCALAPPDATA) { throw 'LOCALAPPDATA is missing.' }
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    $src = Split-Path -Parent $PSScriptRoot
    $version = '2.2.0-deploy.1'
    $homeDir = if ($env:CODEX_HOME) { $env:CODEX_HOME } else { Join-Path $env:USERPROFILE '.codex' }
    if (-not [IO.Path]::IsPathRooted($homeDir)) { throw 'CODEX_HOME must be an absolute path.' }

    $base = Join-Path $env:LOCALAPPDATA 'WpsAcademicMcp'
    [void](New-Item -ItemType Directory -Path $base -Force)
    $base = (Resolve-Path -LiteralPath $base).Path
    $destination = Join-Path $base $version
    $stageName = 'stage-' + [Guid]::NewGuid().ToString('N')
    $stage = Join-Path $base $stageName
    [void](New-Item -ItemType Directory -Path $stage)
    $payload = Join-Path $stage 'payload'
    [void](New-Item -ItemType Directory -Path $payload)

    $nodeRel = 'runtime\node\node.exe'
    $pyRel = 'runtime\python\python.exe'
    if (-not (Test-Path -LiteralPath $destination)) {
        foreach ($name in 'mathtype-wps','endnote-wps','skills','package.json','package-lock.json','test.cjs') {
            Copy-Item -LiteralPath (Join-Path $src $name) -Destination $payload -Recurse
        }

        if ((Test-Path -LiteralPath (Join-Path $src $nodeRel) -PathType Leaf) -and
            (Test-Path -LiteralPath (Join-Path $src $pyRel) -PathType Leaf) -and
            (Test-Path -LiteralPath (Join-Path $src 'node_modules\@modelcontextprotocol\sdk\package.json') -PathType Leaf)) {
            Write-Host '[1/3] Using bundled runtimes and dependencies.'
            foreach ($name in 'runtime','node_modules') {
                Copy-Item -LiteralPath (Join-Path $src $name) -Destination $payload -Recurse
            }
        } else {
            Write-Host '[1/3] Downloading official portable runtimes and locked npm dependencies.'
            Add-Type -AssemblyName System.IO.Compression.FileSystem
            $runtime = Join-Path $payload 'runtime'
            [void](New-Item -ItemType Directory -Path $runtime)
            $nodeVersion = 'v24.24.0'
            $nodeStem = "node-$nodeVersion-win-x64"
            $nodeZipName = "$nodeStem.zip"
            $nodeUrl = "https://nodejs.org/dist/$nodeVersion"
            $sums = Join-Path $stage 'SHASUMS256.txt'
            Invoke-WebRequest -Uri "$nodeUrl/SHASUMS256.txt" -OutFile $sums -UseBasicParsing -TimeoutSec 45
            $match = Select-String -LiteralPath $sums -Pattern ('^([0-9a-fA-F]{64})\s+\*?' + [Regex]::Escape($nodeZipName) + '$')
            if (@($match | Where-Object { $_ }).Count -ne 1) { throw 'Invalid Node.js checksum list.' }
            $nodeZip = Join-Path $stage $nodeZipName
            Get-VerifiedZip "$nodeUrl/$nodeZipName" $match.Matches[0].Groups[1].Value $nodeZip
            [IO.Compression.ZipFile]::ExtractToDirectory($nodeZip, $runtime)
            Rename-Item -LiteralPath (Join-Path $runtime $nodeStem) -NewName 'node'

            $pythonZip = Join-Path $stage 'python.zip'
            Get-VerifiedZip 'https://www.python.org/ftp/python/3.14.11/python-3.14.11-embed-amd64.zip' '52b9775fe08eb7344068fb2ea161482cd78fdccbbe921603271cd60aaaec5964' $pythonZip
            [IO.Compression.ZipFile]::ExtractToDirectory($pythonZip, (Join-Path $runtime 'python'))

            Push-Location -LiteralPath $payload
            try {
                Invoke-Checked (Join-Path $payload $nodeRel) @(
                    (Join-Path $runtime 'node\node_modules\npm\bin\npm-cli.js'),
                    'ci','--omit=dev','--ignore-scripts','--no-audit','--no-fund','--registry=https://registry.npmjs.org','--cache',(Join-Path $stage 'npm-cache'))
            } finally { Pop-Location }
        }

        . (Join-Path $PSScriptRoot 'addons.ps1')
        Install-Addons $src $payload $stage
        Write-Host '[2/3] Testing Python SQLite and MCP servers.'
        $env:ENDNOTE_PYTHON = Join-Path $payload $pyRel
        Invoke-Checked $env:ENDNOTE_PYTHON @('-I','-B','-c','import sqlite3, tomllib; assert sqlite3.connect('':memory:'').execute(''SELECT 1'').fetchone() == (1,)')
        Invoke-Checked (Join-Path $payload $nodeRel) @((Join-Path $payload 'test.cjs'))
        Invoke-Checked (Join-Path $payload $nodeRel) @((Join-Path $PSScriptRoot 'verify-addons.cjs'), $payload)
        [IO.Directory]::Move($payload, $destination)
    } else {
        Write-Host '[1/3] Found an existing installation of this bundle.'
        Write-Host '[2/3] Retesting MCP servers.'
        $env:ENDNOTE_PYTHON = Join-Path $destination $pyRel
        Invoke-Checked (Join-Path $destination $nodeRel) @((Join-Path $destination 'test.cjs'))
        Invoke-Checked (Join-Path $destination $nodeRel) @((Join-Path $PSScriptRoot 'verify-addons.cjs'), $destination)
    }

    Write-Host '[3/3] Installing the Skill and adding missing Codex MCP entries.'
    Invoke-Checked (Join-Path $destination $pyRel) @('-I','-B','-X','utf8',(Join-Path $PSScriptRoot 'configure.py'),$destination,$homeDir,$src)
    Write-Host 'Done. Restart Codex and invoke $chinese-thesis-writing.'
    Write-Host 'For document editing, WPS, MathType, EndNote, MATLAB and Origin must be installed and licensed separately as needed.'
    exit 0
} catch {
    Write-Host ('Installation failed: ' + $_.Exception.Message) -ForegroundColor Red
    exit 1
} finally {
    if ($stage -and (Test-Path -LiteralPath $stage)) {
        try {
            $resolved = (Resolve-Path -LiteralPath $stage).Path
            $info = Get-Item -LiteralPath $stage
            if ($resolved -eq (Join-Path $base $stageName) -and
                -not ($info.Attributes -band [IO.FileAttributes]::ReparsePoint)) {
                Remove-Item -LiteralPath $resolved -Recurse -Force -ErrorAction Stop
            }
        } catch { Write-Warning "Unable to remove installer staging folder." }
    }
}
