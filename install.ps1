# Installs Anonymizit on Windows, or brings it up to date:
#
#   powershell -ExecutionPolicy ByPass -c "irm https://raw.githubusercontent.com/npayette84/anonymizit/main/install.ps1 | iex"
#
# ANONYMIZIT_YES=1 answers yes to the question about the models. ANONYMIZIT_SOURCE is a folder with the code, to install that instead.
# There is no C++ compiler here: on Windows every part comes ready made.

& {
    $ErrorActionPreference = 'Stop'
    $ProgressPreference = 'SilentlyContinue'  # the bar makes downloads slow

    $uvVersion = '0.11.32'
    $raw = 'https://raw.githubusercontent.com/npayette84/anonymizit/main'
    $languages = 'https://github.com/explosion/spacy-models/releases/download'
    $code = 'https://github.com/npayette84/anonymizit/archive/refs/heads/main.zip'
    $versions = "$raw/tests/constraints.txt"
    if ($env:ANONYMIZIT_SOURCE) { $code = $env:ANONYMIZIT_SOURCE; $versions = Join-Path $env:ANONYMIZIT_SOURCE 'tests/constraints.txt' }

    function Say($text) { Write-Host "`n$text" }
    function Works($python, $test) {
        if (-not (Test-Path $python)) { return $false }
        & $python -c "try:`n    $test`nexcept Exception:`n    raise SystemExit(1)"
        return $LASTEXITCODE -eq 0
    }

    # 1. uv, which brings Python and keeps Anonymizit apart from other programs
    $uv = (Get-Command uv -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1).Source
    if (-not $uv) { $uv = "$HOME\.local\bin\uv.exe" }
    # None, or one from before it knew this
    if (-not (Test-Path $uv) -or -not ((& $uv help tool install | Out-String) -match '--managed-python')) {
        Say 'Getting uv, which installs Python programs'
        $env:UV_NO_MODIFY_PATH = '1'
        $env:UV_INSTALL_DIR = "$HOME\.local\bin"
        Invoke-RestMethod "https://github.com/astral-sh/uv/releases/download/$uvVersion/uv-installer.ps1" | Invoke-Expression
        $uv = "$HOME\.local\bin\uv.exe"
        if (-not (Test-Path $uv)) { throw 'Anonymizit is not installed: uv could not be fetched.' }
    }
    $python = Join-Path (& $uv tool dir) 'anonymizit\Scripts\python.exe'

    # 2. The models: the question comes now, so that nobody has to wait for it later
    $hasLanguages = Works $python 'import en_core_web_md, fr_core_news_md'
    $models = if ($hasLanguages -and (Works $python 'from anonymizit.download import ready; assert ready()')) { 'there' } else { '' }
    if (-not $models) {
        $question = "`nThe language models are not here yet. They find names and job titles that are not on your list. Download them now? It is about 670 MB, once. [Y/n]"
        if ($env:ANONYMIZIT_YES -eq '1' -or (Read-Host $question) -notmatch '^\s*n') { $models = 'wanted' }
    }
    $with = @()
    if ($models -or $hasLanguages) {
        foreach ($one in 'en_core_web_md', 'fr_core_news_md') { $with += '--with', "$one @ $languages/$one-3.8.0/$one-3.8.0-py3-none-any.whl" }
    }

    # 3. A part of Windows that the models need, and that a new computer can lack
    if (-not (Test-Path "$env:SystemRoot\System32\msvcp140.dll")) {
        Say 'Getting the Visual C++ Redistributable from Microsoft. Windows can ask if that is all right.'
        if (Get-Command winget -ErrorAction SilentlyContinue) { winget install --exact --id Microsoft.VCRedist.2015+.x64 --silent --accept-source-agreements --accept-package-agreements }
        if (-not (Test-Path "$env:SystemRoot\System32\msvcp140.dll")) { Say 'It is still missing. If the models do not work, install it from Microsoft and run this again.' }
    }

    # 4. Anonymizit itself
    Say 'Installing Anonymizit. This takes a few minutes.'
    & $uv tool install --force --managed-python --python cpython-3.12-windows-x86_64 --refresh-package anonymizit --reinstall-package anonymizit --constraints $versions @with "anonymizit[names,titles,ocr,video,voice] @ $code"
    if ($LASTEXITCODE -ne 0) { throw 'Anonymizit is not installed. The lines above say why. If it is running, quit it first.' }
    $bin = & $uv tool dir --bin
    $version = & (Join-Path $bin 'anonymizit.exe') --version
    if ($LASTEXITCODE -ne 0) { throw 'Anonymizit is there, but it does not start.' }
    if ($models -eq 'wanted') {
        Say 'Getting the last model'
        & $python -m anonymizit.download
        if ($LASTEXITCODE -ne 0) { Say 'To try again, run this script once more.' }
    }

    Say "Anonymizit $version is installed."
    if (-not $models) { Write-Host 'Without the language models it only finds the names on your list and fixed patterns, such as emails. To get them, run this script again.' }
    if (($env:Path -split ';') -contains $bin) { Write-Host 'To start it, type:  anonymizit ui' }
    else { & $uv tool update-shell; Write-Host 'To start it, open a new terminal window and type:  anonymizit ui' }
}
