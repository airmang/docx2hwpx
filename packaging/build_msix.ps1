# Microsoft Store 에 올릴 MSIX 꾸러미를 만든다. (Windows SDK 의 makeappx.exe 가 있어야 한다)
#   powershell -ExecutionPolicy Bypass -File packaging\build_msix.ps1 `
#       -IdentityName "<파트너 센터의 Package/Identity/Name>" `
#       -Publisher "<파트너 센터의 Package/Identity/Publisher, CN=... 꼴>" `
#       -PublisherDisplayName "<파트너 센터의 PublisherDisplayName>"
# 값을 주지 않으면 내 PC에서 시험해 볼 꾸러미를 만든다(스토어에는 올릴 수 없다).
# -DisplayName 은 파트너 센터에 예약한 이름과 같아야 한다(예약 이름에는 ↔ 같은 글자를 쓸 수 없다).
# 스토어에 올리는 꾸러미는 서명하지 않는다. 스토어가 심사 뒤에 서명한다.
param(
    [string]$IdentityName = "docx2hwpx.dev",
    [string]$Publisher = "CN=docx2hwpx-dev",
    [string]$PublisherDisplayName = "docx2hwpx-dev",
    [string]$DisplayName = "워드한글변환기"
)
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
Set-Location $root
$py = Join-Path $root ".venv\Scripts\python.exe"
if (-not (Test-Path $py)) { throw ".venv 가 없습니다. 먼저 가상환경을 만드세요." }

# 판 번호: 스토어는 넷째 자리를 0 으로 두게 하고, 첫 자리가 0 인 꾸러미는 받지 않는다.
$env:PYTHONPATH = Join-Path $root "src"
$ver = (& $py -c "import docx2hwpx; print(docx2hwpx.__version__)").Trim()
$env:PYTHONPATH = $null
if ($ver -notmatch '^([1-9]\d*)\.(\d+)\.(\d+)$') { throw "판 번호 '$ver' 는 스토어에 올릴 수 없습니다. 1.0.0 처럼 세 자리이고 첫 자리가 1 이상이어야 합니다." }
$pkgVer = "$ver.0"

$makeappx = Get-ChildItem "${env:ProgramFiles(x86)}\Windows Kits\10\bin\*\x64\makeappx.exe" -ErrorAction SilentlyContinue |
    Sort-Object FullName -Descending | Select-Object -First 1
if (-not $makeappx) { throw "makeappx.exe 를 찾지 못했습니다. Windows SDK 를 설치하세요 (winget install Microsoft.WindowsSDK.10.0.26100)." }

# 1. 폴더째로 만든 프로그램 (dist\docx2hwpx\docx2hwpx.exe)
foreach ($d in "build", "dist") { if (Test-Path $d) { Remove-Item $d -Recurse -Force } }
& $py packaging\make_assets.py
if ($LASTEXITCODE) { throw "아이콘/버전 정보 생성 실패" }
$env:DOCX2HWPX_ONEDIR = "1"
try {
    & $py -m PyInstaller packaging\docx2hwpx.spec --noconfirm --clean --distpath dist --workpath build
    if ($LASTEXITCODE) { throw "PyInstaller 실패" }
} finally { $env:DOCX2HWPX_ONEDIR = $null }
$exe = Join-Path $root "dist\docx2hwpx\docx2hwpx.exe"
if (-not (Test-Path $exe)) { throw "docx2hwpx.exe 가 만들어지지 않았습니다." }

# 2. 자체 시험 (창 없는 exe 라서 결과를 파일로 받는다)
$res = Join-Path $env:TEMP "docx2hwpx_selftest_msix.txt"
if (Test-Path $res) { Remove-Item $res }
$p = Start-Process -FilePath $exe -ArgumentList "--selftest", "`"$res`"" -PassThru -Wait
if (Test-Path $res) { Get-Content $res -Encoding UTF8 } else { throw "자체 시험 결과 파일이 없습니다." }
if ($p.ExitCode -ne 0) { throw "자체 시험 실패" }

# 3. 꾸러미에 넣을 폴더 (out\msix\layout)
$layout = Join-Path $root "out\msix\layout"
if (Test-Path (Join-Path $root "out\msix")) { Remove-Item (Join-Path $root "out\msix") -Recurse -Force }
New-Item -ItemType Directory -Path $layout | Out-Null
Copy-Item (Join-Path $root "dist\docx2hwpx") (Join-Path $layout "app") -Recurse
& $py packaging\make_assets.py --store-assets (Join-Path $layout "Assets")
if ($LASTEXITCODE) { throw "스토어 그림 생성 실패" }
foreach ($f in "LICENSE", "THIRD_PARTY_NOTICES.md") { Copy-Item (Join-Path $root $f) $layout }

function XmlEscape([string]$s) { [System.Security.SecurityElement]::Escape($s) }
$manifest = [IO.File]::ReadAllText((Join-Path $PSScriptRoot "AppxManifest.xml"), [Text.Encoding]::UTF8)
$manifest = $manifest.Replace("{{IDENTITY_NAME}}", (XmlEscape $IdentityName)).
    Replace("{{PUBLISHER}}", (XmlEscape $Publisher)).
    Replace("{{PUBLISHER_DISPLAY_NAME}}", (XmlEscape $PublisherDisplayName)).
    Replace("{{DISPLAY_NAME}}", (XmlEscape $DisplayName)).
    Replace("{{VERSION}}", $pkgVer)
[IO.File]::WriteAllText((Join-Path $layout "AppxManifest.xml"), $manifest, (New-Object Text.UTF8Encoding($false)))

# 4. 꾸러미 만들기
$msix = Join-Path $root "out\msix\docx2hwpx_${pkgVer}_x64.msix"
& $makeappx.FullName pack /d $layout /p $msix /o
if ($LASTEXITCODE) { throw "makeappx 실패" }
"{0}  {1:N1} MB" -f $msix, ((Get-Item $msix).Length / 1MB)
""
"내 PC에서 시험 (개발자 모드가 켜져 있어야 함):"
"  Add-AppxPackage -Register `"$layout\AppxManifest.xml`""
"  지우기: Get-AppxPackage $IdentityName | Remove-AppxPackage"
