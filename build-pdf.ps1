# 슬라이드 덱 HTML -> PDF
#
# 화면용 덱은 슬라이드 한 장만 보여주고 나머지는 숨깁니다. HTML 안의
# @media print 블록이 전부 다시 펼쳐 한 장에 한 페이지씩 배치하고,
# 크기 컨테이너를 .stage 에서 .slide 로 옮겨 모든 cqw 치수가 화면 대신
# 종이를 기준으로 다시 계산되게 합니다. 여기서는 Chrome 을 헤드리스로
# 돌려 그 결과를 뽑기만 합니다.
#
# 사진은 인터넷에서 받아오므로 변환할 때는 네트워크 연결이 필요합니다.
# 대신 한 번 뽑아 두면 그 PDF 는 연수장 인터넷이 죽어도 그대로 씁니다.
#
#   실행:  powershell -ExecutionPolicy Bypass -File build-pdf.ps1

$ErrorActionPreference = 'Stop'

$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$html = Join-Path $root 'vibecoding-teacher-training.html'
$pdf  = Join-Path $root 'vibecoding-teacher-training.pdf'

if (-not (Test-Path $html)) { throw "원본을 찾을 수 없습니다: $html" }

$candidates = @(
  "$env:ProgramFiles\Google\Chrome\Application\chrome.exe",
  "${env:ProgramFiles(x86)}\Google\Chrome\Application\chrome.exe",
  "$env:LOCALAPPDATA\Google\Chrome\Application\chrome.exe",
  "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe",
  "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe"
)
$browser = $candidates | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $browser) { throw "Chrome 또는 Edge 를 찾지 못했습니다." }

# file:// URI 로 변환 (공백·한글 경로 대응)
$uri = ([System.Uri](Resolve-Path $html).Path).AbsoluteUri

Write-Host "브라우저 : $browser"
Write-Host "원본     : $html"

if (Test-Path $pdf) { Remove-Item $pdf -Force }

$args = @(
  '--headless=new'
  '--disable-gpu'
  '--no-pdf-header-footer'          # 기본 머리글/바닥글(날짜·URL) 제거
  '--run-all-compositor-stages-before-draw'
  '--virtual-time-budget=25000'     # 사진 내려받을 시간
  "--print-to-pdf=$pdf"
  $uri
)
& $browser @args | Out-Null

if (-not (Test-Path $pdf)) { throw "PDF 생성 실패." }

$kb = [math]::Round((Get-Item $pdf).Length / 1KB)
Write-Host "완료     : $pdf  ($kb KB)"
