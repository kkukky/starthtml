# 엘리트 시작화면 자동 업데이트
# 이 파일이 있는 폴더에 최신 시작화면을 '엘리트 시작화면.html' 이름으로 받아서 넣습니다.
# 이전 파일은 '이전버전' 폴더에 버전 이름을 붙여 보관합니다.
param([switch]$Quiet)
$ErrorActionPreference = 'Stop'
try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 } catch {}

$Repo      = 'kkukky/starthtml'
$Branch    = 'main'
$Src       = 'start.html'
$Dest      = Join-Path $PSScriptRoot '엘리트 시작화면.html'
$OldDir    = Join-Path $PSScriptRoot '이전버전'
$TokenFile = Join-Path $PSScriptRoot 'github-token.txt'   # 저장소를 비공개로 바꾼 뒤에만 필요 (README 참고)
$Tmp       = Join-Path $PSScriptRoot ('.download-' + [guid]::NewGuid().ToString('N') + '.tmp')

function Get-Ver([string]$path) {
  if (-not (Test-Path -LiteralPath $path)) { return $null }
  $t = [IO.File]::ReadAllText($path, [Text.Encoding]::UTF8)
  $m = [regex]::Match($t, 'name="app-version"\s+content="([^"]+)"')
  if ($m.Success) { return $m.Groups[1].Value } else { return 'unknown' }
}

try {
  $headers = @{ Accept = 'application/vnd.github.raw+json'; 'X-GitHub-Api-Version' = '2022-11-28'; 'User-Agent' = 'starthtml-updater' }
  if (Test-Path -LiteralPath $TokenFile) { $headers['Authorization'] = 'Bearer ' + (Get-Content -LiteralPath $TokenFile -Raw).Trim() }
  $url = "https://api.github.com/repos/$Repo/contents/${Src}?ref=$Branch"
  Write-Host '최신 시작화면을 받는 중...'
  Invoke-WebRequest -UseBasicParsing -Headers $headers -Uri $url -OutFile $Tmp

  $text = [IO.File]::ReadAllText($Tmp, [Text.Encoding]::UTF8)
  if ($text.Length -lt 20000 -or $text -notmatch '<title>엘리트 시작화면') { throw '받은 파일이 시작화면이 아닙니다. (주소나 로그인 정보를 확인하세요)' }

  $newVer = Get-Ver $Tmp
  $oldVer = Get-Ver $Dest
  if ($oldVer -and $oldVer -eq $newVer) {
    Write-Host "이미 최신입니다. (버전 $newVer)"
  } else {
    if ($oldVer) {
      New-Item -ItemType Directory -Force -Path $OldDir | Out-Null
      $tag = ($oldVer -split '\s+')[0] -replace '[^0-9A-Za-z.\-]', ''
      Copy-Item -LiteralPath $Dest -Destination (Join-Path $OldDir ("엘리트 시작화면_v$tag.html")) -Force
    }
    Move-Item -LiteralPath $Tmp -Destination $Dest -Force
    if ($oldVer) { Write-Host "업데이트했습니다.  $oldVer  ->  $newVer" } else { Write-Host "설치했습니다. (버전 $newVer)" }
    Write-Host $Dest
  }
} catch {
  Write-Host ('업데이트하지 못했습니다: ' + $_.Exception.Message) -ForegroundColor Red
  if (-not $Quiet) { Read-Host 'Enter 키를 누르면 닫힙니다' | Out-Null }
  exit 1
} finally {
  if (Test-Path -LiteralPath $Tmp) { Remove-Item -LiteralPath $Tmp -Force -ErrorAction SilentlyContinue }
}
if (-not $Quiet) { Start-Sleep -Seconds 2 }
