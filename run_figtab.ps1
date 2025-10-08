# run_figtab.ps1

# 현재 스크립트가 있는 폴더로 이동
Set-Location (Split-Path -Parent $MyInvocation.MyCommand.Path)

# 한글 깨짐 방지
[System.Environment]::SetEnvironmentVariable("LANG", "ko_KR.UTF-8", "Process")
[System.Environment]::SetEnvironmentVariable("LC_ALL", "ko_KR.UTF-8", "Process")
[System.Environment]::SetEnvironmentVariable("JAVA_TOOL_OPTIONS", "-Dfile.encoding=UTF-8 -Dsun.jnu.encoding=UTF-8", "Process")

# macOS 숨김파일 제거
Get-ChildItem -Path .\pdfs -Recurse -Force -Include ".DS_Store","._*" | Remove-Item -Force -ErrorAction SilentlyContinue

# 출력 디렉토리 생성
New-Item -Path .\fig_out -ItemType Directory -Force | Out-Null

# JAVA 실행 파일 확인
$JAVA_BIN = if ($env:JAVA_HOME) {
    Join-Path $env:JAVA_HOME "bin\java.exe"
} else {
    "java"
}
if (-Not (Test-Path $JAVA_BIN)) {
    Write-Host "[WARN] JAVA_HOME not set or java.exe not found, fallback to system 'java'"
    $JAVA_BIN = "java"
}

# Python 스크립트 실행
python ./build_figtab_excel.py `
  --pdf-dir ./pdfs `
  --jar ./env/pdffigures2.jar `
  --out-dir ./fig_out `
  --excel ./figtab_assets.xlsx `
  --java-bin "$JAVA_BIN" `
  --dpi 200 `
  --threads 0 `
  --prefer-json auto `
  --keep-regionless

Write-Host "[OK] Excel written: $(Get-Location)\figtab_assets.xlsx"
