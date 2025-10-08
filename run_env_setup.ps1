# ===== run_env_setup.ps1 =====
# UTF-8/무중단 오류 처리
$ErrorActionPreference = "Stop"
chcp 65001 | Out-Null

# 1) 가상환경 생성 및 활성화
python -m venv .venv
. .\.venv\Scripts\Activate.ps1

# 2) pip 업그레이드
python -m pip install --upgrade pip setuptools wheel

# 3) 필수 라이브러리 설치
#  - numpy, pillow, imagehash: 이미지/해시
#  - openpyxl: 엑셀 저장
#  - opencv-python: 엣지/복잡도 검사 (선택이지만 권장)
#  - PyMuPDF: PDF 이미지/텍스트 추출 (fitz)
#  - pdfplumber: 보조 텍스트 추출기(선택)
pip install --no-cache-dir `
    numpy==1.26.4 `
    pillow==10.4.0 `
    imagehash==4.3.1 `
    openpyxl==3.1.5 `
    opencv-python==4.10.0.84 `
    PyMuPDF==1.24.9 `
    pdfplumber==0.11.4

Write-Host "`n[OK] 가상환경/패키지 설치 완료" -ForegroundColor Green
Write-Host "가상환경 활성화 명령:  . .\.venv\Scripts\Activate.ps1"
