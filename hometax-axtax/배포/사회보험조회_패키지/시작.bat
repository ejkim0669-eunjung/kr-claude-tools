@echo off
chcp 65001 >nul
cd /d "%~dp0"
title 사회보험 조회

rem 1) 파이썬 — 없으면 설치(처음 한 번)
where python >nul 2>nul || (
  echo [설치] 파이썬을 설치합니다. 끝나면 이 창을 닫고 시작.bat 을 다시 더블클릭하세요.
  winget install -e --id Python.Python.3.12 --accept-package-agreements --accept-source-agreements
  pause & exit /b
)
rem 2) 부품 — 없으면 설치(처음 한 번)
python -c "import playwright, openpyxl, pdfplumber" 2>nul || python -m pip install -q playwright openpyxl pdfplumber

rem 3) 크롬 — 세 사이트를 탭으로 연다
curl -s -m 2 http://127.0.0.1:9333/json/version >nul 2>nul && (echo [크롬] 이미 9333 크롬이 열려 있어 그대로 씁니다. 세 사이트 탭을 열어 주세요.) || start "" "C:\Program Files\Google\Chrome\Application\chrome.exe" --remote-debugging-port=9333 --user-data-dir="%~dp0chrome-profile" --disable-features=LocalNetworkAccessChecks --new-window https://edi.nhis.or.kr/ https://edi.nps.or.kr/ https://total.comwel.or.kr/

echo.
echo  크롬 세 탭(건강보험·국민연금·고용산재)에 로그인하세요. 팝업은 '허용'.
echo  로그인을 마쳤으면 아무 키나 누르세요.
pause >nul

set /p YM= 조회할 연월 (예: 2026-12) : 
python -I -u social_insurance_list_axtax.py %YM%
echo.
echo  끝. 결과: 바탕화면\사회보험_...월\_점검표.xlsx
pause