@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo ===== hynix-etf-practice 올리기 =====
if not exist node_modules\xlsx (
  echo [처음 한 번] 엑셀 읽는 도구를 설치합니다...
  call npm install xlsx@0.18.5 --no-save --no-package-lock
  if errorlevel 1 ( echo 설치 실패: Node.js 가 설치되어 있는지 확인하세요. & pause & exit /b 1 )
)
call node update.js
if errorlevel 1 ( echo. & echo 데이터 합치기에 실패해서 멈췄습니다. 위 메시지를 확인하세요. & pause & exit /b 1 )
echo.
echo ===== GitHub 에 올립니다 =====
git add -A
git diff --cached --quiet && ( echo 바뀐 내용이 없어서 올릴 것이 없습니다. & pause & exit /b 0 )
git commit -m "update %date% %time:~0,5%"
git push
if errorlevel 1 ( echo. & echo 올리기 실패: 위 메시지를 확인하세요. & pause & exit /b 1 )
echo.
echo ✔ 완료! 1~2분 뒤 주소 끝에 ?v=숫자 를 바꿔서 여세요.
pause
