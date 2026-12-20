@echo off
rem Weekday logon: open Wehago + Kakao Business in the 9333 Chrome. Login is done by a person.
powershell -NoProfile -Command "if ((Get-Date).DayOfWeek -in 'Saturday','Sunday') { exit 1 }"
if errorlevel 1 exit /b
start "" "C:\Program Files\Google\Chrome\Application\chrome.exe" --remote-debugging-port=9333 --user-data-dir=C:\hometax-axtax\chrome-profile --disable-features=LocalNetworkAccessChecks --new-window https://www.wehago.com/ https://business.kakao.com/space/945285/channel/_ZJxlAn/chats
