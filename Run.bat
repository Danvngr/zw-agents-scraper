@echo off
setlocal

REM ====== הפעלת Zillow Scraper ======

REM אם ה-EXE יושב ליד ה-BAT:
set "EXE=%~dp0zillow_agents_scraper.exe"
REM אם שמרת אותו בתיקיית dist, בטל את השורה מעל והפעל את זו:
REM set "EXE=%~dp0dist\zillow_agents_scraper.exe"

REM כתובת החיפוש (שנה לפי עיר/אזור):
set "URL=https://www.zillow.com/professionals/real-estate-agent-reviews/hernando-fl/"

REM שמות קבצי יצוא/מצב (נוצרים אוטומטית אם לא קיימים):
set "OUT=agents.csv"
set "OUTX=agents.xlsx"
set "STATE=state.json"
set "RESUME=visited.txt"

echo.
echo === Zillow Agents Scraper (Headful, Resume to End) ===
echo EXE:   %EXE%
echo URL:   %URL%
echo State: %STATE%
echo Resume:%RESUME%
echo.

if not exist "%EXE%" (
  echo [!] לא נמצא EXE: "%EXE%"
  echo     ודא שהקובץ נמצא לצד ה-BAT או בעדכון הנתיב למעלה.
  pause
  exit /b 1
)

REM יצירת קבצי מצב אם חסרים
if not exist "%STATE%"  type nul > "%STATE%"
if not exist "%RESUME%" type nul > "%RESUME%"

REM הפעלה עם --headful כדי שתראה את הדפדפן (חשוב ל-CAPTCHA)
"%EXE%" "%URL%" ^
  --out "%OUT%" ^
  --out-xlsx "%OUTX%" ^
  --state "%STATE%" ^
  --resume "%RESUME%" ^
  --headful

echo.
echo === סיום ריצה ===
echo קבצים שנוצרו/עודכנו: %OUT%, %OUTX%, %STATE%, %RESUME%
echo (בריצה הבאה ימשיך אוטומטית מהעמוד הבא)
pause
