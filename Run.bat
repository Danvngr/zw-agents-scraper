@echo off
setlocal enableextensions

:: ================== CITY INPUT ==================
:: אפשרות א: לשים ידנית כאן את שם העיר בפורמט של Zillow (למשל: miami-fl, orlando-fl, hernando-fl)
set "CITY=hernando-fl"

:: אפשרות ב: להעביר כפרמטר להרצה (אם קיים) – גובר על ההגדרה למעלה
:: דוגמה: Run.bat miami-fl
if not "%~1"=="" set "CITY=%~1"

:: ================== PATHS & FILENAMES ==================
:: אם ה-EXE יושב ליד ה-BAT:
set "EXE=%~dp0zillow_agents_scraper.exe"
:: אם ה-EXE בתיקיית dist, בטל את השורה מעל והפעל את זו:
:: set "EXE=%~dp0dist\zillow_agents_scraper.exe"

:: נבנה את ה-URL מה-CITY
set "URL=https://www.zillow.com/professionals/real-estate-agent-reviews/%CITY%/"

:: שמות קבצים לפי העיר (כדי לא לדרוס בין ערים)
set "OUT=agents_%CITY%.csv"
set "OUTX=agents_%CITY%.xlsx"
set "STATE=state_%CITY%.json"
set "RESUME=visited_%CITY%.txt"

echo.
echo === Zillow Agents Scraper (Headful, Resume to End) ===
echo City   : %CITY%
echo URL    : %URL%
echo EXE    : %EXE%
echo OUT    : %OUT%
echo OUTX   : %OUTX%
echo STATE  : %STATE%
echo RESUME : %RESUME%
echo.

if not exist "%EXE%" (
  echo [!] לא נמצא EXE: "%EXE%"
  echo     ודא שהקובץ נמצא לצד ה-BAT או עדכן את הנתיב למעלה.
  pause
  exit /b 1
)

:: יצירת קבצי מצב אם חסרים
if not exist "%STATE%"  type nul > "%STATE%"
if not exist "%RESUME%" type nul > "%RESUME%"

:: הרצה עם headful (פתיחת כרום) כדי שתוכל לפתור CAPTCHA אם צריך
"%EXE%" "%URL%" ^
  --out "%OUT%" ^
  --out-xlsx "%OUTX%" ^
  --state "%STATE%" ^
  --resume "%RESUME%" ^
  --headful

echo.
echo === סיום ריצה עבור %CITY% ===
echo קבצים שנוצרו/עודכנו: %OUT%, %OUTX%, %STATE%, %RESUME%
echo (בריצה הבאה ימשיך אוטומטית מהעמוד הבא של %CITY%)
pause
