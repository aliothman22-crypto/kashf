@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo [1/2] تثبيت المكتبات...
python -m pip install --upgrade -r requirements.txt || goto :error
echo [2/2] بناء الملف التنفيذي (مع قالب قاعدة البيانات)...
python -m PyInstaller --noconfirm --onefile --windowed --name "كشف_المديونية" --add-data "قاعدة_المديونية.accdb;." "كشف_المديونية.py" || goto :error
echo.
echo تم. الملف: %~dp0dist\كشف_المديونية.exe
echo ملاحظة: ضع الملف التنفيذي في المجلد الذي تريد أن تُحفظ فيه قاعدة البيانات والإخراج.
pause
exit /b 0
:error
echo.
echo فشل البناء - راجع الرسائل أعلاه.
pause
exit /b 1
