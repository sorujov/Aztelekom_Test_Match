@echo off
echo Installing required packages...
pip install pandas openpyxl --quiet
echo.
echo Running match script...
python "C:\Users\ookla.user\Claude\Projects\Montyor Testləri\match_tests.py"
echo.
pause
