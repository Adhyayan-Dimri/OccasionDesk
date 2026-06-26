@echo off
echo Starting Occasion Desk Application...
echo.

cd backend

echo Activating virtual environment...
call venv\Scripts\activate.bat

echo Starting backend server...
start cmd /k "venv\Scripts\uvicorn main:app --reload --port 8000"

echo Waiting for backend to start...
timeout /t 3 /nobreak > nul

echo Opening frontend in browser...
start http://localhost:8000/app/

echo.
echo Backend server running on http://localhost:8000
echo Frontend available at http://localhost:8000/app/
echo.
echo Press Ctrl+C in the backend window to stop the server.
pause
