@echo off
REM One-click daily MIS report (schedule with Windows Task Scheduler for 9:00 AM daily)
cd /d %~dp0
python src\mis_report.py
pause
