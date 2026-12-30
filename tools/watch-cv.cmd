@echo off
rem Double-click to keep cv.yaml in step with the PowerPoint CV while you edit it.
python "%~dp0sync_pptx.py" --watch
pause
