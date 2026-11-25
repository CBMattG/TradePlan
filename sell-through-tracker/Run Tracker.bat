@echo off
rem Opens the Tradeplan sell-through tracker with its Import Next L+ button working.
rem Rebuilds first so it shows the latest Tradeplan data. Close this window to stop the tracker.
cd /d "%~dp0"
echo Rebuilding the tracker from the latest Tradeplan data...
python -X utf8 build_tracker.py
start "" http://localhost:8767
python -X utf8 tracker_server.py
