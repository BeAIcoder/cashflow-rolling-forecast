@echo off
cd /d "%~dp0"
git add -A
git commit -F "%~dp0dev_tmp_msg.txt"
