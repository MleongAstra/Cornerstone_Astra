@echo off
set "REPO_ROOT=%~dp0.."
python "%REPO_ROOT%\scripts\run_with_akv.py" "active_users_monthly.py"

