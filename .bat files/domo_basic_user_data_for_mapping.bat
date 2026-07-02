@echo off
set "REPO_ROOT=%~dp0.."
python "%REPO_ROOT%\scripts\run_with_akv.py" "domo_basic_user_data_for_mapping.py"
