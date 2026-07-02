@echo off
set "REPO_ROOT=%~dp0.."
python "%REPO_ROOT%\scripts\run_with_akv.py" "training_subj_completion.py"
