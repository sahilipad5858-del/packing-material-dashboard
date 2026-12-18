@echo off
REM One-click publish: creates the GitHub repo, pushes this folder, enables GitHub Pages.
REM First run:  gh auth login -h github.com   (follow the browser prompt once)
cd /d "%~dp0"
echo Checking GitHub login...
gh auth status >nul 2>&1 || (
  echo.
  echo You are not logged in to GitHub yet. A browser window will open - log in, then run this file again.
  gh auth login -h github.com
)
echo.
echo Creating / pushing repository "packing-material-dashboard" ...
git init -b main
git config user.email >nul 2>&1 || git config user.email "%USERNAME%@users.noreply.github.com"
git config user.name >nul 2>&1 || git config user.name "%USERNAME%"
git add -A
git commit -m "Packing material dashboard - stock overview and late PO follow-up" || echo Nothing new to commit.
gh repo create packing-material-dashboard --public --source=. --remote=origin --push || git push -u origin main
echo.
echo Enabling GitHub Pages (GitHub Actions)...
gh api -X POST repos/{owner}/packing-material-dashboard/pages -f build_type=workflow >nul 2>&1 || echo Pages may already be enabled - check Settings - Pages in the repo.
echo.
echo Done. Open your repo and watch the "Deploy dashboard to GitHub Pages" action.
echo Your dashboard URL will be: https://USERNAME.github.io/packing-material-dashboard/
echo (replace USERNAME with your GitHub username - gh repo view --json url -q .url shows the repo page)
pause
