@echo off
chcp 65001 > nul
echo ================================================
echo  STAYHOME 個別支援計画ツール GitHub初期設定
echo ================================================
echo.

REM --- ここを変更してください ---
set GITHUB_USERNAME=あなたのGitHubユーザー名
set REPO_NAME=stayhome-web

REM --- 以下は変更不要 ---
set REMOTE_URL=https://github.com/%GITHUB_USERNAME%/%REPO_NAME%.git

echo [1] このフォルダをGitリポジトリとして初期化します...
git init -b main
git config user.email "stayhome.treasure@gmail.com"
git config user.name "STAYHOME"

echo.
echo [2] ファイルをステージングします...
git add app.py start.py requirements.txt README.md .gitignore
git add templates\index.html

echo.
echo [3] 初回コミットします...
git commit -m "initial commit: 個別支援計画Webアプリ初版"

echo.
echo [4] GitHubリモートを設定します...
git remote add origin %REMOTE_URL%

echo.
echo [5] GitHubにpushします...
git push -u origin main

echo.
echo ================================================
echo  完了しました！
echo  https://github.com/%GITHUB_USERNAME%/%REPO_NAME%
echo  で確認してください。
echo ================================================
pause
