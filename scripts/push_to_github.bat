@echo off
chcp 65001 >nul
title TWStockGGG GitHub Push

git init
git branch -M main
git remote remove origin 2>nul
git remote add origin https://github.com/atex923/TWstockGGG.git
git add .
git commit -m "Initialize TWStockGGG project history package"
git push -u origin main
pause
