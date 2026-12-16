@echo off
chcp 65001 >nul
title Kiem Thu Tu Dong - He Thong Chuan Hoa QLAHS
echo Dang chay bo kiem thu tu dong (Automated Test Suite)...
echo.
python -m unittest discover -s tests -v
echo.
pause
