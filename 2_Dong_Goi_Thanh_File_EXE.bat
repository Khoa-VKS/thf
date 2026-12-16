@echo off
chcp 65001 >nul
title Dong Goi EXE - VKSND TP. HỒ CHÍ MINH - He Thong NTQLAHS
echo Dang dong goi thanh file .EXE chay doc lap khong can cai Python...
pyinstaller --noconfirm Phan_Mem_Chuan_Hoa_QLAHS_v1.2.spec
echo Hoan tat! File .exe nam trong thu muc dist\Phan_Mem_Chuan_Hoa_QLAHS_v1.2.exe
pause
