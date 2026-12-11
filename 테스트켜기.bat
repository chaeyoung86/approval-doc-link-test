@echo off
chcp 65001 >nul
title 결재문서 연결 테스트 서버 (이 창을 닫으면 꺼짐)
start "" http://localhost:8091
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0server.ps1"
pause
