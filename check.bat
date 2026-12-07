@echo off
rem ─────────────────────────────────────────────────────────────
rem OfficeAI · 四道门。任何"完成"之前必须跑，有 error 不许说 done。
rem   1) build -warnaserror  = .NET 版的 mypy --strict
rem   2) test                 = C# 侧语义护栏（测 Core，加载项跑的就是它）
rem   3) test-render.mjs     = 窗格侧渲染与转义（不需要 Office 在跑）
rem   4) format --verify     = 不许有未格式化的代码混进来
rem
rem 2026-11-09（ADR-032）：Bridge 与 addin\ 那套 Office.js 一起退役。
rem 原来的 test-excel-tools / test-word-tools 两道门删掉了——它们测的是
rem addin\*.js 里的旧实现，而那段代码已经不再被任何东西加载。
rem 「测死代码」比「没测试」更糟：全绿会让人以为防线还在（ADR-026 同一个坑）。
rem ─────────────────────────────────────────────────────────────
setlocal
cd /d "%~dp0"

echo [1/4] dotnet build -c Debug -warnaserror
dotnet build -c Debug -warnaserror --nologo || goto :fail

echo.
echo [2/4] dotnet test
dotnet test --nologo || goto :fail

echo.
echo [3/4] node tools\devtools\test-render.mjs
node tools\devtools\test-render.mjs || goto :fail

echo.
echo [4/4] dotnet format --verify-no-changes
dotnet format --verify-no-changes || goto :fail

echo.
echo ===== ALL GATES PASSED =====
exit /b 0

:fail
echo.
echo ===== GATE FAILED =====
exit /b 1
