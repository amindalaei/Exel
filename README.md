# MyExcel

A lightweight Windows spreadsheet workspace with XLSX/XLSM editing and optional VBA module import through the installed Microsoft Excel desktop application.

**Current status: 0.1.0 MVP.** This is an early working foundation, not a full Microsoft Excel replacement. See [the Persian README](README_FA.md) for setup, GitHub build steps, known limitations, and the VBA security requirements.

## Build

The GitHub Actions workflow at `.github/workflows/build-windows.yml` builds a Windows x64 single-file executable and uploads it as an artifact. The lightweight build is framework-dependent and requires the .NET 10 Desktop Runtime on the target PC.
