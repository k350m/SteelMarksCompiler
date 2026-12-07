<div align="center">

# 🏗️ SteelStructureDATA Merger (.XLSB)

**High-Performance Multi-Workbook Merger & Filter for Structural Steel Databases**

[![Build Status](https://shields.io)](../../actions)
[![Latest Release](https://shields.io)](../../releases/latest)
[![.NET 8.0](https://shields.io)](https://microsoft.com)
[![License: MIT](https://shields.io)](LICENSE)

*Seamlessly merge multi-million-row `SteelStructureDATA` sheets, filter by verified erection activities in Column AN, automatically split sheets every 900,000 rows, and export directly to binary `.xlsb`.*

[📥 Download Latest Release (Windows x64)](../../releases/latest) • [⚙️ Filtering & Split Logic](#-how-it-works) • [🌐 Bilingual UI](#-bilingual-interface-en--ru)

</div>

---

## 📋 Overview

**SteelStructureDATA Merger** is a portable Windows desktop utility designed to consolidate massive structural steel spreadsheets (`.xlsb`, `.xlsx`, `.xlsm`) into a single lightweight binary Excel workbook (`.xlsb`).

Unlike standard Excel merging tools that crash when combined datasets exceed Excel's hard limit of **1,048,576 rows**, this application streams rows sequentially from disk, preserves your original 4-row header structure intact, isolates verified erection & installation scope in **Column AN**, and automatically creates new sheets every **900,000 rows**.

---

## ✨ Key Features

* ⚡ **Sequential Stream Processing:** Reads multi-gigabyte `.xlsb` and `.xlsx` workbooks using 1 MB buffered streaming (`ExcelDataReader`), keeping RAM consumption low and avoiding UI freezes.
* 🎯 **Targeted Column AN Inclusion Filter:** Automatically normalizes whitespace and keeps **only** blank rows (`(Blanks)`) and the following 12 verified structural steel installation activities (filtering out touch-up painting, final torque, and sealing works):
  * `Accessories Steel Installation For Static Equipment`
  * `Accessories steel installation(Gratings,Ladders,Railings)-N20-Equipment structures`
  * `Installation of Primary Steel Structures for Steel Buildings and Shelters`
  * `Installation of secondary accessories Steel Structures for Steel Buildings and Shelters`
  * `Installation-N20-Erection and alignment of primary steel structures for equipment`
  * `KM2 Erection and alignment of secondary steel structures for Accessories (Gratings,Ladders,Railings)`
  * `KM2 Erection and alignment of secondary steel structures for supports etc.`
  * `Metal panel cladding insulated-Sandwich panel`
  * `Metal panel wall cladding un-insulated (Single Sheet) including accessories`
  * `Primary and secondary accessories steel installation inc. preassembly steel works and shimming`
  * `Primary steel installation inc preassembly steel works and shimming`
  * `Secondary accessories steel installation(Gratings,Ladders,Railings)`
* 📄 **Automatic Sheet Splitting (900,000-Row Threshold):** Prevents row-limit overflows by automatically generating `SteelStructureDATA_1`, `SteelStructureDATA_2`, etc., duplicating the original 4-row frozen header on every sheet.
* 💾 **Native Binary `.XLSB` Output:** Automatically converts the merged workbook into compact `.xlsb` format via background Excel COM automation (with graceful fallback to `.xlsx` if Excel is not installed).
* 🌐 **Bilingual Interface (`EN` / `RU`):** Launches in **English** by default with an instant one-click **`RU / EN`** toggle button for Russian localization.
* 📦 **Zero-Install Portable App:** Self-contained `.NET 8` build requiring **no administrator privileges**.

---

## ⚙️ How It Works

```mermaid
flowchart LR
    A[Source .xlsb / .xlsx Files] -->|Read SteelStructureDATA| B[Preserve Rows 1-4 Header]
    B -->|Check Column AN| C{12 Erection Items or Blank?}
    C -->|No| D[Skip Touch-Up / Torque / Sealing]
    C -->|Yes| E[Keep Exact Row Data]
    E -->|Every 900,000 Rows| F[Auto-Create New Sheet]
    F -->|Background COM| G[Export Binary .XLSB]
```

---

## 🚀 Quick Start

1. Navigate to the **[Releases](../../releases/latest)** section on the right side of this repository.
2. Download **`SteelMarksCompiler-Windows-x64.zip`**.
3. Extract the archive to any folder on your computer *(no admin rights required)*.
4. Launch **`SteelMarksCompiler.exe`**.
5. Click **"Select Workbooks (.xlsb / .xlsx) & Merge"**, select your source files, and wait for the progress bar to reach 100%.
6. The merged binary workbook (`Merged_SteelStructureDATA_YYYY-MM-DD_HH-MM.xlsb`) is saved directly in the source directory and opens automatically.

---

## 🌐 Bilingual Interface (EN / RU)

* **Default Language:** English (`Select Workbooks & Merge`, `Cancel`, status messages, and summary dialog).
* **Secondary Language:** Russian — click the **`RU / EN`** button in the top-right corner of the window at any time to switch the UI to Russian.

---

## 🛠️ Building from Source

Every push to `main` triggers **GitHub Actions** (`.github/workflows/build.yml`) to compile and publish a fresh portable Windows x64 release.

To build locally with **.NET 8 SDK**:

```bash
git clone https://github.com
cd SteelMarksCompiler
dotnet publish SteelMarksCompiler.csproj -c Release -r win-x64 --self-contained true -p:PublishSingleFile=false -o ./publish
```

---

## 📄 License

Distributed under the **MIT License**. See [`LICENSE`](LICENSE) for more information.
