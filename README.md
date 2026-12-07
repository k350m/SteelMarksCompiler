<div align="center">

# 🏗️ Steel Marks Compiler

**High-Performance Multi-Threaded Aggregator & Verifier for Structural Steel BOMs**

[![Build Status](https://shields.io)](../../actions)
[![Latest Release](https://shields.io)](../../releases/latest)
[![.NET 8.0](https://shields.io)](https://microsoft.com)
[![License: MIT](https://shields.io)](LICENSE)

*Bypassing Excel's 1,048,576-row limitation to process, deduplicate, and verify millions of structural steel records in seconds.*

[📥 Download Latest Release (Windows x64)](../../releases/latest) • [⚙️ Architecture & Logic](#-how-it-works-data-pipeline) • [📊 Output Specification](#-output-report-structure)

</div>

---

## 📋 Overview

**Steel Marks Compiler** is a standalone, portable Windows desktop application engineered to process massive multi-workbook engineering Bills of Materials (`.xlsb`, `.xlsx`, `.xlsm`). 

When dealing with mega-project structural steel databases spanning millions of rows across multiple workbooks, standard Microsoft Excel workflows (`VLOOKUP`, `PowerQuery`, or VBA macros) suffer from row-limit overflows, memory bottlenecks, and double-counting anomalies. **Steel Marks Compiler** solves this by streaming binary and XML spreadsheets directly in parallel across all CPU cores without requiring Microsoft Office to be installed.

---

## ✨ Key Features

* ⚡ **Multi-Threaded Streaming Engine:** Reads multiple heavy `.xlsb` and `.xlsx` files simultaneously (`Parallel.ForEach`) with sequential 1 MB disk buffering—processing **1,000,000+ rows in under 5 seconds** with minimal RAM footprint.
* 🎯 **Strict Discipline Isolation:** Automatically targets the `SteelStructureDATA` worksheet and filters exclusively for `Steel Structures / металлоконструкции` records.
* 🛡️ **Zero Double-Counting Protection:**
  * **Touch-Up Exclusion:** Automatically filters out secondary surface-treatment / touch-up painting rows (`Key QTY = 0`), preventing tonnage inflation.
  * **Cross-File Deduplication:** Tracks unique `ACCESS ID` keys across all input workbooks using a thread-safe `ConcurrentDictionary` to eliminate overlapping records.
* ⚖️ **Smart Grating & Unit Normalization:** Automatically detects area-based items (e.g., `Grating / Настил` measured in `m2`) and extracts their true mass in kilograms from the secondary quantity column (`QTY 2`), while converting metric tons (`t`) to kilograms seamlessly.
* 🔍 **Tag Normalization & Frequency-Based Verification:**
  * Parses `COMPONENT TAG`, strips instance serial suffixes (`/001`, `/015`), and normalizes Cyrillic homoglyphs (`А, В, Е, К, М, Н, О, Р, С, Т, Х`) to standard Latin characters.
  * Resolves naming conflicts across databases via **frequency analysis**—discarding technical drawing codes (e.g., `G1-B6110...`) and selecting the canonical material description while flagging anomalies.
* 🎨 **Automated Executive Excel Formatting:** Outputs a clean, styled `.xlsx` workbook with an Excel Table (`ListObject`), frozen headers, auto-fitted columns, text-locked mark IDs (preventing Excel date auto-conversion), and dynamic `SUBTOTAL` summary rows.
* 📦 **Zero-Install Portable Deployment:** Self-contained `.NET 8` build requiring **no administrator privileges** and **no external dependencies**.

---

## ⚙️ How It Works (Data Pipeline)

```mermaid
flowchart LR
    A[Raw .xlsb / .xlsx DBs] -->|Parallel Stream| B[Filter: Steel Structures]
    B -->|Key QTY = 1| C[Exclude Touch-Up]
    C -->|Unique Access ID| D[Deduplicate Rows]
    D -->|Strip /001 & Homoglyphs| E[Normalize Component Tag]
    E -->|m2 -> QTY 2 kg| F[Calculate Net Weight]
    F -->|Frequency Voting| G[Verify Material Name]
    G -->|Batch Insert| H[Styled .xlsx Report]
```

### Column Mapping Specification (`SteelStructureDATA`)
The engine reads data starting from **Row 5** and maps the following source columns:

| Col | Index | Source Header | Purpose in Engine |
| :--- | :---: | :--- | :--- |
| **L** | `11` | `COMPONENT TAG` | Primary assembly mark source (stripped of `/001` suffixes) |
| **T** | `19` | `НАИМЕНОВАНИЕ MATERIAL` | Structural element description (verified via frequency voting) |
| **W** | `22` | `QTY` | Primary quantity / weight |
| **X** | `23` | `UNIT` | Primary unit of measure (`kg`, `t`, `m2`) |
| **Y** | `24` | `QTY 2` | Secondary mass used when primary unit is `m2` (Grating) |
| **Z** | `25` | `UNIT 2` | Secondary unit of measure (`kg`) |
| **AE** | `30` | `Key QTY` | Operation flag (`1` = Erection/Net Weight, `0` = Touch-up/Excluded) |
| **AG** | `32` | `DISCIPLINE` | Filtered for `Steel Structures` / `металлоконструкции` |
| **AI** | `34` | `ACCESS ID` | Global unique row identifier for cross-file deduplication |

---

## 🚀 Quick Start

1. Go to the **[Releases](../../releases/latest)** section on the right side of this repository.
2. Download **`SteelMarksCompiler-Windows-x64.zip`**.
3. Extract the archive to any folder on your PC (e.g., Desktop or a network drive).
4. Launch **`SteelMarksCompiler.exe`** *(no admin rights required)*.
5. Click **"Выбрать файлы БД (.xlsb / .xlsx) и запустить"**, select your source workbooks, and wait for completion.
6. The compiled report (`Сводка_МК_Сверка_YYYY-MM-DD_HH-MM.xlsx`) is automatically saved in the source directory and opened in Excel.

---

## 📊 Output Report Structure

The generated `.xlsx` workbook contains a single structured worksheet (**`Свод_Марок_МК`**) with a dynamic Totals Row:

| Column | Header | Format | Description |
| :---: | :--- | :---: | :--- |
| **A** | `Уникальная марка` | Text (`@`) | Cleaned, deduplicated assembly mark |
| **B** | `Наименование конструкции` | Text | Verified canonical structural element name |
| **C** | `Количество общее, шт` | `#,##0` | Total net piece count across all selected databases |
| **D** | `Общий вес конструкций, кг` | `#,##0.00` | Total net erection mass in kilograms |
| **E** | `Статус сверки наименования` | Text | Verification audit status (`ОК` or details of resolved discrepancies) |

---

## 🛠️ Building from Source

This repository uses **GitHub Actions** (`.github/workflows/build.yml`) to automatically compile and publish portable Windows x64 binaries on every push to `main`.

To build locally using the **.NET 8 SDK**:

```bash
git clone https://github.com
cd SteelMarksCompiler
dotnet publish SteelMarksCompiler.csproj -c Release -r win-x64 --self-contained true -p:PublishSingleFile=false -o ./publish
```

---

## 📄 License

Distributed under the **MIT License**. See [`LICENSE`](LICENSE) for more information.
