# ram-timings-saver


A lightweight Windows system-tray utility that captures **AIDA64 Cache & Memory Benchmark** results (`Read`, `Write`, `Copy`, `Latency`) along with **full RAM timings** (primary, secondary, tertiary, and RTL/IOL) via a global hotkey and logs them into an Excel (`.xlsx`) spreadsheet.

## Features

- **Theme- & color-independent recognition:** Uses **RapidOCR** (PaddleOCR ONNX models) combined with Win32 `WM_GETTEXT` control inspection to read both AIDA64 and timing utilities reliably regardless of window skins or colors.
- **Validation checks:** Verifies that the AIDA64 benchmark window is open, not minimized, and that all 4 Memory fields (`Read`, `Write`, `Copy`, `Latency`) have finished populating.
- **Full RAM timings support:** Reads **ASRock Timing Configurator (ATC)**, **ASUS MemTweakIt**, or **ZenTimings**.
  - **Primary Timings** (`tCL-tRCD-[tRCDWR]-tRP-tRAS CR`) are combined into a single column; validated ATC primary timings take priority over AIDA64.
  - **Secondary Timings** (`tCWL`, `tRFC`, `tREFI`, `tWR`, `tRTP`, `tFAW`, `tRRD_S/L`, `tWTR_S/L`, `tCKE`, etc.) get individual columns.
  - **Tertiary Timings** are grouped into compact columns: `tRDRD (sg/dg/dr/dd)`, `tRDWR (sg/dg/dr/dd)`, `tWRRD (sg/dg/dr/dd)`, and `tWRWR (sg/dg/dr/dd)`.
  - **RTL / IOL & Gear Mode** are placed in their own columns.
- **Run-to-run diff tracking:** Optionally bolds and highlights any timing that changed compared to the previous row, and generates a `Changed (vs prev.)` summary column (both toggleable in Settings).
- **Direct `.xlsx` output:** Writes native Excel spreadsheets using `openpyxl` (Microsoft Excel does not need to be installed) with color-coded group headers and pixel-accurate column auto-fit.
- **Tray & Hotkey workflow:** Runs silently in the background via `pythonw.exe` (automatically elevates to Administrator so it can read elevated utilities like ASRock Timing Configurator without opening a console window).

## Requirements

- **OS:** Windows 10 or Windows 11 (64-bit)
- **Python:** Python 3.10 – 3.13 (make sure **"Add Python to PATH"** is checked during installation)

Required Python packages (installed automatically by `start.bat`):
- `rapidocr`
- `onnxruntime`
- `pillow`
- `openpyxl`
- `pystray`

## Installation & Setup

1. Place `AidaToExcel.pyw` and `start.bat` into a folder (e.g., `C:\Tools\AidaToExcel\`).
2. Double-click **`start.bat`**.
   - On the first run, it will install the required Python packages automatically.
   - `RapidOCR` will download its lightweight ONNX OCR models (~15 MB) on first launch.
3. Accept the **UAC (Administrator)** prompt. Admin privileges are required to capture Win32 controls and window contents of elevated tools like ASRock Timing Configurator.
4. An icon will appear in the Windows system tray (no console window stays open).

## Usage

1. Right-click the tray icon → **Settings...**
   - Choose your target `.xlsx` output file (default: `Documents\AIDA_Memory_Results.xlsx`).
   - Set your preferred global hotkey (default: `Ctrl + Alt + A`).
   - Select or verify your timing utility window from the dropdown (click **Refresh List** if you opened ATC after opening Settings).
   - Toggle diff summary column / bold highlighting as desired.

<details>
<img width="562" height="567" alt="image" src="https://github.com/user-attachments/assets/0f618a72-6e52-47e8-a482-4f6809a0a84f" />

</details>

3. Open **AIDA64 Cache & Memory Benchmark** and run the test.
4. Keep **ASRock Timing Configurator** (or another supported timing tool) open and unminimized.
5. Press your hotkey (or click **Capture & Log Now** in the tray menu) — or click **Test Recognition** inside Settings to preview the parsed values without writing to Excel.

<details>
  <img width="1774" height="183" alt="image" src="https://github.com/user-attachments/assets/1c98403c-65b9-4f0e-9a78-bebaaf5c5fdd" />

</details>
## Files & Diagnostics

- **Config & Logs:** Stored in `%APPDATA%\AidaToExcel\` (`settings.json` and `app.log`).
- **Last captured images (for debugging):** `%TEMP%\AidaToExcel_aida.png` and `%TEMP%\AidaToExcel_atc.png`.
- **Important:** Close the `.xlsx` file in Microsoft Excel before capturing a new row, otherwise Windows will lock the file and prevent saving.
