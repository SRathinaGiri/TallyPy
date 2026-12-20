# Tally HMG Exporter

This folder contains the native HMG/Harbour **Tally Exporter** for Windows.

- `TallyExporter.prg` is the HMG user interface.
- `tally_service.prg` is the native Tally HTTP, XML/TDL, parsing, and CSV layer.
- `TallyExporter.hbp` is also the HMG IDE project: `TallyExporter.prg` is listed
  first and contains `Main()` and the main window.

The application uses Windows `WinHttp.WinHttpRequest.5.1` for HTTP and
`MSXML2.DOMDocument.6.0` for XML parsing. Both are Windows components, so the
deployed application does not need plug-ins or additional application DLLs.

## Build

The project targets the latest 64-bit toolchain installed at `D:\hmg5`.

```bat
build.bat
```

The build produces `TallyExporter.exe` in this folder. `TallyExporter.hbp`
contains the Harbour project definition and `TallyExporter.rc` embeds the
application icon plus the **Tally XML Exporter** startup splash.

To work in HMG IDE, open `TallyExporter.hbp`. Its companion
`TallyExporter.hbc` contains the IDE/build configuration; the first project
module, `TallyExporter.prg`, is the main program.

## Use

1. Start Tally and enable its HTTP/XML server (normally port `9000`).
2. Open the required company in Tally.
3. Run `TallyExporter.exe` and select **Connect**. Empty company and date fields
   are populated from the active company.
4. Select **Load**. The program injects temporary TDL collections and reads
   ledger, voucher, stock-item, and inventory-entry XML. Alternatively, use
   **Connect + Load** to perform both operations in one step.
5. Choose an export folder and select **Export**.

The top toolbar provides Connect, Connect + Load, Load, Cancel, Browse, Export,
Clear, About, and Exit commands with icons and explanatory tooltips. Load is
enabled only after a successful connection.

Generated files:

- `vouchers.csv`
- `allvouchers.csv`
- `ledgers.csv`
- `stock_items.csv`
- `stock_vouchers.csv`

The UI uses virtual grids so it can display every loaded row without copying
the complete datasets into grid controls. Voucher and inventory requests are
split by calendar month to keep Tally responses manageable. CSV files are
UTF-8 with a BOM and are streamed to disk row-by-row.

Line breaks and tabs inside names and narrations (usually from names pasted
out of Excel) are exported as a single space, so ledger and stock-item names
match across the CSV files. Two masters that differ only by a line break will
show the same name; ledgers can still be told apart by `MasterID`.

The first tab summarizes row counts for all five datasets and shows Amount,
Debit Amount, Credit Amount, and Debit minus Credit totals for Vouchers and
All Vouchers.

The About window displays the embedded splash artwork and links directly to
the HMG source folder in this repository.

## Native deployment

Copy only `TallyExporter.exe` to another Windows 10/11 computer. The executable
links the Harbour/HMG application and compiler runtimes statically; the target
computer supplies the standard Windows UCRT, WinHTTP, and MSXML components.

