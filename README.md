# DISPIMG Support — Excel Add-In (`.xll`)

Adds native Microsoft Excel support for WPS Office's embedded cell-image formula:

```excel
=_xlfn.DISPIMG("ID_16357BA3B9B242EAAF6161914D65055A",1)
```

When spreadsheets created in WPS Office are opened in Microsoft Excel, `DISPIMG` cells normally show `#NAME?` and hide the embedded pictures. This add-in extracts the embedded images directly from the `.xlsx` archive (`xl/cellimages.xml`, `xl/_rels/cellimages.xml.rels`, and `xl/media/*`), eliminates `#NAME?`, and places each image cleanly inside its cell (or merged cell) with aspect ratio preserved.

## Features

- **Native `=DISPIMG(ImageId, Mode)` Excel function** — eliminates `#NAME?` errors.
- **Auto-Load on Open** — automatically detects WPS `cellimages.xml` when you open an `.xlsx` file and renders all `DISPIMG` images into their cells.
- **Home Tab Ribbon Controls (`DISPIMG Images`)**:
  - **Load All Images** — renders all `DISPIMG` cells across the entire workbook.
  - **Load Sheet** — renders `DISPIMG` cells on the active worksheet only.
  - **Convert (Shareable)** — embeds all images permanently and clears the `=DISPIMG(...)` formulas so you can save and send the file to anyone who does not have this add-in.
  - **Clear Images** — removes rendered `DISPIMG_` pictures from the active sheet.
  - **Auto-Load on Open** — toggle automatic rendering on workbook open.
- **Zero duplicate stacking** — re-running replaces previously rendered images cleanly.
- **Merged cell aware** — fits images inside `MergeArea` when a `DISPIMG` formula sits in a merged cell, with `xlMoveAndSize` enabled.

## Quick Install

1. Double-click **`Install.bat`** (automatically detects 64-bit vs 32-bit Excel, copies the standalone `.xll` to `%APPDATA%\Microsoft\AddIns\DispImgSupport.xll`, and enables it in Excel).
2. Restart Microsoft Excel.
3. Open your `.xlsx` file — images load automatically, or click **Home → DISPIMG Images → Load All Images**.

### Manual Install

1. In Excel, go to **File → Options → Add-ins**.
2. At the bottom, next to **Manage: Excel Add-ins**, click **Go…**.
3. Click **Browse…** and select:
   - `dist\DispImgSupport-64bit.xll` (for 64-bit Excel — most modern installs)
   - `dist\DispImgSupport-32bit.xll` (for 32-bit Excel)
4. Click **OK**.

## Uninstall

Double-click **`Uninstall.bat`**.

## Rebuilding from Source

Run `powershell -ExecutionPolicy Bypass -File build.ps1`.
