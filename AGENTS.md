# PSGN-iLabelNet v1.1 agent handoff

## Mission
Windows PowerShell 5.1 WinForms label printing and local template harvesting. The source is `PSGN-iLabelNet.ps1`, launcher `Launch-PSGN-iLabelNet.bat`. All files are local; no cloud services.

## Current capabilities
- Printer profiles in `printers.json`: `Name`, `Host`, `Port`. The list is normalized on load; invalid JSON is backed up and defaults restored. Preserve user profiles before updates.
- Printer checkboxes, TCP 9100 polling and test prints. No physical job acknowledgement.
- ZPL text, Code128, Code39, EAN13, UPCA, ITF, Codabar, QR, DataMatrix, PDF417, monochrome `^GFA` image raster.
- 10-line GUI text entry, image scaling Contain/Crop/Stretch, saved JSON jobs, ZPL export.
- Template Harvest tab: LBX/LBF best-effort ASCII/UTF-16 string extraction, image OCR via optional Tesseract; PDF conversion not implemented.
- Local System ID: Win32_OperatingSystem, Win32_BIOS, Win32_NetworkAdapterConfiguration, Get-HotFix, quser. Explicit user action only.
- Startup log `logs/startup.log`; print log `logs/jobs.csv` with submission status only.

## Interoperability
Jobs are JSON objects with Width, Height, DPI, Text, Image, ImageX, ImageY, ImageWidth, ImageHeight, ImageFit, QRValue, BarcodeObjects, Copies and Printers. BarcodeObjects array has Type, Value, X, Y, Height. Printers is an array of destination IP strings. No schema version yet.

## Safety and validation
- Do not silently scan networks or transmit print jobs. Keep confirmation before printing.
- Do not infer printer readiness from TCP reachability.
- Local ID can contain user names and network identifiers; avoid sending off-host or printing sensitive values without authorization.
- LBX/LBF are potentially proprietary/compressed; do not claim exact layout recovery from string harvesting.
- Runtime testing on Windows PowerShell 5.1 and physical printers remains outstanding.

## Next engineering work
1. Run Pester and Windows GUI smoke tests, including printer array regression and load/save round trip.
2. Validate ZPL symbology syntax and check digits per printer firmware.
3. Add actual monochrome ZPL raster preview and bounds warnings.
4. Integrate subnet scanning, printer `~HS` decoding, printer status and Office/PDF exports from earlier prototypes.
5. Add schema versioning, structured job lifecycle, and privacy controls for system labels.

## v1.2 scene graph
- `Scene` JSON field contains hierarchical objects with `Kind`, `Name`, `Text`, `X`, `Y`, `Width`, `Height`, `Symbology`, `Image`, `Children`.
- Tree order controls draw order. Group nodes contain children and do not themselves render.
- Layout presets replace scene after confirmation. Scene output takes precedence over legacy job fields when non-empty.
- Proof is approximate: text and image previews plus barcode bounding boxes; physical ZPL encoding is separate. Bounds warnings compare object rectangles to label dot dimensions.
- Printer profile supports optional `DNS` property. DNS lookup only occurs on explicit button click, and names are editable.

## v1.3 canvas event contract
- `MouseDown` hit-tests visible leaf nodes from last to first, selects the tree node and captures drag offset.
- `MouseMove` updates only staged X/Y NumericUpDown fields; the scene is unchanged until Apply.
- Apply updates selected node Tag and redraws `ProofScene`; object creation/deletion/reorder also refreshes the canvas.
- `CanvasToDots` accounts for PictureBox Zoom letterboxing and uses media dimensions/DPI. Bounds warnings are advisory, not automatic clipping prevention.

## v1.4 style-routing contract
- `LabelStyle` JSON property records one of five exact display names.
- `SetDesignerStyle` controls visibility of existing WinForms sections; the rich scene graph is authoritative only in Rich Layout Designer mode.
- `Start selected style` explicitly applies the chosen starting mode. SYSTEM DATA triggers local CIM collection, not remote inventory.
- Switching from rich to simple clears the scene only after confirmation. Preserve saved jobs before switching styles.

## v1.5 system data / warranty
- `GetLocalSystemId` reads Win32_Processor, Win32_ComputerSystem, Win32_DiskDrive (excluding USB), Win32_OperatingSystem, Win32_BIOS and network adapters. Failures produce `Unavailable`, not invented values.
- `WarrantyExpiry` uses ISO `yyyy-MM-dd` in job JSON, only set when operator confirms a verified date. `WarrantyStatus` is `UNKNOWN`, `EXPIRED` or in-warranty by entered date.
- Official Dell Australia warranty portal is opened on request. No Dell TechDirect OAuth credentials or API integration is present; do not claim automatic lookup.
- ZPL SYSTEM DATA mode adds a centred enterprise header and an EXPIRED marker only when verified expiry precedes local date. Physical print, centring and media fit require testing.
