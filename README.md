# PSGN-iLabelNet v1.0 standalone test

Extract ZIP and double-click `Launch-PSGN-iLabelNet.bat` on Windows PowerShell 5.1. No Python or Office dependencies. Configuration is generated locally. No network operation until printer polling on GUI opening or an explicit print/test action. Polling probes the six configured private IPs on port 9100.

## Image scaling parity
`NewScaledImage` creates the exact same `System.Drawing.Bitmap` for the **Preview raster image** action and the `^GFA` ZPL encoder. `Contain` preserves aspect ratio and pads white; `Crop` fills the rectangle and clips; `Stretch` distorts to the requested dimensions. X/Y/Width/Height are in printer dots. ZPL uses a grayscale threshold of 160 for black/white raster conversion; the preview displays the full-colour scaled bitmap, so colour threshold is not identical to ZPL. Inspect printed output before bulk jobs.

## Features
- Tabbed GUI: Designer, Printers, Preview, Jobs, Diagnostics.
- Text entry 12 lines high; barcode object count 0-20; individual tabs for Code128, Code39, EAN13, UPCA, ITF, Codabar, QR, DataMatrix, PDF417; dedicated QR field.
- 60x60 and 60x90 mm presets and other common sizes; configurable DPI.
- Individual printer checkboxes, TCP status, test print, add IP; JSON save/load, ZPL master export, CSV submission logs and startup exception log.

## Limits
- This is a clean **standalone testing build**, not a production release. It does **not** carry forward the v0.7 subnet scanner, Office exports or ZPL `~HS` query. These need reintegration.
- Barcode/QR visual preview is not included; only raster-image preview is included. The ZPL master contains barcode commands. Some symbologies require further firmware-specific validation.
- No actual physical print completion acknowledgement. USB01 is a placeholder and cannot print via raw TCP.
- Windows runtime and printer output are not tested in this build environment.

## v1.1 changes
- Fixed printer-array normalization and added a visible configured-row count. Invalid JSON is backed up and defaults restored.
- Reduced text entry to 10 lines and tightened group positioning.
- Added Template Harvest tab with best-effort LBX/LBF string extraction and optional Tesseract OCR for images (PDF conversion not included).
- Added local System ID collection: computer name, current/logged-on users, Windows OS/build/install date, latest detected hotfix, BIOS serial (Dell service tag when applicable), BIOS firmware, MAC/IP/DNS, and collection timestamp. Click **Use as label text** to copy into Designer.
- System ID collection is local and explicit. Check privacy and label dimensions before printing.

## v1.2 object designer and DNS
- Designer has an object tree with Group, Text, Barcode and Image nodes. Groups may contain nested nodes. Up/Down controls change sibling order; tree order is ZPL output order.
- Object properties include name, data/path, X/Y/Width/Height and barcode type. Apply changes explicitly.
- Layout presets: Custom, Asset ID, Shipping, QR Asset, System ID. Applying a preset replaces the tree after confirmation.
- Proof label displays a scaled canvas, media dimensions in mm/dots and warnings when configured object rectangles exceed label bounds. Barcode proof is a bounding-box approximation, not an encoded barcode image.
- When the scene tree contains objects, ZPL output uses that scene instead of the legacy text/barcode/image fields. JSON job files save and load the scene tree.
- Printers tab supports user-triggered reverse DNS and editable display/DNS names. These are saved in `printers.json`.

## v1.3 canvas interaction
- New Text, Barcode and Image objects are immediately represented on the size-proof canvas. Empty Text objects show a placeholder and outline until edited.
- Click an object on the canvas to select the matching node in the hierarchy. Dragging stages X/Y values in the property editor; it does **not** modify the saved object until **Apply selected object properties** is clicked.
- Applying changes updates the object tree and redraws the canvas. Deleting and reordering objects also redraws the canvas. Selected objects receive a blue outline.
- For nested objects, select a Group node before adding a child. Object draw order follows the tree hierarchy.
- Preview is a size-proofing aid; barcode shapes remain placeholders until a full barcode preview engine is integrated.

## v1.4 simplified designer
The top of Designer now has a **Label style** list and **Start selected style** button:
- **SYSTEM DATA:** collects local system information into the 10-line text editor for review.
- **TEXT ONLY:** shows media and text entry.
- **TEXT and BARCODES:** shows text plus barcode-object tabs; starts with one barcode if none exists.
- **Text and images:** shows text and image scaling controls.
- **Rich Layout Designer:** shows the hierarchical object tree, canvas, size proofing and selected-object properties. If empty, creates an initial text object.

The chosen style is saved in job JSON as `LabelStyle`. Switching from rich mode to a simple style asks before clearing the rich object tree. The other application tabs and printer configuration are preserved. Changes to object properties still require **Apply selected object properties**.

## v1.5 system label enrichment
- SYSTEM DATA adds a centred, double-struck bold-like ZPL header **INGHAMS ENTERPRISES PTY LTD** and a centred bold `EXPIRED` marker if the manually verified warranty expiry date is earlier than today's date.
- Local inventory now includes CPU, installed RAM (GB), computer manufacturer/model, internal disk model(s) and size(s), alongside existing hostname, Windows build/patch, install date, BIOS serial/firmware, MAC/IP/DNS and users.
- Dell warranty lookup opens Dell Australia's official warranty portal. **No automatic Dell API retrieval is implemented**: the user must enter the service tag on Dell's site, verify the warranty expiry and click **Use verified date** in the app. Unknown expiry is not treated as expired.
- Warranty expiry is saved in job JSON; `DateOfPrint` is refreshed during ZPL generation. Verify actual label content and clipping, especially on small media.
