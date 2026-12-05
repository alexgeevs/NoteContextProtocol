# Findings: OneNote desktop COM API (pathway A)

Date: 2026-12-05. Machine: Windows 11, OneNote (Microsoft 365) 16.0.20625.20142.
Scripts: `spikes/com/`. All tests ran against **Alex's Notebook** only
(on personal OneDrive), in a new section **NCP Test**.
No UCL notebook is open in the desktop app, and none was touched.

## Environment facts

- COM class `OneNote.Application` is registered and works.
- **PowerShell 7 fails** on COM `[ref]` out-params ("Unexpected HRESULT"); Windows
  PowerShell 5.1 works. The real server will be .NET, using the interop directly.
- Methods available: GetHierarchy, GetPageContent, GetBinaryPageContent,
  UpdatePageContent, UpdateHierarchy, CreateNewPage, DeleteHierarchy,
  DeletePageContent, OpenHierarchy, Publish, **SyncHierarchy**, NavigateTo,
  FindPages, FindMeta, GetHyperlinkToObject, GetWebHyperlinkToObject, MergeSections,
  QuickFiling, OnHierarchyChange/OnNavigate events.
  → `SyncHierarchy` exists, so "sync when the MCP is called" is possible (requirement 24).

## Build/runtime environment constraints (found 2026-12-05)

- **Smart App Control is in enforce mode** (`HKLM\SYSTEM\CurrentControlSet\Control\CI\Policy`
  `VerifiedAndReputablePolicyState=1`). It blocks our own unsigned build outputs, both
  `.exe` and, inconsistently, `.dll` loaded by the signed `dotnet.exe` host. Code
  Integrity log events 3033/3077/3118. PowerShell 5.1 scripts (COM + WPF) are not blocked.
- **OneNote's type library is registered for Win32 only** (`TypeLib\{0EA692EE-…}\1.1\0\Win32`
  = `ONENOTE.EXE\3`), so 64-bit late binding (`dynamic`, PowerShell 7) fails in
  `GetITypeInfoFromIDispatch` with 0x80004005. Fix: an early-bound `[ComImport]`
  interface whose vtable order comes from that type library (CLSID
  `{DC67E480-C3CB-49F8-8232-60B0C2056C8E}`, ProgID `OneNote.Application.15`).

## Experiment 1: positioned write (all succeeded)

One `UpdatePageContent` call inserted the following. Coordinates are in points
(1/72 in) from the page's top-left, which are OneNote's own page units:

| Item | Requested | Read back |
|---|---|---|
| Outline (rich text, bold/italic, bullet) | x=36 y=90 | x=36 y=90; width auto-sized |
| Image 800×500 png | x=400 y=90, 300×187.5 | exact |
| PDF attachment (`InsertedFile`) | x=36 y=330 | exact (icon 54×64.8) |
| TXT attachment | x=200 y=330 | exact |
| 2 printout pages (`Image isPrintOut="true"`) | x=36 y=420 / 1270, 595×842 | exact, flag kept |

- **Printouts can be created directly** (`isPrintOut="true"`) from images we render
  ourselves, so we choose the resolution. `GetBinaryPageContent` returned the
  **byte-identical PNG** (3718×5262 px for an A4 page, about 450 dpi). OneNote does not
  re-compress, so the earlier agent's pixelation came entirely from the resolution it chose.
- Each object gets a stable `objectID`, which is what we will log to support
  "delete only what the agent inserted".
- Authorship (`author`, `lastModifiedBy`, timestamps) is exposed per object.

## Experiment 2: OneNote's own exports (Publish)

| Format | Result |
|---|---|
| PDF | 3 A4 pages, vector |
| XPS | works |
| EMF | first print page only (600 dpi frame) |
| MHT | works |

**Publish is a print layout, not a picture of the canvas.** It adds a header (title/date)
and a footer, **clips content past the right margin** (the image at x=400..700 is cut),
and **moves objects to the next page** instead of splitting them (the printout requested
at y=420 starts on PDF page 2). We therefore cannot map page coordinates onto
Publish output reliably. See `spikes/com/results/publish-pdf-page1.png`.

**Consequence:** "print" and "area" renders need our own compositor:
- images/printouts: full-resolution binaries from `GetBinaryPageContent`, drawn at exact Position/Size;
- ink: stroke data (`InkDrawing` / ISF) drawn with WPF `StrokeCollection`, keeping colour, width and highlighter;
- typed text: drawn from the Outline XML (rich text → WPF text layout); approximate but close;
- attachments: icon + filename at their position;
- overlay: coordinate grid and item outlines/IDs.

A useful second check would be a real screenshot of the OneNote window (NavigateTo +
zoom + capture). It is not yet tested.

## Experiment 3: real handwriting (STAT0004 Week 7, read-only)

The user opened STAT0004 (UCL SharePoint) in the desktop app for testing. Only
GetHierarchy, GetPageContent and GetBinaryPageContent were called, so nothing was written.
No notebook content is committed to this repo.

- Week 7 "Untitled page": 174 `InkDrawing` elements, 1 Image (a screenshot with
  `OCRText`/`OCRToken` = OneNote's own OCR), 1 Outline.
- Each `InkDrawing` has `Position`, `Size` (pt), `objectID`, `lastModifiedTime` and a
  `CallbackID`. `GetBinaryPageContent` returns **ISF** (Ink Serialized Format; header
  `00 D2 01 …`), which WPF `System.Windows.Ink.StrokeCollection` loads directly.
- **ISF coordinates are absolute page coordinates.** WPF bounds × 72/96 equal the XML
  Position to within about half a pen width (for example 392.85 DIP × 0.75 = 294.6 pt vs XML
  x = 295.15). The renderer can therefore draw strokes as-is, scaled pt→px.
- Per-stroke DrawingAttributes give colour, width, height, tip and `IsHighlighter`.
  On this page: black 1.0 pt ×137, cyan 1.4 pt ×20, red 2.8 pt ×17, no highlighter.
- WPF rendered all strokes cleanly at 150 dpi (render kept locally, not committed).
- Ink drawn here sits on its own (no Outline parent), so the z-order and overlap checks
  can use the XML boxes.

## Experiment 4: the "square slides" bug (STAT0004 Week 5 "Plots challenge", read-only)

- The printout images are stored as **1280×720 px (16:9)** but displayed with
  `Size 570×540 isSetByUser="true"` (ratio 1.056). The uploader forced a fixed box,
  which squashes every slide nearly square. 1280 px across 570 pt is also only about 160 dpi.
- The images sit **inline inside an Outline/OE** (no own Position), which is how
  OneNote lays out a printout that follows an attachment.
- 3 of the images returned `0x8004200F`/COMException from GetBinaryPageContent: the
  binary hasn't been downloaded to this machine yet. The MCP must report "not
  available locally (sync pending)" rather than fail, and may trigger a sync/retry.

**Rules for the writer that follow from this:**
1. A printout image's Size is always computed from the source PDF page's own
   width/height (MediaBox/CropBox, honouring /Rotate). Never use a fixed box.
2. Render resolution is chosen per page (≥300 dpi default, configurable), never a fixed pixel width.
3. After writing, read back every Image and assert stored px ratio ≈ displayed ratio
   (tolerance 0.5 %), and that px/pt ≥ the configured dpi/72. Fail loudly otherwise.

## Not yet verified

- Highlighter ink (no example yet) and ink with pressure/variable width.
- Moving pages between sections / subpage level via `UpdateHierarchy`.
- Behaviour on a page whose ink is on top of a printout (z-order, overlap warnings).
- `SyncHierarchy` timing/feedback.
