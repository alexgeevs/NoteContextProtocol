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

## Not yet verified

- **Ink.** The test notebook has no handwriting yet, and the MCP must not create ink. We
  need a real handwritten test page (drawn by the user) to confirm the InkDrawing/ISF
  structure, the coordinate units and highlighter flags.
- Moving pages between sections / subpage level via `UpdateHierarchy`.
- Behaviour on a page whose ink is on top of a printout (z-order, overlap warnings).
- `SyncHierarchy` timing/feedback.
