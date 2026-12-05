# OneNote: unofficial protocols and file formats for reading and writing ink and positioned content

Research date: 2026-12-05. Method: web research only. Nothing was signed into, installed or executed against a live notebook.

Labels used below:
- **[Doc]**: confirmed from Microsoft documentation or an Open Specification.
- **[Src]**: confirmed from a third-party project's source code, docs or issue tracker.
- **[Inf]**: my inference, not yet verified. It needs an empirical test.

---

## 0. TL;DR

| Capability | COM (desktop) | Graph OneNote API | Unofficial: .one file / FSSHTTP |
|---|---|---|---|
| Read ink with exact stroke points | (separate investigation) | **Yes, partly**: `includeInkML=true` is documented only for beta. Points are in himetric from the page's top-left. Some Win32 ink types are missing. | **Yes, reverse-engineered.** `onenote_parser` (Rust, MPL-2.0) reads stroke paths, colour, width/height, pen tip, transparency and container offsets. Ink is **not in the MS-ONE spec**. |
| Read positions of images, printouts, attachments and outlines | — | Yes. `style="position:absolute;left;top"` in px on top-level div/img/object. | Yes. `OffsetFromParentHoriz/Vert` (half-inch units) are in the spec. |
| Write at absolute positions | — | **Only when creating a page.** PATCH cannot add or move absolute-positioned elements. | **Not feasible.** No open-source writer exists. Aspose.Note saves `.one` files but has dropped ink on round-trip. Uploading a `.one` into a live notebook risks breaking it. |
| Write ink | — | Beta only: a multipart POST with a `presentation-onenote-inkml` part. 2017 beta, unvalidated (bad InkML returns 500). | No. |
| Supportability | Supported | Supported, delegated auth only since 2025-03-31 | Unsupported and fragile. Microsoft says not to use the OneDrive API for OneNote content. |

**Recommendation:** use the unofficial path for **read-only ink and position extraction**, as a fallback or a fidelity booster: download the section and parse it with an `onenote_parser`-style reader. **Do not use it for writing.** Write through COM (desktop) or Graph page create/PATCH.

---

## 1. Graph OneNote API: ink and absolute positioning (the official baseline)

### 1.1 `includeInkML=true`

- **[Doc]** The 2017 OneNote dev blog "OneNote Ink Beta APIs" says `GET ~/pages/{id}/content?includeInkML=true` returns "a multipart response with both OneNote 'normal' content as HTML, and OneNote ink content as InkML." The sample uses the **beta** endpoint (`https://www.onenote.com/api/beta/me/notes/pages/{id}/content?includeInkML=true`). https://devblogs.microsoft.com/microsoft365dev/onenote-ink-beta-apis/
- **[Doc]** InkML details from that post:
  - Namespaces: `http://www.w3.org/2003/InkML`, `msink` = `http://schemas.microsoft.com/ink/2010/main`, and emma.
  - Context `ctxCoordinatesWithPressure` with channels **X and Y**: integer, max 32767, `units="himetric"`, 1 per himetric. **F** (pressure): integer, units "dev".
  - `ctxCoordinatesOnly` is also allowed (no pressure).
  - **1 himetric = 1/1000 cm.** The **origin is the top-left corner of the page**, with X increasing right and Y increasing down. Coordinates must be integers.
  - A brush (`inkml:brush`) carries width and height (sample: 100 himetric), **colour** (e.g. `#0000FF`), **transparency** (0–256, 0 = opaque), **tip** (ellipse or rectangle), and **rasterOp** (`copyPen`, `maskPen` or `noOperation`; `maskPen` is the highlighter-style raster op). It also has `ignorePressure`, `antiAliased` and `fitToCurve`.
  - Each `trace` references a context and a brush.
- **[Doc]** Known limitations in that post:
  - GET "does not yet return some ink types", specifically some created by the OneNote Win32 client. The suggested workaround is "treat as drawing" or turning off automatic handwriting recognition.
  - POST does no friendly validation; invalid InkML returns 500.
  - The API is beta and "not production-ready".
- **[Doc]** A 2021 Microsoft Q&A answer from a Microsoft engineer confirms `GET /beta/me/onenote/pages/{id}/content?includeinkML=true`. https://learn.microsoft.com/answers/questions/666739/retrieving-inknode-from-onenote-using-graph.html
  - The response contains **two parts**: the HTML, where ink appears as a placeholder comment `<!-- InkNode is not supported -->`, and the InkML part with the strokes.
  - The HTML part cannot be suppressed.
  - It "failed in Graph Explorer but worked with curl".
  - Export of ink pages to PDF or image is not supported.
- **[Doc]** The v1.0 "Get OneNote content" page documents only `includeIDs` for `pages/{id}/content`. **`includeInkML` is not documented for v1.0.** https://learn.microsoft.com/en-us/graph/onenote-get-content
- **[Inf]** Whether `includeInkML` works on v1.0 today, whether highlighter strokes come through (via `maskPen` or transparency), and whether recognized handwriting (InkWord/InkParagraph) is returned all need an empirical test.

**Aligning ink with the HTML.**
- **[Doc]** Both coordinate systems claim a top-left page origin:
  - HTML absolute elements are positioned "relative to the 0:0 starting position at the top, left corner of the page above the title area". https://learn.microsoft.com/en-us/graph/onenote-abs-pos
  - InkML uses the page's top-left. https://devblogs.microsoft.com/microsoft365dev/onenote-ink-beta-apis/
- **[Inf]** So `px ≈ himetric / 26.458` (assuming CSS 96-dpi px) should overlay ink on the HTML.
  - The docs show px being rounded on round-trip (`top:175px` → `174px`), which suggests an internal unit conversion.
  - Expect ±1 px error.
  - Verify with a calibration page.
- **[Inf]** Ink inside outlines, such as recognized handwriting, may not be in page coordinates. Test this.

### 1.2 Absolute positioning on create and update

- **[Doc]** Rules from https://learn.microsoft.com/en-us/graph/onenote-abs-pos:
  - The body must have `data-absolute-enabled="true"`. Otherwise everything goes into a `_default` div and position settings are ignored.
  - Only `div`, `img` and `object` can be absolute-positioned. They need `style="position:absolute"` and must be **direct children of body**. They cannot be nested; nested positions are ignored with a warning.
  - `top` and `left` are in **px only**. The defaults are `top:120px` and `left:48px`.
  - `width` is allowed on div and img; `height` on img only, since div height is computed. `z-index` and other position attributes are ignored.
  - Output example: `<div data-id="_default" style="position:absolute;left:48px;top:120px;width:624px">`.
- **[Doc]** Output HTML: body is "Always true" for `data-absolute-enabled`. Top-level divs, imgs and objects carry `style` with position and size. https://learn.microsoft.com/en-us/graph/onenote-input-output-html
- **[Doc]** **PATCH limits** (https://learn.microsoft.com/en-us/graph/onenote-update-page):
  - An absolute-positioned div supports **append child only**. It does not support replace or insert sibling.
  - Absolute-positioned `img` and `object` support **no update actions at all**.
  - The `body` target "targets the first div on the page" (append only).
  - Therefore: **you cannot add a new absolutely positioned element to an existing page via PATCH, nor move one.** You can only append content inside an existing absolute div.
  - New positioned elements require creating a page (POST) or a workaround such as recreating the page.
  - **[Inf]** Recreating the page would lose ink that Graph cannot write back faithfully.
- **[Doc]** App-only (application-permission) tokens for the OneNote Graph APIs were retired on **2025-03-31**; only delegated tokens work. https://mc.merill.net/message/MC1011142 and https://learn.microsoft.com/en-us/answers/questions/2280453/why-ms-graph-api-for-onenote-are-updated-to-use-de

---

## 2. MS-ONESTORE and MS-ONE (the `.one` and `.onetoc2` formats)

### 2.1 What is documented

- **[Doc]** **MS-ONE** (OneNote File Format) specifies the persistence format for "hierarchical sets of sections and pages… text, images, tables, note tags, and other types of user-defined content". The latest revision is 3.4, dated 2022-11-15. https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-one/73d22548-a613-4350-8c23-07d15576be50
- **[Doc]** MS-ONE properties are identified by PropertyIDs defined in **MS-ONESTORE** (the revision store: file header, file node lists, transactions, object spaces, revisions and property sets). The MS-ONESTORE 2025 docx is at https://msopenspecs.microsoft.com/files/MS-ONESTORE/%5bMS-ONESTORE%5d-250218.docx and MS-ONE §2.1.12 is at https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-one/e9bf7da8-7aab-4668-be5e-e0c421175e3c
- **[Doc]** **Positions**:
  - `OffsetFromParentHoriz` and `OffsetFromParentVert` are floats giving the offset "**in half-inch increments**, of content from the page origin".
  - They are referenced by `jcidImageNode`, `jcidEmbeddedFileNode`, `jcidOutlineNode` and `jcidTitleNode`.
  - They MUST be set for top-level outlines and titles.
  - Sources: https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-one/5c4992ba-1db5-43e9-83dd-7299c562104d and https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-one/5fb9e84a-c9e9-4537-ab14-e5512f24669a
- **[Doc]** **Images** (`jcidImageNode`, JCID 0x00060011) have these properties:
  - `PictureContainer` (the binary).
  - `LayoutMaxWidth` and `LayoutMaxHeight`.
  - `PictureWidth` and `PictureHeight`.
  - `OffsetFromParentHoriz/Vert`. These are required if the image sits directly on the page and forbidden inside an outline element.
  - `IsBackground`.
  - `ImageFilename`, `DisplayedPageNumber` (used for printout pages), `RichEditTextUnicode` (OCR text), `ImageAltText`, `WzHyperlinkUrl`, `NoteTagStates`, `LayoutAlignment*`, `ImageUploadState`.
  - Source: https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-one/b7bb4d1a-2a57-4819-9eb4-5a2ce8cf210f
- **[Doc]** **Embedded files** are `jcidEmbeddedFileNode`, with the same offset properties. https://msdn.microsoft.com/en-us/library/dd950199(v=office.12)
- **[Doc]** **Cloud packaging (MS-ONESTORE §2.8)** is an "Alternative Encoding Using the File Synchronization via SOAP Over HTTP Protocol":
  - A `Packaging` header: guidFileType `{7B5C52E4-…}` and guidFileFormat `{638DE92F-…}`.
  - Then an MS-FSSHTTPB data element package.
  - guidCellSchemaId is `{1F937CB4-B26F-445F-B9F8-17E20160E461}` for `.one` and `{E4DBFD38-E5C7-408B-A8A1-0E7B421E1F5F}` for `.onetoc2`.
  - §3.5 explains how to read it: storage index → storage manifest → cell manifest → revision manifest → object groups.
  - Sources: https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-onestore/a2f046ea-109a-49c4-912d-dc2888cf0565 and https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-onestore/0ca8cbf7-85dd-4e34-b144-89d1ca16b5e2
  - So a `.one` exists in two binary forms: the classic desktop revision-store file and the FSSHTTPB-packaged form used for cloud/OneDrive downloads. **[Src]** onenote.rs supports both: https://docs.rs/onenote_parser/latest/onenote_parser/

### 2.2 What is not documented: ink (and math)

- **[Src]** Ink is not in MS-ONE. The onenote.rs author's 2026 write-up says: "Ink and drawings: not in the spec. Math equations: not in the spec." https://m-siemens.de/blog/2026/05/decoding-onenote-s-file-format-secrets/ (readable mirror: https://hn.jakechampion.name/reader/https://m-siemens.de/blog/2026/05/decoding-onenote-s-file-format-secrets/). onenote.rs issue #4 says the same: https://github.com/msiemens/onenote.rs/issues/4
- **[Src]** Reverse-engineered ink layout. It uses the normal MS-ONESTORE property-set machinery, so the container is documented but the semantics are not.
  - Object tree: `InkContainer → InkDataNode → InkStrokeNode(s) → StrokePropertiesNode`.
  - `InkDataNode` has an inline `InkBoundingBox` of four optional u32 values.
  - `InkStrokeNode` has an inline `InkPath`.
  - `StrokePropertiesNode` has an `InkDimensions` array of 32-byte entries. Each entry is a tag GUID, logical min/max (int32), a unit enum and a resolution (float32). PropertyID `0x1c00340a` holds this metric table.
- **[Src]** Path encoding is borrowed from **ISF** (Ink Serialized Format, MC-ISF):
  - Values are multi-byte varints (7 bits per byte, high bit = continue) with the low bit as the sign.
  - The first value is a length prefix.
  - The data is laid out dimension-first (all X, then all Y) and is **delta-encoded**, so it must be accumulated.
  - OneNote appears to use only the simplest ISF integer encoding; no Huffman or bit-packing has been seen.
  - Sources: issue #4 and the blog above. Background on ISF: https://en.wikipedia.org/wiki/Ink_Serialized_Format
- **[Src]** Stroke properties recovered: colour (u32), width, height, pen tip, transparency ("0 seems translucent, 255 opaque"). Several are marked "exact meaning not specified". https://docs.rs/onenote_parser/latest/onenote_parser/contents/struct.InkStroke.html
- **[Src]** Ink containers carry `OffsetFromParentHoriz/Vert` (half-inch units) and a bounding box. Coordinates are "ink units" that must be scaled using the metric table. https://docs.rs/onenote_parser/latest/onenote_parser/contents/struct.Ink.html
- **[Src]** Handwriting that OneNote recognized as text is stored as embedded ink inside rich text (InkWord, InkParagraph). Placing it correctly needs paragraph indentation and spacing logic. https://github.com/msiemens/onenote.rs/issues/4
- **[Src]** A 2026 bug report on onenote.rs (PR #47) showed deltas had been treated as absolute coordinates. `absolute_path()` was added as a result, so this area is still being fixed. https://github.com/msiemens/onenote.rs/issues/4
- **[Inf]** Highlighter flag: not identified in public RE work. It is probably encoded through transparency or pen-tip/raster-op properties. Unknown.

### 2.3 Is the revision store fully documented?

- **[Doc]** The container is: MS-ONESTORE (file structure and revisions), MS-ONE (most content types), and MS-FSSHTTPB/D (cloud packaging). Links are above.
- **[Src]** Content semantics have gaps:
  - Ink and math are missing.
  - Several properties are documented only as "meaning not specified".
  - Encrypted (password-protected) sections in the newer "OneNote Online" format use AES-256/SHA-512, and a parser author could not decode them from the spec. The Microsoft Q&A thread has no resolution: https://learn.microsoft.com/en-us/answers/questions/293292/how-to-decode-*-one-files-in-onenote-online-format
- **[Inf]** In principle the spec contains enough to *write* a revision store: CRCs, transactions, file node lists. No public project has done it, though (see §5), and any write would also need the undocumented ink properties.

---

## 3. MS-FSSHTTP / FSSHTTPB / FSSHTTPD ("Cobalt" cell storage)

- **[Doc]** MS-FSSHTTP is a SOAP over HTTP 1.1 protocol with MTOM encoding.
  - It downloads and uploads per-partition changes to files addressed by URL.
  - It supports shared locks (coauthoring), schema locks and exclusive locks.
  - Simultaneous uploads after the first fail with coherency errors, and the client must download, merge and retry.
  - "Incremental file synching" is done through MS-FSSHTTPB.
  - Latest revision: 17.2, 2025-02-18.
  - Sources: https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-fsshttp/6d078cbe-2651-43a0-b460-685ac3f14c45 and https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-fsshttp/05fa7efd-48ed-48d5-8d85-77995e17cc81
- **[Doc]** **OneNote does use it.** "To transfer and synchronize files that are stored on a protocol server running SharePoint… OneNote 2013 or OneNote 2010… [use] MS-FSSHTTP", falling back to WebDAV or FPSE if the server does not speak it. https://learn.microsoft.com/en-us/openspecs/office_protocols/ms-ocproto/58e3d77d-ec75-4f1c-b0d2-78f436fd2d40
  - **[Inf]** Current Microsoft 365 OneNote almost certainly still uses FSSHTTP/FSSHTTPB against SharePoint Online and OneDrive. That is the reason the MS-ONESTORE §2.8 packaging exists. The MS-OCPROTO text names only 2010 and 2013.
- **[Doc]** The server-side SharePoint API `SPUtility.ExecuteCellStorageBinaryRequest` (partitionID, coalesce, etag, lock parameters) shows the server model. https://learn.microsoft.com/en-us/previous-versions/office/developer/sharepoint-2010/gg192744(v=office.14). The SOAP action is `http://schemas.microsoft.com/sharepoint/soap/ICellStorages/ExecuteCellStorageRequest` (https://msdn.microsoft.com/en-us/library/ee553547(v=office.15)).
  - **[Inf]** The endpoint is commonly `/_vti_bin/cellstorage.svc/CellStorageService`. I could not confirm this in the fetched spec text.
- **Auth.** **[Inf]** No source was found confirming that SharePoint Online's cell-storage endpoint accepts Entra ID bearer tokens issued to a third-party app. Office clients authenticate with their own first-party tokens. One vendor note says legacy `/_vti_bin/` paths may not honour OAuth bearer tokens: https://www.ibm.com/support/pages/outdatedout-support-authentication-patterns-sharepoint-online-april-2026. Treat this as **unverified and likely blocked or unsupported** for third-party apps.
- **Can a third party read or write a section incrementally?**
  - **[Inf]** Technically the protocol is fully specified: query changes, put changes, locks.
  - In practice, writing means producing correct FSSHTTPB data elements that encode MS-ONESTORE revisions, object groups and the undocumented ink properties.
  - It also means honouring OneNote's coauthoring and merge semantics against live clients.
  - No public implementation does this for OneNote.
  - Read-only incremental download is more plausible, but auth is the blocker.
- **Open-source and related implementations:**
  - **[Doc]** Microsoft Protocol Test Suites (FileSync and WOPI) include test cases for MS-WOPI, MS-FSSHTTP, MS-FSSHTTPB and MS-FSSHTTPD, with source code. These are test clients, not a library. https://learn.microsoft.com/pt-pt/archive/blogs/officeinteroperability/test-suite-support-for-ms-wopi-and-the-ms-fsshttp-family-of-protocols-is-now-available ; repo: https://github.com/OfficeDev/Interop-TestSuites. **[Inf]** These are C# and could serve as a reference for FSSHTTPB serialization.
  - **[Src]** `marx-yu/FSSHTTP` contains parser tools for FSSHTTP/B/D (`FsshttpbParse.exe`). https://github.com/marx-yu/FSSHTTP
  - **[Src]** `petrsvihlik/WopiHost` (.NET) has optional Cobalt (MS-FSSHTTP) support, but it needs `Microsoft.CobaltCore.dll`. That DLL ships with Office Online Server and SharePoint and **cannot be redistributed**. https://www.github.com/petrsvihlik/WopiHost
  - **[Src]** onenote.rs implements FSSHTTPB *packaging* parsing (read-only). https://www.github.com/msiemens/onenote.rs

---

## 4. Downloading and uploading `.one` via the Graph Drive API or SharePoint REST

- **[Doc]** A notebook in OneDrive is a driveItem with a **`package` facet (`type: "oneNote"`)**. It has no file or folder facet and "should be treated special". https://learn.microsoft.com/en-us/graph/api/resources/package
- **[Doc]** Microsoft guidance: "To interact with OneNote content and resources, you should always use the OneNote API. **Don't use the OneDrive API.**" https://learn.microsoft.com/en-us/previous-versions/office/office-365-api/how-to/onenote-landing. The OneNote Graph docs list backup and restore of sections as a known limitation and point to OneDrive scan guidance instead. https://learn.microsoft.com/en-us/graph/onenote-get-content
- **[Doc]** Known download gotchas, from a Microsoft Q&A thread (https://learn.microsoft.com/en-us/answers/questions/319882/unable-to-download-onenote-file-using-microsoft-gr):
  - A Microsoft employee says `/content` applies to items with a `file` facet, and OneNote items have this null. The thread mixes the package item with the section items inside it.
  - Users report **503 errors downloading `.one` files around 2 GB or larger**, through both `@microsoft.graph.downloadUrl` and `/content`. No resolution.
- **[Src]** Sections downloaded from OneDrive come in the **FSSHTTPB-packaged** form (MS-ONESTORE §2.8), not the desktop revision-store layout. onenote.rs, one2html and Joplin parse these. https://www.github.com/msiemens/onenote.rs ; https://docs.rs/onenote_parser/latest/onenote_parser/
  - **[Inf]** Downloading individual section items under the notebook package via `/drives/{id}/items/{child-id}/content` generally works for normal-size sections; this is how OneDrive web's "Download" works. Expect it to be best-effort and unsupported.
  - **[Inf]** "Empty or stub" downloads can happen if the server has not coalesced recent edits from the cell store into the file stream. Edits made seconds ago in a client may not appear yet. The coalesce concept is visible in `SPUtility.ExecuteCellStorageBinaryRequest(coalesce…)` (link above).
- **Uploading or replacing a `.one` in a live notebook:**
  - **[Doc]** Microsoft says not to move or copy `.one` files into OneDrive with Explorer, because it causes "may not sync correctly". Use OneNote's Share/Move Notebook instead. https://support.microsoft.com/kb/2819334
  - **[Inf]** Overwriting a section's bytes behind the clients' backs creates conflicts with every client's cached revision state. At best clients re-download. At worst they produce conflict pages or a corrupt or duplicated section. **Do not do this on a live notebook.** A safer pattern is a new section file in a scratch notebook, but it still needs a correct `.one` writer, which does not exist in open source.

---

## 5. What OneNote for the web uses on the wire

- **[Doc]** WOPI defines **operations used only by OneNote for the web**: `CheckFolderInfo`, `EnumerateChildren` (folders), **`ExecuteCellStorageRequest`** and **`ExecuteCellStorageRelativeRequest`**. Microsoft adds: "OneNote for the web integration isn't included in the Microsoft 365 – Cloud Storage Partner Program." https://learn.microsoft.com/en-us/microsoft-365/cloud-storage-partner-program/rest/onenote
- **[Doc]** `ExecuteCellStorageRequest` is an HTTP POST to `files/<id>` with `X-WOPI-Override: COBALT`, carrying an MS-FSSHTTP request. The host advertises `SupportsCobalt`. https://msdn.microsoft.com/en-us/library/5c52df20-c7af-4446-9e65-3a1836528f09 ; https://msdn.microsoft.com/en-us/library/271803ad-6b7b-46d3-9ee7-e8ca510bd924
  - So OneNote for the web's backend talks **FSSHTTP/FSSHTTPB (Cobalt) over WOPI** to the storage host.
- **[Inf]** The browser-to-OneNote-web-frontend traffic, where rendering and editing happen, is a private, undocumented protocol. No public reverse-engineering write-ups were found. It is not a viable integration surface.
- **[Doc]** The OneNote JavaScript add-in API (OneNote web only) exposes `InkStroke` and `FloatingInk` objects, with stroke IDs rather than full point data in the documented surface. https://learn.microsoft.com/en-us/javascript/api/onenote/onenote.inkstroke . **[Inf]** It is of limited use outside an add-in context.

---

## 6. Open-source and commercial parsers and writers

| Project | Language / license | Formats | Ink with positions? | Writes `.one`? | Maturity |
|---|---|---|---|---|---|
| **onenote.rs / `onenote_parser`** (msiemens) | Rust, **MPL-2.0** | Desktop revision store, FSSHTTPB (OneDrive download), `.onetoc2`, `.onepkg` (feature flag). Latest 2.1.1. | **Yes.** Strokes (`path`, `absolute_path`), colour, width, height, pen tip, transparency, bounding box, container offsets; recognized-handwriting words. Some semantics still "not specified". | **No** (explicit non-goal) | Stable, semver API, actively maintained (2026 fixes). https://www.github.com/msiemens/onenote.rs ; https://docs.rs/onenote_parser/latest/onenote_parser/ |
| **one2html** (msiemens) | Rust, **MIT** | `.one`, `.onetoc2`, `.onepkg`; OneDrive and desktop 2016/2019/LTSC | Renders via onenote.rs. **[Inf]** probably SVG. | No | Maintained. https://www.github.com/msiemens/one2html |
| **Joplin `@joplin/onenote-converter`** | Rust → WASM + JS (Joplin is AGPL-3.0, **[Inf]**) | OneNote backups, via onenote.rs/one2html | Drawings come out as SVG, converted to images | No | Production use in Joplin. https://cdn.jsdelivr.net/npm/@joplin/onenote-converter@3.6.3/README.md |
| **libmson** (blu-base) | C++/Qt, **LGPL-2.1** | Revision store (partial) | Not implemented; shapes serialization is a TODO | No (planned) | Learning project, "TransactionLogFragment parsing is buggy". https://github.com/blu-base/libmson |
| **pyOneNote** (DissectMalware) | Python, **Apache-2.0** | `.one` (desktop) | No | No | Malware-analysis oriented (dumps embedded files). https://github.com/DissectMalware/pyOneNote |
| **Apache Tika `OneNoteParser`** | Java, Apache-2.0 | `.one` per MS-ONE/MS-ONESTORE | Text extraction only. **[Inf]** No ink. | No | Mature for text search. https://tika.apache.org/3.2.0/api/org/apache/tika/parser/microsoft/onenote/OneNoteParser |
| **Aspose.Note for .NET** | .NET, **commercial** | Loads ONE (2010/2013/2016 and "OneNote Online (SharePoint)") and ONETOC2; **saves ONE**, PDF, images | Since 23.2: `InkDrawing`, `InkWord`, `InkParagraph` nodes with `HorizontalOffset/VerticalOffset`. The stroke-level API is not evident in the reference. | **Yes, but** a 2023 forum ticket (NOTENET-5808) shows **ink completely removed on load→save `.one`** | Commercial, actively released (NuGet 26.x). https://docs.aspose.com/note/net/supported-file-formats/ ; https://reference.aspose.com/note/net/aspose.note/inkdrawing/ ; https://forum.aspose.com/t/aspose-notes-23-8-unable-to-retain-drawing-ink/270551 |
| **marx-yu/FSSHTTP** | C#/Windows tools | FSSHTTP/B/D messages | n/a | n/a | Debug tools. https://github.com/marx-yu/FSSHTTP |
| **MS Interop-TestSuites (FileSync)** | C# (**[Inf]**), MIT (**[Inf]**) | FSSHTTP/B/D client test harness | n/a | n/a (test client) | Official protocol test harness. https://github.com/OfficeDev/Interop-TestSuites |

**.NET options:** apart from Aspose, there is **no native .NET OneNote file parser** of note.

- **[Inf]** For a C#/.NET 10 MCP server, the practical routes are:
  - Wrap `onenote_parser` through a small Rust `cdylib` with a C ABI, called via P/Invoke.
  - Run one2html, or a tiny Rust CLI that emits JSON, as a sidecar process.
  - Port the ink parts (varint/delta decoding is small) on top of a C# MS-ONESTORE reader. That is a large effort.

---

## 7. Recommendation

### (a) Reading ink and positions

- **Best fidelity, supported:** COM `GetPageContent` (being evaluated separately) for desktop users.
- **Cloud, supported but beta:** Graph `pages/{id}/content?includeInkML=true`. It gives himetric strokes with colour, width, transparency and raster op, page-relative. Caveats:
  - Beta and undocumented in v1.0.
  - Some Win32 ink types are omitted.
  - An extra placeholder HTML part.
  - **[Inf]** Alignment with HTML px via ÷26.458 needs a calibration test.
- **Unofficial, viable as read-only:** download section `.one` items from the notebook package (Graph Drive API, delegated `Files.Read`) and parse them with `onenote_parser`. It gives stroke paths, properties and positions for ink, images, embedded files (including printouts) and outlines, without needing Graph's ink support. Risks:
  - Unsupported by Microsoft ("Don't use the OneDrive API").
  - Undocumented ink semantics: units, colour and pen-tip meaning are reverse-engineered and were recently buggy.
  - Possible staleness relative to live edits.
  - Large-file 503s.
  - New-format encrypted sections are unreadable.
  - **Verdict:** a good *fallback and enrichment* path, especially for headless or cloud scenarios without the desktop app. Gate it behind a feature flag and validate it against COM output.

### (b) Writing at positions

- **Unofficial route: not viable.**
  - There is no open-source `.one` writer.
  - Aspose writes `.one` files but has lost ink on round-trip.
  - FSSHTTP writes need first-party-grade auth (unverified for third-party tokens) plus correct revision-store and coauthoring semantics.
  - Uploading a modified `.one` into a live notebook risks sync conflicts or corruption, and Microsoft documents against it.
- **Use instead:**
  - **COM `UpdatePageContent`** for exact positions (desktop).
  - **Graph POST page** with `data-absolute-enabled` and top-level `position:absolute` div/img/object in px.
  - **Graph PATCH** only to append inside existing absolute divs. It cannot create or move positioned elements.
  - Graph ink writing exists only as the 2017 beta multipart `presentation-onenote-inkml` on page **create**.

### Risk register

- **Corruption:** high for any write via file replacement or a hand-rolled FSSHTTP client. Low for read-only.
- **ToS/supportability:** Microsoft's API terms apply to the OneNote API (https://learn.microsoft.com/en-us/previous-versions/office/office-365-api/how-to/onenote-landing). Using undocumented web-app endpoints, or extracting `CobaltCore.dll`, is outside any license. Reading files the user owns via the Drive API with delegated consent is a grey-but-common practice.
- **Breakage:** the reverse-engineered ink format could change with new client versions. The FSSHTTPB packaging is specified and stable. The Graph ink feature has been beta since 2017. App-only Graph auth is already gone (2025-03-31).
