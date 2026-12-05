# The official OneNote connector, compared

Before building NCP we checked what the official OneNote connector (the Microsoft OneNote
app available to ChatGPT/Codex, which works through Microsoft Graph) offers. This is our own
summary, from asking an agent that had the connector to describe its tools (December 2026).

## What it offers
About 29 tools, covering:

- **Navigation:** list owned and shared notebooks, section groups, sections and pages. Page
  listings include subpage level and order.
- **Reading:** fetch a page as HTML, extract its text or tables, export it as Markdown, and list
  or download the images and attachments it references. Downloading is limited to the user's own
  pages.
- **Search:** by page title or by text.
- **Writing:** create notebooks, sections, section groups and pages (from HTML); append to a
  page; make targeted edits (append, insert, prepend, replace); copy a page to another section;
  delete a page. It can also add images, files and PDF printouts.

## What it does not offer, and NCP does
| Need | Official connector | NCP |
|---|---|---|
| Handwriting (ink) | No ink or stroke tool; whether ink appears in any resource is not guaranteed | Every stroke, with its colour and pen width, rendered at a resolution chosen from the thinnest pen |
| A picture of the page as the user sees it | None; the Markdown export explicitly drops images, attachments and layout | `print_page` (overview plus tiles) and `render_area` (everything, and handwriting only) |
| Positions on the page | Page order and level only, with no coordinates | Exact position and size of every item, in page points |
| Writing at a chosen place | Appends or edits by HTML target | Inserts at x/y coordinates, with overlap checks and before/after images |
| Protecting handwriting | No such concept | Never writes, moves or deletes ink; covering ink needs the user's approval |
| Backups and audit | None | A page backup before every write, a change log, and deletes limited to NCP's own insertions |
| Printout quality | Printout rendering is up to the service | 300 dpi by default, keeping each PDF page's own shape, read back and verified after writing |
