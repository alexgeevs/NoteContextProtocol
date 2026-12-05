# User inputs (verbatim)

Every instruction the user has given for this project, in order, verbatim except that
spelling is corrected and private details are removed. Text under "Claude's question" is context only, so the numbered
answers can be read on their own; it is not a requirement.

---

## 1. Initial brief — 2026-12-05

> Your goal: make a OneNote MCP server. Note: spawn "codex exec" or something like that on luna, and you can ask what the actual OneNote MCP surfaces (if you can't see it then give me a prompt to give to chatgpt on the web who definitely does have it). You can go into [a local folder] to see code which was previously used to access OneNote. What this MCP should do is improve on the actual one by actually surfacing handwriting. Hopefully it would work as follows: read page, 3 options, attachments/background, which outputs files to be read. option 2: print, which takes an effective screenshot of the entire area of this one page, in good enough quality that an image model would be able to tell handwriting at the smallest pen width on the uploaded page. option 3: specific area, model gives coordinates, and gets 2 outputs, both attachments and ink, and just ink, as images. As for writing, 3 options: insert attachment, including pdf (printout or just pdf), images, text (to be pasted in as text), or just the model writing text rather than txt or md file, as well as other accepted file types as files. option 2: I'm actually not sure what other things the model would be doing. handwriting should not be allowed. So not sure otherwise. Create a local git repository, that is what you will be working in. Now, ponder on the matter, and let me know any and all questions you may have on the matter.

## 2. Mid-turn note — 2026-12-05

> Note: the tools in that folder didn't work too well. The pdfs were slightly pixelated. And overall the agent didn't carry out my instructions to their utmost accuracy.

## 3. Mid-turn note — 2026-12-05

> Note: for an agent writing something into onenote, it should be able to choose the coordinates, and then be given a picture of finished result (focusing on the area of change).

## 4. Answers to Claude's questions — 2026-12-05

### General preamble

> No changes should take place to my existing university folders. And you should hopefully not change much without asking outside of your working directory.

### Backend pathway

Claude's question: use the OneNote desktop app (COM; exact positions, ink strokes, vector PDF, positioned inserts) rather than Microsoft Graph (cloud)?

> 1. OK, well can we investigate two pathways, the desktop app if it has an official thing, but also unofficially whatever code/protocol it and the web onenote use to get and send information. But stroke data does sound like a very good thing to get.

### Setup and access

Claude's Q1: may this MCP use the OneNote desktop app, and is the UCL account signed in there?

> 1. Yes, you may use it. Please test on the "Alex's Notebook" "quick notes" section, or make a new section, rather than my actual university ones.

Claude's Q2: should the MCP see every notebook, or only an allowlist?

> 2. This MCP should be configurable. We are making one that would work with my account here, but other students, or just generally other onenote users, should be able to use it as well.

Claude's Q3: which clients will use the MCP?

> 3. Several, wide variety, and preferably with the option of hosting the local mcp server out to web chat models, depending on how much effort and cybersecurity that actually takes.

Claude's Q4: is C#/.NET acceptable?

> 4. Not my domain, your decision to make.

Claude's Q5: install Git for Windows or keep WSL git; local only or GitHub remote?

> 5. I installed it and configured it. Use the alexgeevs/NCP remote. Write down my exact inputs to you as one file there. Keep it organised, and you yourself should be using a Language server for which language you choose as available.

### Read option 1: attachments / background

Claude's Q6: only files, or also typed text as text?

> 6. Typed text as text as another option, but prioritise files as the ordering would be hard to figure out (top to bottom, by y coordinate of the first line of a text box).

Claude's Q7: when a printout and its source PDF are both present, return the original PDF rather than OneNote's rendered images?

> 7. Return the printout. My pixelation complaint was actually about the quality that codex or claude code, whoever made the last upload, had uploaded. They had uploaded a lower-quality printout compared to what I get when I do it manually. But as stated it should also be possible to download just the files, but the images are better in cases where there is handwriting or additional notes, as is my case, and also when there are different screenshots of additional charts on the side.

Claude's Q8: return a manifest of each item's position on the page?

> 8. Yes. I personally will prioritise use of the full page or page area screenshot-type-action, which would include an overlay of all the items the user could have inserted as seen by the user, so keep that in mind as well.

### Read option 2: print whole page

Claude's Q9: low-res overview plus overlapping sharp tiles, or one large image?

> 9. overview + more specific outputs will do then.

Claude's Q10: choose resolution so the thinnest stroke is at least ~2 px wide?

> 10. If this only appears in one place, and we decide on the several overlapping pictures, the pictures of that area can be greater detail and smaller area.

Claude's Q11: overlay a coordinate grid/ruler on the print?

> 11. Yes.

### Read option 3: area

Claude's Q12: coordinate units?

> 12. Onenote's own page units will do.

Claude's Q13: ink-only image — keep colours and pen widths? Does highlighter count as ink?

> 13. Yes, and highlighter counts as highlighting, if it looks approximately rectangle-shaped treat it as a coloured rectangle. Colours should be kept, and so should pen widths, when I write I am careful that my handwriting is distinguishable (larger uses larger pen width, smaller uses smaller), although legibility is not the programme's decision point, that's for the model.

Claude's Q14: allow the agent to request higher zoom on an area?

> 14. Yes.

### Writing

Claude's Q15: after a write, show before and after, or only after?

> 15. I would assume the before is already given, but yes, let's give both.

Claude's Q16: if the chosen position overlaps existing content (especially handwriting): refuse, warn, or allow?

> 16. warn. From my experience handwriting is above a slide. However, I have had an instance where manually increasing the size of a slide resulted in a different slide being hidden.

Claude's Q17: plain text, OneNote formatting from Markdown, and/or LaTeX equations?

> 17. Onenote formatting will do. So would LaTeX, although at the point of latex I personally would just get a pdf.

Claude's Q18: PDF default (attachment / printout / both), page range, printout resolution?

> 18. for me, printout works by uploading a pdf and then clicking the printout button. I assume the attachment should probably be placed somewhere at the top of the page, or at the top of the printout. Having a page range option would be very good. Default should be both, at high resolution (see complaint on whatever the last coding agent did last time when uploading my scans).

Claude's Q19: attach any file type, or an approved list?

> 19. Attach any file type as attachment, as long as onenote allows it, no warranty though.

Claude's Q20: which extra write operations?

> 20. create pages and sections, rename move and reorder pages, but also change page hierarchy (subpages and the like). The configuration of who can do what should be configured by section. Delete only what the agent itself inserted, and otherwise the ability to highlight any changes done to the user (where? I don't know. I personally would prefer a local programme if we decide to go off of the desktop app).

Claude's Q21: block moving/deleting existing handwriting, or anything not agent-created?

> 21. Yes, no moving or deleting existing handwriting. If handwriting is on top of a slide (same coordinates) then by default require user permission to change.

Claude's Q22: confirm each write, or back up and log first?

> 22. Backup everything first, then record a log for later review.

### Navigation and the rest

Claude's Q23: list/search tools; include OneNote handwriting recognition in search?

> 23. Yes. One can use onenote's handwriting-recognition, I doubt it would do much in many cases.

Claude's Q24: rely on OneNote sync for iPad-written pages?

> 24. Yes. Consider running sync as soon as a model calls this mcp, if running sync is an accessible function, but otherwise fine.

Claude's Q25: what specifically went wrong with the previous agent?

> 25. uploaded bad-resolution scans of my written notes. Furthermore, was fairly bad at not creating duplicates, and didn't follow my note structure in onenote as well as I would have hoped.

## 5. Test data — 2026-12-05

> I have downloaded my STAT0004 notebook, to show that Week 5 "Plots challenge" page demonstrates one thing which went wrong with programmatic upload, the slides are squares, they should be rectangles (they should be the shape of the standard pdf). Week 7 includes handwritten text, use that as a test. You can install the claude-plugins-official plugin, yes.

## 6. Security prompt and stack decision — 2026-12-05

> Windows antivirus is flagging this. Are you sure whatever you are doing is official, approved, and safe?

> see latest screenshot as evidence.

Claude's options: (1) turn Smart App Control off, (2) sign builds, (3) build in Windows PowerShell 5.1.

> Use 3 for now. The others could be considered in the long run.
