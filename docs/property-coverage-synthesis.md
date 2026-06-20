# Property-Based Coverage Synthesis — All Sample Exams + 2019 Catalogs

**Date:** 2026-06-20
**Sources read in full:**
- 3 ribbon-tab catalogs (the *universe* of question types): `WORD 2019.html`, `EXCEL 2019.html`, `PPT 2019.html`
- 5 real 365 exams: Word Specialist, Word Expert, Excel Specialist, Excel Expert, PPT Specialist (the `ĐỀ BÀI …docx` question sheets + the per-project starting files & resources)

**Goal:** read every question, group by the *property that must be checked*, and state an honest path to **100% coverage**.

---

## 1. What "100%" actually means (read this first)

There are two different claims hiding in "cover 100%":

- **(a)** every question gets a correct automatic pass/fail *read from the submitted file*.
- **(b)** every question is *handled* — graded automatically where possible, and where the
  effect is genuinely not in the file, handled by an **explicit policy**, with **zero silent
  mis-grades**.

**(a) is false and no taxonomy can make it true** — a handful of tasks (print copies,
AutoRecover interval, Trust-Center macro security) are runtime/app state that is never written
to the `.docx/.xlsx/.pptx`. **(b) is true and is what we commit to.** The authoring-time
`NEEDS_READER` gate (spec §5.1) guarantees an unsupported task is flagged when the admin builds
the question — never mis-graded silently at submit time.

So the deliverable is: **every property → exactly one of four coverage classes.**

### The four coverage classes (policies)

| Class | Meaning | How graded | Count of task-types |
|---|---|---|---|
| **A — auto** | Effect is persisted in the submitted file | One PropertyReader (COM or Open XML), automatic at submit | ~95% |
| **P — produced-file** | Task saves a **new side artifact** (PDF / template / macro-enabled copy / recipient list) | Grade the produced file in a provisioned output folder | ~5 types |
| **S — app-state capture** | Runtime-only state you *want* graded | Desktop app captures the setting at submit (optional, v2) | small |
| **X — auto_pass** | Genuinely runtime, not worth capturing | Free point, **logged** as "not checked" | ~4 types |

**The whole "100%" answer is:** Class A is one finite reader set; Class P needs the
output-folder provisioning (a desktop-app feature, enumerable below); Class S/X is the
**short, named residual** that cannot be read from the file. Nothing falls through silently.

---

## 2. The genuinely-not-in-file residual (Class S / X) — the entire list

This is the honest limit. It is **~4 task types**, all enumerable:

| Task type | Appears in | Why not in file | Default policy |
|---|---|---|---|
| Print **copies / collation / grayscale / N-up / Note Pages** | PS P2·T1, PS P6·T4, P19 #4 | Print is a runtime command; nothing written to file | **X** (auto_pass) or **S** if required |
| **AutoRecover** save interval (every 6 min) | EE P2·T1 | Excel application option, per-machine | **X** |
| **Trust Center** macro security (enable signed / disable all) | WE P1·T1 | Trust Center is a machine setting, not the document | **X** |
| Mail-merge **live preview** of record N | WE P2·T1 | Preview is a view state. **The data-source connection itself IS persisted → Class A** | **X** for the preview only |

> Note the split: **print copies** (runtime, X) vs **print area/titles/orientation/margins/
> page-breaks** (persisted page-setup, **Class A**). Same word "print", different class. Don't
> conflate them.

Everything below this line is **Class A unless marked P**.

---

## 3. Produced-file tasks (Class P) — the enumerable set

These don't modify the submitted file; they create an artifact in the candidate's `Documents`
folder. Gradeable, but the desktop app must capture the output folder, not just the main file.

| Task | Exam | Artifact to grade |
|---|---|---|
| Save copy as **plain-text** "Memo" | W19 #8 | `Memo.txt` exists + content |
| Save as **Word 2019 template** (no macros) | W19 #9 | `.dotx` exists + format |
| Save as **macro-enabled** "Learning", remove open-password | WS P4·T7 | `Learning.docm` exists, not encrypted |
| Save presentation as **PDF** "Risk" | P19 #3 | `Risk.pdf` exists |
| Create **recipient list** "Mailings" (1 entry Paul/Bento) | WE P5·T3 | `Mailings.mdb`/`.csv` exists + row |

**Same provisioning** (a per-session writable `Documents/` tree with the resource files already
placed) is what every *"from the Documents/Pictures/Videos/3D Objects folder"* task needs. The
sample exams already ship these resource trees (`History.txt`, `Dollar.png`, `Speaking.mp4`,
`Information.accdb`, `Memo.dotm`, `Reforestation.pptx`, …).

---

## 4. WORD — readers grouped by property

Legend: ✅ existing checker reusable · 🔧 extend existing · 🆕 new reader. Class A unless noted.

| reader_id | Property checked | Example tasks | Status |
|---|---|---|---|
| `doc.property` | title / category / tag / company / keywords | W19 #1,#2 | 🆕 |
| `doc.inspect.metadata` | hidden props & personal info removed (read **absence**) | WS P1·T1, W19 #3 | 🆕 |
| `doc.compat_mode` | converted out of compatibility mode | WS P2·T1, W19 #6,#7 | 🆕 |
| `doc.encryption` | password-to-open present / removed | WS P4·T7 | 🆕 |
| `word.range.format` | bold/italic/underline/size/name/color/highlight/align + **small caps**/all-caps/text-effect/clear-format + **text-box targeting** | WS P2·T3, WS P5·T3, WS P5·T5, WE P1·T5, W19 #11,#12,#13 | 🔧 |
| `word.paragraph.format` | alignment, line spacing (1.3 / exactly 14pt), **keep-lines-together** (pagination), indent, columns (preset/count/line-between/spacing) | WE P5·T2, WS P1·T5, W19 #19,#20,#52,#53,#54 | 🔧 |
| `word.style.applied` | applies an existing style (Heading 2, Intense Emphasis, Title) | WS P4·T6, W19 #21,#22,#23 | ✅ |
| `word.style.definition` | a style's **definition** (Heading 1 = 18pt Arial Black + 1pt border; new char style "Task"; redefine StyleA1→StyleB1) | WE P6·T1, WE P3·T2, WE P1·T4 | 🆕 |
| `word.list` | list level, restart numbering (1–6), continue numbering, bullet char (font+code), **picture bullet** | WS P1·T4, WS P3·T5, WS P4·T5, W19 #14–18 | 🔧 |
| `word.table` | split, merge cells, cell margins/spacing, distribute columns, convert text↔table, sort, autofit, repeat-header, table style | WS P2·T5, WS P3·T1, WS P4·T3, WS P5·T4, WS P6·T2, W19 #26–33 | 🔧 |
| `word.toc` | TOC (Automatic Table 1), levels shown, **Table of Figures (Distinctive)**, update | WS P1·T6, WE P1·T3, W19 #57,#58 | 🔧 |
| `word.field` | **SaveDate** field w/ date format, **FileName** field path | WE P1·T2, WE P6·T3, WE P5·T1 | 🆕 |
| `word.footnote` / `word.endnote` | insert footnote text; convert endnote→footnote | WS P6·T4, W19 #59,#60 | 🆕 |
| `word.comment` | insert / delete / resolve comment | WS P1·T3, WS P4·T4, WS P6·T3, W19 #62,#63 | 🆕 |
| `word.track_changes` | combine docs + show changes; enforce tracking + **password "123"**; accept/reject | WE P4·T1, WE P8·T1, W19 #64 | 🆕 |
| `word.protection` | editing restrictions (read-only except region), enforcement flag, password **hash** | WE P6·T2, WE P8·T1 | 🆕 |
| `word.index` | mark XE entry (1st occurrence), INDEX field, update | WE P3·T3, WE P7·T3 | 🆕 |
| `word.content_control` | SDT lock ("cannot be deleted") | WE P3·T4 | 🆕 |
| `word.theme.color_set` / `word.theme.font_set` | custom color set "Guide" (Followed-Hyperlink Dark Red); font set "Rest" (Cooper Black / Corbel) | WE P3·T1, WE P7·T1 | 🆕 |
| `word.default_font` | docDefaults run = 11pt Arial Regular | WE P5·T4 | 🆕 |
| `word.hyphenation` | autoHyphenation off | WE P6·T5 | 🆕 |
| `word.section` | section break (continuous / next-page) | WS P4·T1, W19 #55,#56 | 🆕 |
| `word.header_footer` | display Integral header; footer field | WS P3·T3, WE P5·T1, W19 #39 | 🆕 |
| `word.watermark` | "Draft 1" watermark on all pages | WS P2·T2 | 🆕 |
| `word.style_set` | Black & White / Centered style set | WS P3·T6, W19 #47 | 🆕 |
| `word.page_setup` | margins, orientation, single-page orientation, page border | W19 #48,#49,#50,#51 | 🆕 |
| `word.text_content` | find/replace text, delete word, symbol insert (Webdings 252 / Trademark), replace line-break→paragraph | WS P3·T2, WS P5·T5, WS P2·T4, WE P6·T4, W19 #24,#25,#45 | 🆕 |
| `word.text_box` | insert text into named text box | WS P6·T5, W19 #46 | 🔧 (shared w/ range.format) |
| `word.smartart` | SmartArt node text/order, insert shape, shape effect, alt-text, color | WS P4·T2, W19 #40–43 | 🆕 |
| `word.picture` | wrapping (Tight/Square), border color, artistic effect, **alt-text decorative** | WS P5·T2, WS P6·T1, WS P2·T6, WS P3·T4, W19 #36,#37,#38 | 🔧 |
| `word.bookmark` | add named bookmark | W19 #44 | 🆕 |
| `word.citation` | citation placeholder | W19 #61 | 🆕 |
| `word.3dmodel` | insert 3D model in-line | W19 #34 | 🆕 |
| `word.mail_merge` | data-source connection (persisted ✅); recipient list (Class **P**); preview (Class **X**) | WE P2·T1, WE P5·T3 | 🆕 |
| `word.vba.module` | macro module text — modify (CenturyGothic→Calibri Light), copy from Memo template. **Confirmed in-file** (`vbaProject.bin`) | WE P7·T2, WE P7·T4 | 🆕 (highest effort) |
| `word.accessibility` | apply first recommended fix (alt text / header row) — read the changed property | W19 #5 | 🔧 (reuses picture/table readers) |

---

## 5. EXCEL — readers grouped by property

| reader_id | Property checked | Example tasks | Status |
|---|---|---|---|
| `excel.cell.format` | **number_format** (Accounting 2dp, custom month, `#00100`), font, fill, align, wrap, indent, borders | ES P1·T2, ES P5·T1, ES P6·T1, EE P3·T3, EE P4·T3, E19 #3,#11,#14 | 🔧 (also fixes detector gap: number_format) |
| `excel.conditional_format` | color scale / **data bar (gradient+border color)** / icon set (3 Traffic Lights) / highlight rules / **formula-based** / modify existing | ES P3·T1, ES P4·T5, EE P1·T2, EE P3·T1, EE P5·T2, E19 #8,#13 | 🔧 |
| `excel.cell.style` | named cell style (Title) | ES P4·T2, E19 #9 | 🆕 |
| `excel.range.name` | define name on a range | ES P5·T2, E19 #12 | 🆕 |
| `excel.formula` | formula text **or** value — TEXTJOIN/SORT/MAXIFS/IF/LEFT/RANDARRAY/AVERAGEIF/range-name use/uppercase/expand | ES many, EE many, E19 #43–54 | ✅ |
| `excel.table` | name, style (White Medium 1), banded rows/cols, total row, convert↔range, ungroup | ES P2·T3, ES P6·T3, EE P1·T1, E19 #18,#19,#22,#28,#29,#33 | ✅ |
| `excel.filter` | filter column (Canada / MP / starts-with Ba) — volatile, COM | ES P1·T3, E19 #37,#40 | ✅ |
| `excel.sort` | multi-level / custom-order sort | ES P3·T3, E19 #39,#41 | ✅ |
| `excel.chart` | type, title, data labels, axis title, legend, data table, source range, **alt text**, style/color, layout, histogram/pie/line/clustered | ES P2·T2, ES P4·T3, ES P5·T6, EE P1·T4, E19 #16,#20,#24–27,#31,#32,#34 | 🔧 (add alt-text) |
| `excel.sparkline` | line sparkline | ES P4·T4, E19 #21 | ✅ |
| `excel.pivot` | create pivot, modify (blank line, layout), pivot chart, slicer | EE P2·T4,T5,T6, EE P4·T1,T2 | 🆕 |
| `excel.scenario` | scenario manager (named scenario, changing cell) | EE P3·T4 | 🆕 |
| `excel.note` / `excel.comment` | new note text | ES P5·T4 | 🆕 |
| `excel.hyperlink` | cell hyperlink target + display text + ScreenTip | ES P6·T4, E19 #30 | 🆕 |
| `excel.freeze` | freeze panes (rows 1–N) — volatile, COM | ES P3·T6, E19 #55,#56 | ✅ |
| `excel.print` | print area, print titles, orientation, **margins (Narrow)**, **page breaks** | ES P1·T6, P2·T6, P3·T5, P4·T6, P5·T5, E19 #57,#58 | 🔧 (add margins/breaks) |
| `excel.protection` | protect sheet (lock A4:C14 + password "456"), protect workbook structure (password "123") — **hash in file** | EE P4·T5, EE P5·T1 | 🆕 |
| `excel.import` | import text file → table, header row | ES P2·T4, E19 #38 | 🆕 |
| `excel.show_formulas` | display formulas instead of values | E19 #54 | 🆕 |
| `excel.dimension` | exact column width, paste retaining source width | ES P6·T2, E19 #5 | 🆕 |
| `excel.vba.module` | edit "Resort" macro (style name). **Confirmed in-file** (`.xlsm` `vbaProject.bin`) | EE P5·T3 | 🆕 (shares Word VBA infra) |
| `excel.accessibility` | fix first recommended issue + negative-number display option | ES P2·T1 | 🔧 |
| `excel.autorecover` | save interval — **Class X** | EE P2·T1 | — |

---

## 6. POWERPOINT — readers grouped by property

| reader_id | Property checked | Example tasks | Status |
|---|---|---|---|
| `doc.inspect.metadata` | hidden props & personal info removed | PS P1·T1, P19 #1 | 🆕 (shared) |
| `doc.property` | title text | P19 #2 | 🆕 (shared) |
| `ppt.read_only` | Always Open Read-Only | PS P3·T1 | 🆕 |
| `ppt.section` | rename / create section | PS P1·T4, P19 #7,#8 | 🆕 |
| `ppt.slide_ops` | duplicate / delete / hide / unhide / reorder slide | P19 #5,#6,#7 | 🆕 |
| `ppt.transition` | type (Wipe/Rotate/Wedge), effect option (From Left), duration | PS P4·T2, PS P5·T6, P19 #42,#43,#44 | ✅ |
| `ppt.animation` | entrance (Fly-In from corner, From Left), **motion path (Down)**, 3D-anim (Swing), order, duration, stars-from-bottom-left | PS P4·T6, PS P5·T2, PS P7·T5, P19 #45–49 | 🔧 |
| `ppt.theme` | slide-master theme (Ion) | PS P4·T1 | 🆕 |
| `ppt.slide_size` | On-screen 16:9 / custom W×H | PS P5·T4, P19 #51 | 🆕 |
| `ppt.footer` | slide footer text + scope (except title) | PS P5·T1, P19 #38 | 🆕 |
| `ppt.handout_master` | left header / left footer | PS P4·T5, P19 #56 | 🆕 |
| `ppt.notes_master` | remove date placeholder | P19 #57 | 🆕 |
| `ppt.master_layout` | duplicate layout + placeholders, picture bullet on layout, **hide background graphics** | PS P5·T5, P19 #54,#55 | 🆕 |
| `ppt.shape.fill` / `ppt.shape.line` | shape fill (White Text 1), outline (Black Bg 1), text fill color | PS P4·T4, P19 #23 | 🆕 |
| `ppt.shape.effect` | shadow (Inside Top-Left, distance 3pt), reflection, glow, bevel | P19 #25 | ✅ |
| `ppt.shape.geometry` | aspect-ratio lock + double height, resize-to-match, align top, **vertical-middle align**, group | PS P6·T2, PS P7·T1, P19 #20,#21,#24,#26,#27 | 🔧 |
| `ppt.shape.type` | replace shape (cloud → sun) | PS P2·T6 | 🆕 |
| `ppt.shape.crop` | crop image (remove black, align edges, keep size) | PS P6·T3, P19 #22 | 🆕 |
| `ppt.picture.style` / `artistic_effect` | Metal style + Marker effect | PS P1·T5, P19 #17 | 🆕 |
| `ppt.picture.alt_text` | mark decorative | PS P7·T4, P19 #18 | 🆕 |
| `ppt.background` | bg picture + transparency 75% | P19 #50 | 🆕 |
| `ppt.table` | insert N×M + header text, banded-columns style, delete col/row | PS P1·T6, P19 #14,#15,#16 | 🆕 |
| `ppt.chart` | line chart from table, change type (Clustered Bar), data table + legend keys | PS P1·T2, P19 #31,#32,#33 | 🔧 (shares Excel chart) |
| `ppt.smartart` | convert bullets → Vertical Box List, insert shape after, node text | PS P4·T3, PS P7·T2, P19 #13,#30 | 🆕 |
| `ppt.media.video` | insert video, **trim start/end** | PS P1·T3, PS P7·T3, P19 #39 | 🔧 |
| `ppt.media.audio` | fade-in 3s, play across slides, loop | P19 #40 | 🆕 |
| `ppt.model3d` | view (Above Front Right/Left), resize height, animation | PS P2·T4, PS P6·T5, P19 #28,#29 | 🆕 |
| `ppt.zoom` | slide zoom / section zoom / summary zoom (link set) | PS P2·T2, PS P6·T6, P19 #34,#35,#36 | 🆕 |
| `ppt.hyperlink` | convert text → hyperlink, display text | P19 #37 | 🆕 |
| `ppt.text.format` | align top, all-caps, vertical anchor, 2-column bullets, highlight (Draw highlighter) | PS P7·T1, P19 #11,#12,#41 | 🔧 |
| `ppt.import_outline` | new slide(s) from outline doc | PS P2·T5, P19 #10 | 🆕 |
| `ppt.insert_slides` | insert slides from another pptx (reuse) | PS P6·T1, P19 #9 | 🆕 |
| `ppt.comment` | insert comment text | PS P2·T3 | 🆕 |
| `ppt.slideshow` | kiosk / browsed, manual advance, custom show | PS P5·T3, P19 #52,#53 | 🆕 |

---

## 7. The solution, stated

1. **One PropertyReader per property** (the tables above). The reader is used both to *detect*
   the change at authoring time and to *read* the candidate's value at grade time — so a new
   feature is **one reader**, not a detector + checker + param UI.

2. **Coverage class per property.** ~95% are **Class A** (auto, from the submitted file). The
   non-file residual is the **~4 named task types** in §2 (Class X auto_pass, logged). The
   **~5 produced-file task types** in §3 are Class P (need output-folder provisioning).

3. **Reader backlog is finite and bounded by the MOS objective domains.** Counting 🆕/🔧 across
   all three apps and both catalogs: roughly **35–40 readers** to reach full coverage of the
   *entire 2019 catalog + all five 365 exams* — not just the 5 sample exams. Because MOS exam
   objectives are a fixed published list, a future bank in the same track (Word Specialist,
   Word Expert, etc.) **reuses these readers**; new readers are only needed if Microsoft adds a
   new exam objective.

4. **No silent mis-grade, ever.** At authoring time, a change in a region no reader covers →
   `NEEDS_READER`; the admin sees it before the question is publishable. That is what makes the
   100% claim **(b)** honest.

### Honest bottom line
- **Can we automatically grade everything in `sample_exam/`?** Yes — every task maps to Class
  A/P/X above. The only tasks not read from the file are the 4 runtime types in §2, which are
  `auto_pass` (free point, logged) unless you add submit-time app-state capture.
- **If the bank expands, will you write more code?** Only if a *new property* appears that no
  reader covers — and you'll know at authoring time, not at grade time. Within the current MOS
  objective domains, expansion reuses the existing readers.

---

## 8. Required follow-ups before implementation

- **Answer files don't exist yet.** The sample folders contain only starting files + resources.
  The reference-based design needs the admin to *produce* one answer file per task; those become
  the test suite (spec §10). Provision a per-session writable `Documents/` tree (already shipped
  as resources) so "from the … folder" and produced-file tasks work.
- **Add Class P (produced-file) to the data model** — the spec's `policy` field currently has
  only `auto`/`auto_pass`; extend to `auto | auto_pass | produced_file | app_capture`.
- **VBA is in-file** (confirmed: `Memo.dotm`, `Project 5.xlsm` carry `vbaProject.bin`) — so
  `word.vba.module` / `excel.vba.module` are Class A, not non-persistent. Still highest effort;
  candidate for deferral but not for `auto_pass`.
