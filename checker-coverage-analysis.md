# Checker Coverage Analysis — Bank Question Đề 1

Analyzed against the question banks the client sent:
- `WORD EXPERT 365 ĐỀ 1` (8 projects)
- `EXCEL SPECIALIST 365 TA ĐỀ 1` (6 projects)
- `PPT SPECIALIST 365 TA ĐỀ 1` (7 projects)

Mapped each task to the `check_type` checkers in `grading-agent/Checkers/` (router has
46 registered types). The `diff-engine/` is **not a grader** — it diffs original vs.
answer files (Open XML, no COM) to *auto-suggest* `check_params` when authoring a
question. It only emits suggestions for ~17 Word / Excel / Ppt change kinds and writes
"manual authoring required" for volatile state. So it does not extend grading coverage.

Legend: ✅ Covered · 🟡 Partial (existence/sub-property only) · ❌ Missing

> **Method caveat:** "Covered" means a checker **code-path exists** (verified by reading
> the C# source), NOT that it was run against the answer files. COM grading needs a live
> Office instance and was not executed in this analysis — the Project files the client
> calls a test suite still need a real run to confirm pass/fail.
>
> **Enum-name caveat:** `ExcelChartChecker`, `ExcelConditionalFmtChecker` and
> `PptAnimationChecker` resolve names through `OfficeEnumMaps`, whose friendly-name tables
> are small. `TryMapOrParse` falls back to `int.TryParse`, so any unmapped value is still
> gradeable **if the author supplies the raw enum integer**. Names NOT currently mapped that
> these exams need: **3-D Pie** (`xl3DPie = -4102`; only 2-D `pie`=5 is mapped), **Swing**
> and **motion-path** PPT effects, and icon-set names like "3 Traffic Lights" (matched by the
> live COM `IconSet.Name`/`ID` string, so the exact string must be known). These stay ✅/🟡
> but flag them: friendly name missing → author must hand-author the raw int / exact string.

---

## WORD EXPERT 365 — verdict: mostly NOT gradeable

Expert-tier tasks (fields, styles definitions, theme sets, mail merge, VBA, protection,
index, content controls) are not covered. Current Word checkers target Specialist features.

| Proj/Task | Requirement | Status | Checker / Gap |
|---|---|---|---|
| P1·T1 | Enable only digitally-signed macros | ❌ | Trust Center *app* setting — not stored in the document; not gradeable from artifact |
| P1·T2 | Insert SaveDate field, format "MMMM d,yyyy" | ❌ | No field checker |
| P1·T3 | Insert Table of Figures, Distinctive format | 🟡 | `word_toc` detects TOC/TOF field exists; cannot verify "Distinctive" format |
| P1·T4 | Change all StyleA1 content → StyleB1 | 🟡 | `word_paragraph_style` verifies applied style at a given location, not "all occurrences" |
| P1·T5 | Small caps on text-box text | ❌ | `word_range_format` supports bold/italic/underline/size/name/color/alignment only — no small-caps property, and `Find` runs on `doc.Content` so text inside a text box isn't targeted |
| P2·T1 | Mail-merge: connect data source, preview record 1 | ❌ | No mail-merge checker (volatile/app state) |
| P3·T1 | Custom color set "Guide", Followed Hyperlink = Dark Red | ❌ | No theme-color checker |
| P3·T2 | Create character style "Task" (color + bold) | ❌ | No style-*definition* checker |
| P3·T3 | Mark index entry (XE) for "4WD" | ❌ | No index/XE checker |
| P3·T4 | Lock "Name" content control (cannot delete) | ❌ | No content-control checker |
| P4·T1 | Combine docs, show changes | ❌ | No compare/merge checker |
| P5·T1 | Modify FileName field to show path | ❌ | No field checker |
| P5·T2 | Pagination: keep all lines together | ❌ | No paragraph-format checker (KeepTogether) |
| P5·T3 | Create recipient list "Mailings" | ❌ | No mail-merge checker |
| P5·T4 | Set document default font 11pt Arial | ❌ | No default-font (docDefaults) checker |
| P6·T1 | Modify Heading 1 style (18pt Arial Black + border) | ❌ | No style-definition checker |
| P6·T2 | Editing restrictions (exceptions, no enforce) | ❌ | No protection checker |
| P6·T3 | SaveDate field | ❌ | No field checker |
| P6·T4 | Replace manual line breaks with paragraph marks | 🟡 | `word_find_text` checks text presence, not break-type structure |
| P6·T5 | Turn off hyphenation | ❌ | No doc-setting checker (`word_page_layout` is orientation/margins/columns only) |
| P7·T1 | Font set "Rest" (Cooper Black / Corbel) | ❌ | No theme-font checker |
| P7·T2 | Modify VBA macro CenturyGothic | ❌ | No VBA checker (vbaProject.bin) |
| P7·T3 | Update index | ❌ | No index checker |
| P7·T4 | Copy macros from Memo template | ❌ | No VBA checker |
| P8·T1 | Enforce track changes w/ password "123" | 🟡 | `word_track_changes` verifies tracking on; password/enforcement lock not verified |

Coverage: 0 full ✅ · 4 partial 🟡 · 21 missing ❌.

---

## EXCEL SPECIALIST 365 — verdict: mostly gradeable (8 gaps)

| Proj/Task | Requirement | Status | Checker / Gap |
|---|---|---|---|
| P1·T1 | Add doc-property tag "Report" | ✅ | `excel_file_property` |
| P1·T2 | Accounting format, 2 decimals | ✅ | `excel_range_format` (number_format) |
| P1·T3 | Filter out "Canada" | ✅ | `excel_filter` |
| P1·T4 | Alt-text on chart | ❌ | `excel_chart` has no alt-text |
| P1·T5 | Full Name "Last, First" function | ✅ | `excel_cell_value` |
| P1·T6 | Print area A6:G45 | ✅ | `excel_print` |
| P2·T1 | Accessibility check + negative-sign display | ❌ | No accessibility checker |
| P2·T2 | Center Across Selection | 🟡 | `excel_range_format` h_align maps general/left/center/right/justify, not xlCenterAcrossSelection |
| P2·T3 | Banded rows table option | ✅ | `excel_table` (banded_rows) |
| P2·T4 | Import data from text file | 🟡 | Verify resulting values/headers via `excel_table`+`excel_cell_value` |
| P2·T5 | IF function | ✅ | `excel_cell_value` |
| P2·T6 | Orientation Landscape | ✅ | `excel_print` |
| P3·T1 | CF Green Fill / Dark Green Text >100000 | ✅ | `excel_conditional_fmt` |
| P3·T2 | Data labels (center) | ✅ | `excel_chart` (data_labels position) |
| P3·T3 | Multi-level sort | ✅ | `excel_sort` |
| P3·T4 | LEFT(4) function | ✅ | `excel_cell_value` |
| P3·T5 | Margins Narrow | ❌ | `excel_print` has no margin param |
| P3·T6 | Freeze rows 1–4 | ✅ | `excel_freeze` |
| P4·T1 | SUM via range name | ✅ | `excel_cell_value` (formula) |
| P4·T2 | Apply "Title" cell style | ❌ | No named-cell-style checker |
| P4·T3 | Chart vertical axis title | ✅ | `excel_chart` (axis_titles) |
| P4·T4 | Line Sparklines | ✅ | `excel_sparkline` |
| P4·T5 | CF 3 Traffic Lights icon set | ✅ | `excel_conditional_fmt` (icon_set) |
| P4·T6 | Repeat print titles | ✅ | `excel_print` (print_title_rows) |
| P5·T1 | Wrap text | ✅ | `excel_range_format` |
| P5·T2 | Named range "SpringSales" | ✅ | `excel_named_range` |
| P5·T3 | MAX function | ✅ | `excel_cell_value` |
| P5·T4 | Insert Note "Money is missing" | ❌ | No comment/note checker |
| P5·T5 | Page breaks (print on 2 pages) | ❌ | `excel_print` has no page-break param |
| P5·T6 | 3-D Pie chart | ✅ | `excel_chart` (chart_type) |
| P6·T1 | Left align, indent 2 | ✅ | `excel_range_format` (h_align + indent_level) |
| P6·T2 | Copy/paste keep column width | 🟡 | Verify values + column_width; can't verify the paste action itself |
| P6·T3 | White, Table Style Medium 1 | ✅ | `excel_table` (style) |
| P6·T4 | Cell hyperlink + display text | ❌ | No Excel hyperlink checker |
| P6·T5 | Formula × range name | ✅ | `excel_cell_value` (formula) |

Coverage: 24 full ✅ · 3 partial 🟡 · 6 missing ❌.

---

## PPT SPECIALIST 365 — verdict: about half gradeable

| Proj/Task | Requirement | Status | Checker / Gap |
|---|---|---|---|
| P1·T1 | Remove hidden props/personal info | 🟡 | `ppt_file_property` can check metadata absence |
| P1·T2 | Line chart from table | ✅ | `ppt_chart` |
| P1·T3 | Trim video 00:10–00:30 | 🟡 | `ppt_media` checks existence only, not trim points |
| P1·T4 | Rename section → "Starting" | ✅ | `ppt_section` |
| P1·T5 | Metal picture style + Marker artistic effect | ❌ | `ppt_shape_effect` = shadow/reflection/glow only |
| P1·T6 | Insert 7×2 table + header text | ✅ | `ppt_table` |
| P2·T1 | Print 5 copies notes, collated | ❌ | App print setting — not saved in file |
| P2·T2 | Slide Zoom link | ✅ | `ppt_zoom` |
| P2·T3 | Insert comment | ❌ | No PPT comment checker |
| P2·T4 | 3D model view + resize 4″ | 🟡 | `ppt_shape_position` covers height; not 3D orientation |
| P2·T5 | New slide from outline import | 🟡 | `ppt_slide` (count/text) |
| P2·T6 | Change cloud shape → sun shape | ❌ | No shape-type checker |
| P3·T1 | Always Open Read-only | ❌ | No presentation-setting checker |
| P4·T1 | Slide master theme = Ion | ❌ | `ppt_master` checks layouts only, not theme name |
| P4·T2 | Wipe transition from left | ✅ | `ppt_transition` (type + effect_option) |
| P4·T3 | SmartArt add "Evaluate" shape | ✅ | `ppt_smartart` |
| P4·T4 | Shape fill White Text 1 + outline Black | ❌ | `ppt_shape_effect` has no fill/line color |
| P4·T5 | Handout master header/footer | ❌ | No handout-master checker |
| P4·T6 | "Swing" animation on 3D model | 🟡 | `ppt_animation` if effect mapped in OfficeEnumMaps |
| P5·T1 | Footer "Draft" on slide 2 only | 🟡 | `ppt_slide_text` checks shape text, not footer placeholder/scope |
| P5·T2 | 3 stars enter bottom-left, 1.5s | ✅ | `ppt_animation` (effect + direction + duration) |
| P5·T3 | Slide show type Browsed at kiosk | ❌ | No presentation-setting checker |
| P5·T4 | Presentation size 16:9 | ❌ | No slide-size checker |
| P5·T5 | Hide background graphics on layout | ❌ | No layout-setting checker |
| P5·T6 | Transition variation Wedge | ✅ | `ppt_transition` (entry_effect + effect_option) |
| P6·T1 | Insert slides from Reforestation.pptx | 🟡 | `ppt_slide` (count/titles) |
| P6·T2 | Group 3 icons | ✅ | `ppt_shape_group` |
| P6·T3 | Crop image (remove black area) | ❌ | No crop checker |
| P6·T4 | Print handout grayscale 3/page | ❌ | App print setting — not saved in file |
| P6·T5 | 3D model view Above Front Left | 🟡 | No 3D orientation check |
| P6·T6 | Summary Zoom slide | ✅ | `ppt_zoom` |
| P7·T1 | Vertically align text box to middle | ❌ | `ppt_slide_text` checks text only, not vertical anchor |
| P7·T2 | Convert bullets → Vertical Box List SmartArt | ✅ | `ppt_smartart` |
| P7·T3 | Insert video Speaking.mp4 | ✅ | `ppt_media` |
| P7·T4 | Alt text = mark as decorative | ❌ | No alt-text/decorative checker |
| P7·T5 | "Down" motion-path animation | 🟡 | `ppt_animation` if motion paths mapped |

Coverage: 12 full ✅ · 9 partial 🟡 · 14 missing ❌ (2 of the missing are genuinely ungradeable print settings).

---

## Missing checkers to build (prioritized)

### Word (largest gap — Expert tier)
1. `word_field` — field code + format (SaveDate, FileName). **High** (3 tasks).
2. `word_style_definition` — verify/define a style's font/size/color/bold/border. **High** (P3·T2, P6·T1).
3. `word_theme` — theme color set & font set, with set name. **High** (P3·T1, P7·T1).
4. `word_paragraph_format` — KeepTogether/KeepWithNext, hyphenation. **Med** (P5·T2, P6·T5).
5. `word_protection` — editing restrictions, enforcement, track-changes password. **Med** (P6·T2, P8·T1).
6. `word_index` — XE marks + INDEX field. **Med** (P3·T3, P7·T3).
7. `word_content_control` — SDT lock/properties. **Med** (P3·T4).
8. `word_default_font` — docDefaults run font. **Low** (P5·T4).
9. `word_mail_merge` — data source / recipient list. **Low** (volatile; P2·T1, P5·T3).
10. `word_vba_macro` — read vbaProject.bin module code. **Low/Hard** (P1·T1, P7·T2, P7·T4).
11. Enhance `word_range_format` (small caps + text-box) and `word_toc` (TOF format).

### Excel (small gaps)
1. `excel_comment` / note. (P5·T4)
2. `excel_hyperlink` — cell hyperlink + display text. (P6·T4)
3. `excel_cell_style` — named cell style (Title). (P4·T2)
4. Enhance `excel_print` — margins preset + page breaks. (P3·T5, P5·T5)
5. Enhance `excel_chart` — alt text. (P1·T4)
6. Enhance `excel_range_format` — Center Across Selection. (P2·T2)
7. (Optional) accessibility / negative-number format. (P2·T1)

### PPT (medium gaps)
1. `ppt_shape_format` — fill + line/outline color. (P4·T4)
2. `ppt_picture_effect` — picture style + artistic effect. (P1·T5)
3. `ppt_comment`. (P2·T3)
4. `ppt_presentation_setting` — slide size, slideshow type, read-only. (P5·T4, P5·T3, P3·T1)
5. `ppt_theme` — master theme name. (P4·T1)
6. `ppt_handout_master` — header/footer. (P4·T5)
7. `ppt_footer` — slide footer text/scope. (P5·T1)
8. `ppt_3d_model` — model orientation/view. (P2·T4, P6·T5)
9. `ppt_shape_type` / shape change. (P2·T6)
10. `ppt_layout_setting` — hide background graphics. (P5·T5)
11. Enhance `ppt_media` (video trim), `ppt_shape_position` (crop), `ppt_slide_text` (vertical anchor), `ppt_animation` (motion paths), add `ppt_alt_text` (decorative).

### Genuinely ungradeable from the saved file
- Print copy/collation/grayscale/N-up settings (PPT P2·T1, P6·T4) — live print-dialog state, not persisted.
- Trust Center macro-security setting (Word P1·T1) — machine setting, not in the document.
- Mail-merge preview state (Word P2·T1) — volatile UI state.
These need either submit-time app-state capture or an auto-pass/manual-review path.

---

## Scope note

Only 3 of the 5 exam folders the client sent were analyzed (the 3 you named).
**`WORD SPECIALIST 365` and `EXCEL EXPERT 365` were not reviewed.** Expect
`EXCEL EXPERT` to mirror the Word-Expert gap (advanced features: macros, data model,
what-if, advanced charts) — i.e. likely large. `WORD SPECIALIST` should look like
Excel Specialist here (mostly covered). Run the same matrix on those two before
treating this as the complete build backlog.
