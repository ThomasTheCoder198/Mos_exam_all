using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DiffEngine.Models;

namespace DiffEngine.Diffors.Excel;

/// <summary>
/// Diffs two .xlsx files using the Open XML SDK. No COM; no Office required.
/// </summary>
public sealed class ExcelDiffer : IDocDiffer
{
    public List<DiffResult> Diff(string originalPath, string answerPath)
    {
        using var orig = SpreadsheetDocument.Open(originalPath, false);
        using var ans  = SpreadsheetDocument.Open(answerPath,  false);

        var results = new List<DiffResult?>();
        results.Add(DetectNamedRange(orig, ans));
        results.Add(DetectPrintArea(orig, ans));
        results.Add(DetectFreeze(orig, ans));
        results.Add(DetectFilter(orig, ans));
        results.Add(DetectSort(orig, ans));
        results.Add(DetectCellValue(orig, ans));
        results.Add(DetectTable(orig, ans));
        results.Add(DetectCellFormat(orig, ans));
        results.Add(DetectConditionalFmt(orig, ans));
        results.Add(DetectChart(orig, ans));
        results.Add(DetectSparkline(orig, ans));
        results.Add(DetectFileProperty(orig, ans));

        return results.Where(r => r != null).Cast<DiffResult>().ToList();
    }

    // ─── Named Ranges ────────────────────────────────────────────────────────

    private static DiffResult? DetectNamedRange(SpreadsheetDocument orig, SpreadsheetDocument ans)
    {
        var origNames = GetUserDefinedNames(orig);
        var ansNames  = GetUserDefinedNames(ans);

        var added = ansNames.Where(a => !origNames.ContainsKey(a.Key)).ToList();
        if (added.Count == 0) return null;

        var first = added[0];
        return new DiffResult(
            "excel_named_range",
            new() { ["name"] = first.Key, ["refers_to"] = first.Value },
            Confidence: 1.0,
            ManualReviewHint: added.Count > 1 ? $"Multiple named ranges added: {string.Join(", ", added.Select(x => x.Key))}" : null
        );
    }

    private static Dictionary<string, string> GetUserDefinedNames(SpreadsheetDocument doc)
    {
        var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var names  = doc.WorkbookPart?.Workbook.DefinedNames;
        if (names == null) return result;

        foreach (var dn in names.Elements<DefinedName>())
        {
            string name = dn.Name?.Value ?? string.Empty;
            if (name.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase)) continue;
            string refVal = dn.Text?.Trim() ?? string.Empty;
            if (!string.IsNullOrEmpty(name))
                result[name] = refVal;
        }
        return result;
    }

    // ─── Print Area ───────────────────────────────────────────────────────────

    private static DiffResult? DetectPrintArea(SpreadsheetDocument orig, SpreadsheetDocument ans)
    {
        var origAreas = GetPrintAreas(orig);
        var ansAreas  = GetPrintAreas(ans);

        foreach (var kvp in ansAreas)
        {
            if (!origAreas.TryGetValue(kvp.Key, out string? origArea) || origArea != kvp.Value)
            {
                string sheetName = kvp.Key;
                string range     = kvp.Value;
                int bang = range.LastIndexOf('!');
                if (bang >= 0) range = range[(bang + 1)..];
                range = range.Replace("$", "").ToUpperInvariant();

                return new DiffResult(
                    "excel_print",
                    new() { ["sheet"] = sheetName, ["print_area"] = range },
                    Confidence: 1.0
                );
            }
        }
        return null;
    }

    private static Dictionary<string, string> GetPrintAreas(SpreadsheetDocument doc)
    {
        var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var names  = doc.WorkbookPart?.Workbook.DefinedNames;
        if (names == null) return result;

        foreach (var dn in names.Elements<DefinedName>())
        {
            if (dn.Name?.Value?.Equals("_xlnm.Print_Area", StringComparison.OrdinalIgnoreCase) != true) continue;
            uint? localId = dn.LocalSheetId?.Value;
            string refVal = dn.Text ?? string.Empty;
            if (localId.HasValue)
            {
                string sheetName = GetSheetName(doc, (int)localId.Value) ?? $"Sheet{localId + 1}";
                result[sheetName] = refVal;
            }
        }
        return result;
    }

    private static string? GetSheetName(SpreadsheetDocument doc, int zeroBasedIndex)
    {
        var sheets = doc.WorkbookPart?.Workbook.Sheets?.Elements<Sheet>().ToList();
        if (sheets == null || zeroBasedIndex >= sheets.Count) return null;
        return sheets[zeroBasedIndex].Name?.Value;
    }

    // ─── Freeze Panes ─────────────────────────────────────────────────────────

    private static DiffResult? DetectFreeze(SpreadsheetDocument orig, SpreadsheetDocument ans)
    {
        var origFreezes = GetFreezes(orig);
        var ansFreezes  = GetFreezes(ans);

        foreach (var kvp in ansFreezes)
        {
            string sheetName            = kvp.Key;
            (int ansRows, int ansCols)  = kvp.Value;

            if (!origFreezes.TryGetValue(sheetName, out var origF) || origF != (ansRows, ansCols))
            {
                var cp = new Dictionary<string, object?> { ["sheet"] = sheetName };
                if (ansRows > 0) cp["frozen_rows"] = (object)ansRows;
                if (ansCols > 0) cp["frozen_cols"] = (object)ansCols;
                return new DiffResult("excel_freeze", cp, Confidence: 1.0);
            }
        }
        return null;
    }

    private static Dictionary<string, (int Rows, int Cols)> GetFreezes(SpreadsheetDocument doc)
    {
        var result = new Dictionary<string, (int, int)>(StringComparer.OrdinalIgnoreCase);
        var sheets = doc.WorkbookPart?.Workbook.Sheets?.Elements<Sheet>().ToList() ?? [];

        foreach (var sheet in sheets)
        {
            string? id = sheet.Id?.Value;
            if (id == null) continue;
            string sheetName = sheet.Name?.Value ?? string.Empty;

            var wsPart = doc.WorkbookPart?.GetPartById(id) as WorksheetPart;
            if (wsPart == null) continue;

            var pane = wsPart.Worksheet.SheetViews
                ?.Elements<SheetView>().FirstOrDefault()
                ?.Elements<Pane>().FirstOrDefault();

            if (pane?.State?.Value != PaneStateValues.Frozen) continue;

            int rows = (int)(pane.VerticalSplit?.Value   ?? 0.0);
            int cols = (int)(pane.HorizontalSplit?.Value ?? 0.0);
            if (rows > 0 || cols > 0)
                result[sheetName] = (rows, cols);
        }
        return result;
    }

    // ─── AutoFilter ───────────────────────────────────────────────────────────

    private record FilterInfo(string SheetName, string? Criteria, string? ColumnHeader, string? TableName);

    private static DiffResult? DetectFilter(SpreadsheetDocument orig, SpreadsheetDocument ans)
    {
        var origKeys = GetFilterSheetNames(orig);
        var ansFilters = GetFilterInfos(ans);

        foreach (var fi in ansFilters)
        {
            if (origKeys.Contains(fi.SheetName)) continue;

            var cp = new Dictionary<string, object?> { ["sheet"] = fi.SheetName };
            if (!string.IsNullOrEmpty(fi.ColumnHeader)) cp["column"] = fi.ColumnHeader;
            if (!string.IsNullOrEmpty(fi.Criteria))     cp["criteria"] = fi.Criteria;
            if (!string.IsNullOrEmpty(fi.TableName))    cp["table"] = fi.TableName;

            bool needsHint = string.IsNullOrEmpty(fi.ColumnHeader);
            return new DiffResult(
                "excel_filter", cp, Confidence: needsHint ? 0.75 : 0.9,
                ManualReviewHint: needsHint ? "Add 'column' header name from the sheet" : null
            );
        }
        return null;
    }

    private static HashSet<string> GetFilterSheetNames(SpreadsheetDocument doc)
    {
        var result = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var sheet in doc.WorkbookPart?.Workbook.Sheets?.Elements<Sheet>() ?? Enumerable.Empty<Sheet>())
        {
            if (sheet.Id?.Value is not string id) continue;
            var wsPart = doc.WorkbookPart?.GetPartById(id) as WorksheetPart;
            if (wsPart?.Worksheet.Elements<AutoFilter>().Any() == true)
                result.Add(sheet.Name?.Value ?? string.Empty);
        }
        return result;
    }

    private static List<FilterInfo> GetFilterInfos(SpreadsheetDocument doc)
    {
        var result  = new List<FilterInfo>();
        var ss      = GetSharedStrings(doc);
        var sheets  = doc.WorkbookPart?.Workbook.Sheets?.Elements<Sheet>().ToList() ?? [];

        foreach (var sheet in sheets)
        {
            if (sheet.Id?.Value is not string id) continue;
            string sheetName = sheet.Name?.Value ?? string.Empty;
            var wsPart = doc.WorkbookPart?.GetPartById(id) as WorksheetPart;
            if (wsPart == null) continue;

            var af = wsPart.Worksheet.Elements<AutoFilter>().FirstOrDefault();
            if (af == null) continue;

            // Which column has the active filter criteria?
            var filterCol = af.Elements<FilterColumn>().FirstOrDefault();
            int? colId = (int?)filterCol?.ColumnId?.Value; // 0-based offset from AutoFilter start col

            // Resolve the column letter from the filter ref (e.g. "A1:F11" → start col A)
            string? colHeader = null;
            if (colId.HasValue && af.Reference?.Value is string afRef)
            {
                string startCol = new string(afRef.TakeWhile(char.IsLetter).ToArray());
                int startIdx = ColLetterToIndex(startCol);
                string targetLetter = ColIndexToLetter(startIdx + colId.Value);
                colHeader = GetHeaderInRow1(wsPart, targetLetter, ss);
            }

            string criteria = af.Descendants<Filter>().FirstOrDefault()?.Val?.Value ?? string.Empty;

            // Check if the filter sits on a table
            string? tableName = null;
            foreach (var tblPart in wsPart.TableDefinitionParts)
            {
                string tblRef = tblPart.Table.Reference?.Value ?? string.Empty;
                if (!string.IsNullOrEmpty(tblRef) && tblRef.Equals(af.Reference?.Value, StringComparison.OrdinalIgnoreCase))
                {
                    tableName = tblPart.Table.Name?.Value;
                    break;
                }
            }

            result.Add(new FilterInfo(sheetName, criteria, colHeader, tableName));
        }
        return result;
    }

    // ─── Sort ─────────────────────────────────────────────────────────────────

    private static DiffResult? DetectSort(SpreadsheetDocument orig, SpreadsheetDocument ans)
    {
        var ss = GetSharedStrings(ans);
        foreach (var sheet in ans.WorkbookPart?.Workbook.Sheets?.Elements<Sheet>() ?? Enumerable.Empty<Sheet>())
        {
            if (sheet.Id?.Value is not string id) continue;
            string sheetName = sheet.Name?.Value ?? string.Empty;

            var ansPart = ans.WorkbookPart?.GetPartById(id) as WorksheetPart;
            if (ansPart == null) continue;

            var ansSort = ansPart.Worksheet.Elements<SortState>().FirstOrDefault();
            if (ansSort == null) continue;

            var origSheet = orig.WorkbookPart?.Workbook.Sheets?.Elements<Sheet>()
                .FirstOrDefault(s => string.Equals(s.Name?.Value, sheetName, StringComparison.OrdinalIgnoreCase));
            var origPart = origSheet?.Id?.Value is string origId
                ? orig.WorkbookPart?.GetPartById(origId) as WorksheetPart
                : null;
            var origSort = origPart?.Worksheet.Elements<SortState>().FirstOrDefault();

            if (ansSort.OuterXml == origSort?.OuterXml) continue;

            var condition  = ansSort.Elements<SortCondition>().FirstOrDefault();
            bool descending = condition?.Descending?.Value == true;

            string? colHeader = null;
            if (condition?.Reference?.Value is string colRef)
            {
                string colLetter = new string(colRef.TakeWhile(char.IsLetter).ToArray()).ToUpperInvariant();
                colHeader = GetHeaderInRow1(ansPart, colLetter, ss) ?? colLetter;
            }

            var cp = new Dictionary<string, object?> { ["sheet"] = sheetName };
            if (colHeader != null) cp["sort_field"] = colHeader;
            cp["order"] = descending ? "descending" : "ascending";

            return new DiffResult(
                "excel_sort", cp, Confidence: colHeader != null ? 0.9 : 0.7,
                ManualReviewHint: colHeader == null ? "Verify sort_field column name from the sheet header row" : null
            );
        }
        return null;
    }

    // ─── Column / header helpers ──────────────────────────────────────────────

    private static string? GetHeaderInRow1(WorksheetPart wsPart, string colLetter, List<string> ss)
    {
        string target = colLetter.ToUpperInvariant() + "1";
        var cell = wsPart.Worksheet.Descendants<Cell>()
            .FirstOrDefault(c => string.Equals(c.CellReference?.Value, target, StringComparison.OrdinalIgnoreCase));
        return cell != null ? ResolveCellValue(cell, ss) : null;
    }

    private static int ColLetterToIndex(string col)
    {
        int idx = 0;
        foreach (char c in col.ToUpperInvariant())
            idx = idx * 26 + (c - 'A' + 1);
        return idx - 1; // 0-based
    }

    private static string ColIndexToLetter(int idx)
    {
        string result = string.Empty;
        idx++; // 1-based
        while (idx > 0)
        {
            idx--;
            result = (char)('A' + idx % 26) + result;
            idx /= 26;
        }
        return result;
    }

    // ─── Cell Values ──────────────────────────────────────────────────────────

    private static DiffResult? DetectCellValue(SpreadsheetDocument orig, SpreadsheetDocument ans)
    {
        var origSS = GetSharedStrings(orig);
        var ansSS  = GetSharedStrings(ans);

        var sheets = ans.WorkbookPart?.Workbook.Sheets?.Elements<Sheet>().ToList() ?? [];

        foreach (var sheet in sheets)
        {
            string? id = sheet.Id?.Value;
            if (id == null) continue;
            string sheetName = sheet.Name?.Value ?? string.Empty;

            var ansPart = ans.WorkbookPart?.GetPartById(id) as WorksheetPart;
            if (ansPart == null) continue;

            var origSheet = orig.WorkbookPart?.Workbook.Sheets?.Elements<Sheet>()
                .FirstOrDefault(s => string.Equals(s.Name?.Value, sheetName, StringComparison.OrdinalIgnoreCase));
            var origPart = origSheet?.Id?.Value is string origId
                ? orig.WorkbookPart?.GetPartById(origId) as WorksheetPart
                : null;

            var origCells = origPart != null ? GetCellValues(origPart, origSS) : new();
            var ansCells  = GetCellValues(ansPart, ansSS);

            foreach (var kvp in ansCells)
            {
                if (!origCells.TryGetValue(kvp.Key, out string? origVal) || origVal != kvp.Value)
                {
                    return new DiffResult(
                        "excel_cell_value",
                        new() { ["sheet"] = sheetName, ["cell"] = kvp.Key, ["value"] = kvp.Value },
                        Confidence: 0.9,
                        ManualReviewHint: "If multiple cells changed, only the first is reported"
                    );
                }
            }
        }
        return null;
    }

    private static Dictionary<string, string> GetCellValues(WorksheetPart wsPart, List<string> sharedStrings)
    {
        var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var cell in wsPart.Worksheet.Descendants<Cell>())
        {
            string? addr = cell.CellReference?.Value;
            if (addr == null) continue;
            string val = ResolveCellValue(cell, sharedStrings);
            if (!string.IsNullOrEmpty(val))
                result[addr] = val;
        }
        return result;
    }

    private static string ResolveCellValue(Cell cell, List<string> sharedStrings)
    {
        string? raw = cell.CellValue?.Text;
        if (raw == null) return string.Empty;
        if (cell.DataType?.Value == CellValues.SharedString &&
            int.TryParse(raw, out int idx) && idx < sharedStrings.Count)
            return sharedStrings[idx];
        return raw;
    }

    private static List<string> GetSharedStrings(SpreadsheetDocument doc)
    {
        var table = doc.WorkbookPart?.SharedStringTablePart?.SharedStringTable;
        if (table == null) return [];
        return table.Elements<SharedStringItem>().Select(si => si.InnerText).ToList();
    }

    // ─── Tables (ListObjects) ─────────────────────────────────────────────────

    private static DiffResult? DetectTable(SpreadsheetDocument orig, SpreadsheetDocument ans)
    {
        var origTables = GetTableNames(orig);
        var ansTables  = GetTableNames(ans);
        var added = ansTables.Where(t => !origTables.ContainsKey(t.Key)).ToList();
        if (added.Count == 0) return null;

        var first = added[0];
        return new DiffResult(
            "excel_table",
            new() { ["sheet"] = first.Value.Sheet, ["table_name"] = first.Key },
            Confidence: 0.9
        );
    }

    private static Dictionary<string, (string Sheet, string Ref)> GetTableNames(SpreadsheetDocument doc)
    {
        var result = new Dictionary<string, (string, string)>(StringComparer.OrdinalIgnoreCase);
        var sheets = doc.WorkbookPart?.Workbook.Sheets?.Elements<Sheet>().ToList() ?? [];

        foreach (var sheet in sheets)
        {
            string? id = sheet.Id?.Value;
            if (id == null) continue;
            string sheetName = sheet.Name?.Value ?? string.Empty;
            var wsPart = doc.WorkbookPart?.GetPartById(id) as WorksheetPart;
            if (wsPart == null) continue;

            foreach (var tblPart in wsPart.TableDefinitionParts)
            {
                string tblName = tblPart.Table.Name?.Value ?? string.Empty;
                string tblRef  = tblPart.Table.Reference?.Value ?? string.Empty;
                if (!string.IsNullOrEmpty(tblName))
                    result[tblName] = (sheetName, tblRef);
            }
        }
        return result;
    }

    // ─── Cell Format (excel_range_format) ─────────────────────────────────────

    private static DiffResult? DetectCellFormat(SpreadsheetDocument orig, SpreadsheetDocument ans)
    {
        var ansStylesheet  = ans.WorkbookPart?.WorkbookStylesPart?.Stylesheet;
        var origStylesheet = orig.WorkbookPart?.WorkbookStylesPart?.Stylesheet;
        if (ansStylesheet == null) return null;

        var ansFmts  = ansStylesheet.CellFormats?.Elements<CellFormat>().ToList()  ?? [];
        var ansFonts = ansStylesheet.Fonts?.Elements<Font>().ToList()               ?? [];
        var ansFills = ansStylesheet.Fills?.Elements<Fill>().ToList()               ?? [];

        var origFmts  = origStylesheet?.CellFormats?.Elements<CellFormat>().ToList() ?? [];
        var origFonts = origStylesheet?.Fonts?.Elements<Font>().ToList()              ?? [];
        var origFills = origStylesheet?.Fills?.Elements<Fill>().ToList()              ?? [];

        var sheets = ans.WorkbookPart?.Workbook.Sheets?.Elements<Sheet>().ToList() ?? [];

        foreach (var sheet in sheets)
        {
            string? id = sheet.Id?.Value;
            if (id == null) continue;
            string sheetName = sheet.Name?.Value ?? string.Empty;

            var ansPart = ans.WorkbookPart?.GetPartById(id) as WorksheetPart;
            if (ansPart == null) continue;

            var origSheet = orig.WorkbookPart?.Workbook.Sheets?.Elements<Sheet>()
                .FirstOrDefault(s => string.Equals(s.Name?.Value, sheetName, StringComparison.OrdinalIgnoreCase));
            var origPart = origSheet?.Id?.Value is string origId
                ? orig.WorkbookPart?.GetPartById(origId) as WorksheetPart
                : null;

            // Cache orig cell style indices for fast lookup
            var origStyles = new Dictionary<string, uint>(StringComparer.OrdinalIgnoreCase);
            if (origPart != null)
            {
                foreach (var c in origPart.Worksheet.Descendants<Cell>())
                {
                    if (c.CellReference?.Value != null)
                        origStyles[c.CellReference.Value] = c.StyleIndex?.Value ?? 0;
                }
            }

            int cellsChecked = 0;
            foreach (var ansCell in ansPart.Worksheet.Descendants<Cell>())
            {
                if (++cellsChecked > 2000) break; // avoid O(n) on huge sheets
                string? cellRef = ansCell.CellReference?.Value;
                if (cellRef == null) continue;

                uint ansStyleIdx  = ansCell.StyleIndex?.Value ?? 0;
                uint origStyleIdx = origStyles.TryGetValue(cellRef, out uint sv) ? sv : 0u;

                if (ansStyleIdx == origStyleIdx) continue;

                var origProps = GetCellFormatProps(origStyleIdx, origFmts, origFonts, origFills);
                var ansProps  = GetCellFormatProps(ansStyleIdx,  ansFmts,  ansFonts,  ansFills);

                var expected  = DiffFormatProps(origProps, ansProps);
                if (expected.Count == 0) continue;

                return new DiffResult(
                    "excel_range_format",
                    new() { ["sheet"] = sheetName, ["cell"] = cellRef, ["expected"] = expected },
                    Confidence: 0.85,
                    ManualReviewHint: "Only differing properties are emitted; add others if the checker must verify unchanged values too"
                );
            }
        }
        return null;
    }

    private record CellFormatProps(bool Bold, bool Italic, bool Underline, double? Size, string? FontName, string? FontColor, string? BgColor, string? HAlign, bool WrapText);

    private static CellFormatProps GetCellFormatProps(uint styleIdx, List<CellFormat> fmts, List<Font> fonts, List<Fill> fills)
    {
        if ((int)styleIdx >= fmts.Count || fmts.Count == 0)
            return new(false, false, false, null, null, null, null, null, false);

        var fmt = fmts[(int)styleIdx];

        bool bold = false, italic = false, underline = false;
        double? size = null;
        string? fontName = null, fontColor = null;

        uint fontId = fmt.FontId?.Value ?? 0;
        if ((int)fontId < fonts.Count)
        {
            var font = fonts[(int)fontId];
            bold      = font.Bold      != null;
            italic    = font.Italic    != null;
            underline = font.Underline != null;
            size      = font.FontSize?.Val?.Value;
            fontName  = font.FontName?.Val?.Value;
            string? rgb = font.Color?.Rgb?.Value;
            if (!string.IsNullOrEmpty(rgb) && rgb.Length >= 6)
                fontColor = "#" + (rgb.Length == 8 ? rgb[2..] : rgb);
        }

        string? bgColor = null;
        uint fillId = fmt.FillId?.Value ?? 0;
        if ((int)fillId < fills.Count)
        {
            var fill   = fills[(int)fillId];
            string? fg = fill.PatternFill?.ForegroundColor?.Rgb?.Value;
            if (!string.IsNullOrEmpty(fg) && fg.Length >= 6
                && fg != "00000000" && fg != "FF000000")
                bgColor = "#" + (fg.Length == 8 ? fg[2..] : fg);
        }

        string? hAlign  = null;
        bool    wrapText = false;
        var alignment = fmt.Alignment;
        if (alignment != null)
        {
            // Use raw XML attribute string — avoids CS9135 enum constant switch issue
            string? hAttr = alignment.GetAttribute("horizontal", string.Empty).Value;
            hAlign = hAttr switch
            {
                "center"  => "center",
                "left"    => "left",
                "right"   => "right",
                "justify" => "justify",
                _         => null,
            };
            wrapText = alignment.WrapText?.Value ?? false;
        }

        return new(bold, italic, underline, size, fontName, fontColor, bgColor, hAlign, wrapText);
    }

    private static Dictionary<string, object?> DiffFormatProps(CellFormatProps orig, CellFormatProps ans)
    {
        var expected = new Dictionary<string, object?>();
        if (orig.Bold      != ans.Bold)      expected["bold"]      = (object)ans.Bold;
        if (orig.Italic    != ans.Italic)    expected["italic"]    = (object)ans.Italic;
        if (orig.Underline != ans.Underline) expected["underline"] = (object)ans.Underline;
        if (orig.Size != ans.Size && ans.Size.HasValue)
            expected["size"] = (object)ans.Size.Value;
        if (orig.FontName != ans.FontName && ans.FontName != null)
            expected["font_name"] = ans.FontName;
        if (orig.FontColor != ans.FontColor && ans.FontColor != null)
            expected["font_color"] = ans.FontColor;
        if (orig.BgColor != ans.BgColor && ans.BgColor != null)
            expected["bg_color"] = ans.BgColor;
        if (orig.HAlign != ans.HAlign && ans.HAlign != null)
            expected["h_align"] = ans.HAlign;
        if (orig.WrapText != ans.WrapText)
            expected["wrap_text"] = (object)ans.WrapText;
        return expected;
    }

    // ─── Conditional Formatting ───────────────────────────────────────────────

    private static DiffResult? DetectConditionalFmt(SpreadsheetDocument orig, SpreadsheetDocument ans)
    {
        var sheets = ans.WorkbookPart?.Workbook.Sheets?.Elements<Sheet>().ToList() ?? [];

        foreach (var sheet in sheets)
        {
            string? id = sheet.Id?.Value;
            if (id == null) continue;
            string sheetName = sheet.Name?.Value ?? string.Empty;

            var ansPart = ans.WorkbookPart?.GetPartById(id) as WorksheetPart;
            if (ansPart == null) continue;

            var origSheet = orig.WorkbookPart?.Workbook.Sheets?.Elements<Sheet>()
                .FirstOrDefault(s => string.Equals(s.Name?.Value, sheetName, StringComparison.OrdinalIgnoreCase));
            var origPart = origSheet?.Id?.Value is string origId
                ? orig.WorkbookPart?.GetPartById(origId) as WorksheetPart
                : null;

            var origCfs = origPart?.Worksheet.Elements<ConditionalFormatting>().ToList() ?? [];
            var ansCfs  = ansPart.Worksheet.Elements<ConditionalFormatting>().ToList();

            if (ansCfs.Count <= origCfs.Count) continue;

            // Find a CF block in answer that doesn't exist in original
            var newCf = ansCfs.FirstOrDefault(cf =>
            {
                string cfRef = cf.GetAttribute("sqref", string.Empty).Value;
                return !origCfs.Any(o => o.GetAttribute("sqref", string.Empty).Value == cfRef);
            });

            if (newCf == null) continue;

            string range = newCf.GetAttribute("sqref", string.Empty).Value;
            var rules = newCf.Elements<ConditionalFormattingRule>()
                .Select(BuildRuleDict)
                .ToList();

            var cp = new Dictionary<string, object?>
            {
                ["sheet"]     = sheetName,
                ["range"]     = range,
                ["min_rules"] = (object)Math.Max(1, rules.Count),
            };
            if (rules.Count > 0) cp["rules"] = rules;

            return new DiffResult(
                "excel_conditional_fmt", cp, Confidence: 0.8,
                ManualReviewHint: "Verify rule type, operator, formula, and color values against the exam spec"
            );
        }
        return null;
    }

    private static Dictionary<string, object?> BuildRuleDict(ConditionalFormattingRule rule)
    {
        var dict = new Dictionary<string, object?>();

        string? type = rule.Type?.ToString(); // EnumValue.ToString() returns XML string e.g. "cellIs"
        if (type != null) dict["type"] = KebabCase(type);

        string? op = rule.Operator?.ToString(); // e.g. "greaterThan"
        if (op != null) dict["operator"] = KebabCase(op);

        var formulas = rule.Elements<Formula>().ToList();
        if (formulas.Count > 0) dict["formula1"] = formulas[0].Text;
        if (formulas.Count > 1) dict["formula2"] = formulas[1].Text;

        var iconSet = rule.GetFirstChild<IconSet>();
        if (iconSet?.IconSetValue?.Value != null)
            dict["icon_set"] = iconSet.IconSetValue.Value.ToString();

        return dict;
    }

    // "greaterThan" → "greater_than"
    private static string KebabCase(string s)
    {
        if (string.IsNullOrEmpty(s)) return s;
        var sb = new System.Text.StringBuilder();
        for (int i = 0; i < s.Length; i++)
        {
            char c = s[i];
            if (i > 0 && char.IsUpper(c)
                && (char.IsLower(s[i - 1]) || (i + 1 < s.Length && char.IsLower(s[i + 1]))))
                sb.Append('_');
            sb.Append(char.ToLower(c));
        }
        return sb.ToString();
    }

    // ─── Charts ───────────────────────────────────────────────────────────────

    private static DiffResult? DetectChart(SpreadsheetDocument orig, SpreadsheetDocument ans)
    {
        var origCounts = GetChartCounts(orig);
        var ansCounts  = GetChartCounts(ans);

        foreach (var kvp in ansCounts)
        {
            string sheetName = kvp.Key;
            int ansCount     = kvp.Value;
            int origCount    = origCounts.GetValueOrDefault(sheetName, 0);
            if (ansCount <= origCount) continue;

            return new DiffResult(
                "excel_chart",
                new() { ["sheet"] = sheetName, ["chart_name"] = $"Chart {ansCount}" },
                Confidence: 0.7,
                ManualReviewHint: "Populate 'checks' dict: chart_type, has_title, title, legend_visible, etc."
            );
        }
        return null;
    }

    private static Dictionary<string, int> GetChartCounts(SpreadsheetDocument doc)
    {
        var result = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var sheets = doc.WorkbookPart?.Workbook.Sheets?.Elements<Sheet>().ToList() ?? [];

        foreach (var sheet in sheets)
        {
            string? id = sheet.Id?.Value;
            if (id == null) continue;
            string sheetName = sheet.Name?.Value ?? string.Empty;

            var wsPart = doc.WorkbookPart?.GetPartById(id) as WorksheetPart;
            if (wsPart == null) continue;

            int count = wsPart.DrawingsPart?.ChartParts.Count() ?? 0;
            if (count > 0) result[sheetName] = count;
        }
        return result;
    }

    // ─── Sparklines ───────────────────────────────────────────────────────────

    private static DiffResult? DetectSparkline(SpreadsheetDocument orig, SpreadsheetDocument ans)
    {
        var origMap = GetSparklineGroups(orig);
        var ansMap  = GetSparklineGroups(ans);

        foreach (var kvp in ansMap)
        {
            string sheetName  = kvp.Key;
            var    ansGroups  = kvp.Value;
            var    origGroups = origMap.GetValueOrDefault(sheetName, []);

            if (ansGroups.Count <= origGroups.Count) continue;

            var first = ansGroups.First();
            return new DiffResult(
                "excel_sparkline",
                new() { ["sheet"] = sheetName, ["location"] = first.Location, ["type"] = first.SparkType },
                Confidence: 0.85
            );
        }
        return null;
    }

    private record SparklineGroupInfo(string Location, string SparkType);

    private static Dictionary<string, List<SparklineGroupInfo>> GetSparklineGroups(SpreadsheetDocument doc)
    {
        var result = new Dictionary<string, List<SparklineGroupInfo>>(StringComparer.OrdinalIgnoreCase);
        var sheets = doc.WorkbookPart?.Workbook.Sheets?.Elements<Sheet>().ToList() ?? [];

        foreach (var sheet in sheets)
        {
            string? id = sheet.Id?.Value;
            if (id == null) continue;
            string sheetName = sheet.Name?.Value ?? string.Empty;

            var wsPart = doc.WorkbookPart?.GetPartById(id) as WorksheetPart;
            if (wsPart == null) continue;

            // Sparklines live in the worksheet extension list
            var extLst = wsPart.Worksheet.ChildElements
                .FirstOrDefault(e => e.LocalName == "extLst");
            if (extLst == null) continue;

            var sparkGroups = extLst.Descendants()
                .Where(e => e.LocalName == "sparklineGroup")
                .ToList();
            if (sparkGroups.Count == 0) continue;

            var groups = new List<SparklineGroupInfo>();
            foreach (var grp in sparkGroups)
            {
                string sparkType = grp.GetAttribute("type", string.Empty).Value;
                if (string.IsNullOrEmpty(sparkType)) sparkType = "line";

                // sqref children = the cells where sparklines are placed
                var sqrefs = grp.Descendants()
                    .Where(e => e.LocalName == "sqref")
                    .Select(e => e.InnerText.Trim())
                    .Where(s => !string.IsNullOrEmpty(s))
                    .ToList();

                string location = sqrefs.Count switch
                {
                    0 => string.Empty,
                    1 => sqrefs[0],
                    _ => $"{sqrefs[0]}:{sqrefs[^1]}",
                };

                if (!string.IsNullOrEmpty(location))
                    groups.Add(new SparklineGroupInfo(location, sparkType));
            }

            if (groups.Count > 0) result[sheetName] = groups;
        }
        return result;
    }

    // ─── File Properties ─────────────────────────────────────────────────────

    private static DiffResult? DetectFileProperty(SpreadsheetDocument orig, SpreadsheetDocument ans)
    {
        foreach (var prop in new[] { "category", "title", "subject", "keywords", "description" })
        {
            string? o = GetCoreProp(orig, prop);
            string? a = GetCoreProp(ans,  prop);
            if (!string.IsNullOrEmpty(a) && !string.Equals(o?.Trim(), a.Trim(), StringComparison.OrdinalIgnoreCase))
                return new DiffResult("excel_file_property", new() { ["property"] = prop, ["expected"] = a });
        }
        return null;
    }

    private static string? GetCoreProp(SpreadsheetDocument doc, string prop) => prop switch
    {
        "category"    => doc.PackageProperties.Category,
        "title"       => doc.PackageProperties.Title,
        "subject"     => doc.PackageProperties.Subject,
        "keywords"    => doc.PackageProperties.Keywords,
        "description" => doc.PackageProperties.Description,
        _             => null,
    };
}
