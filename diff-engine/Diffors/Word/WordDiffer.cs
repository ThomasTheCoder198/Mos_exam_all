using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DiffEngine.Models;
using A = DocumentFormat.OpenXml.Drawing;

namespace DiffEngine.Diffors.Word;

/// <summary>
/// Diffs two .docx files using the Open XML SDK. No COM; no Office required.
/// </summary>
public sealed class WordDiffer : DocDifferBase<WordprocessingDocument>
{
    protected override WordprocessingDocument OpenDoc(string path)
        => WordprocessingDocument.Open(path, false);

    protected override IEnumerable<DiffResult?> RunDetectors(WordprocessingDocument orig, WordprocessingDocument ans)
    {
        var results = new List<DiffResult?>();
        results.Add(DetectHyperlink(orig, ans));
        results.Add(DiffUtils.DetectFileProperty(orig, ans, "word_file_property"));
        results.Add(DetectPageLayout(orig, ans));
        results.Add(DetectSectionBreak(orig, ans));
        results.Add(DetectBookmark(orig, ans));
        results.Add(DetectFootnote(orig, ans));
        results.Add(DetectEndnote(orig, ans));
        results.Add(DetectToc(orig, ans));
        results.Add(DetectHeaderFooter(orig, ans));
        results.Add(DetectComment(orig, ans));
        results.Add(DetectTrackChanges(orig, ans));
        results.Add(DetectParagraphStyle(orig, ans));
        results.Add(DetectImage(orig, ans));
        results.Add(DetectSmartArt(orig, ans));
        results.Add(DetectTable(orig, ans));
        results.Add(DetectList(orig, ans));
        results.Add(DetectRangeFormat(orig, ans));
        results.Add(DetectFindText(orig, ans));
        results.Add(DetectMailMerge(orig, ans));
        results.Add(DetectDocumentProtection(orig, ans));
        return results;
    }

    // ─── Hyperlink ────────────────────────────────────────────────────────────

    private static DiffResult? DetectHyperlink(WordprocessingDocument orig, WordprocessingDocument ans)
    {
        var origLinks = GetHyperlinks(orig);
        var ansLinks  = GetHyperlinks(ans);

        var added = ansLinks
            .Where(a => !origLinks.Any(o => string.Equals(o.Url, a.Url, StringComparison.OrdinalIgnoreCase)))
            .ToList();

        if (added.Count == 0) return null;

        var link = added[0];
        var cp = new Dictionary<string, object?> { ["find_text"] = link.Text, ["expected_url"] = link.Url };

        int occurrence = GetTextOccurrenceIndex(ans, link.Text, link.Url);
        if (occurrence > 1) cp["occurrence"] = (object)occurrence;

        return new DiffResult(
            "word_hyperlink", cp,
            Confidence: added.Count == 1 ? 1.0 : 0.8,
            ManualReviewHint: added.Count > 1 ? $"{added.Count} new hyperlinks; verify which is the target" : null
        );
    }

    private static int GetTextOccurrenceIndex(WordprocessingDocument doc, string hyperlinkText, string url)
    {
        var body = doc.MainDocumentPart?.Document.Body;
        if (body == null) return 1;
        int matchIndex = 0;
        foreach (var hl in body.Descendants<Hyperlink>())
        {
            string text = string.Concat(hl.Descendants<DocumentFormat.OpenXml.Wordprocessing.Text>().Select(t => t.Text)).Trim();
            if (!string.Equals(text, hyperlinkText, StringComparison.OrdinalIgnoreCase)) continue;
            matchIndex++;
            string? hlUrl = null;
            if (hl.Id?.Value != null)
            {
                var rel = doc.MainDocumentPart?.HyperlinkRelationships.FirstOrDefault(r => r.Id == hl.Id.Value);
                hlUrl = rel?.Uri?.ToString();
            }
            if (string.Equals(hlUrl, url, StringComparison.OrdinalIgnoreCase)) return matchIndex;
        }
        return 1;
    }

    private static List<(string Text, string Url)> GetHyperlinks(WordprocessingDocument doc)
    {
        var result = new List<(string Text, string Url)>();
        var body   = doc.MainDocumentPart?.Document.Body;
        if (body == null) return result;
        foreach (var hl in body.Descendants<Hyperlink>())
        {
            string text = string.Concat(hl.Descendants<DocumentFormat.OpenXml.Wordprocessing.Text>().Select(t => t.Text));
            string url  = string.Empty;
            if (hl.Id?.Value != null)
            {
                var rel = doc.MainDocumentPart?.HyperlinkRelationships.FirstOrDefault(r => r.Id == hl.Id.Value);
                url = rel?.Uri?.ToString() ?? string.Empty;
            }
            if (!string.IsNullOrEmpty(url)) result.Add((text.Trim(), url));
        }
        return result;
    }

    // ─── SmartArt ─────────────────────────────────────────────────────────────

    private static DiffResult? DetectSmartArt(WordprocessingDocument orig, WordprocessingDocument ans)
    {
        var origTexts = GetSmartArtTexts(orig);
        var ansTexts  = GetSmartArtTexts(ans);

        bool changed = ansTexts.Count != origTexts.Count
            || ansTexts.Except(origTexts, StringComparer.OrdinalIgnoreCase).Any();
        if (!changed) return null;

        if (ansTexts.Count == 0) return null; // SmartArt removed — unusual question type

        return new DiffResult(
            "word_smartart",
            new() { ["expected_texts"] = ansTexts },
            Confidence: 0.95
        );
    }

    private static List<string> GetSmartArtTexts(WordprocessingDocument doc)
    {
        return doc.MainDocumentPart?.DiagramDataParts
            .SelectMany(dp => dp.DataModelRoot?.Descendants<A.Text>() ?? Enumerable.Empty<A.Text>())
            .Select(t => t.Text?.Trim() ?? "")
            .Where(t => !string.IsNullOrEmpty(t))
            .ToList() ?? [];
    }

    // ─── Table ────────────────────────────────────────────────────────────────

    private static DiffResult? DetectTable(WordprocessingDocument orig, WordprocessingDocument ans)
    {
        var origTables = GetTables(orig);
        var ansTables  = GetTables(ans);

        // New table added
        if (ansTables.Count > origTables.Count)
        {
            var t = ansTables.Last();
            var cp = new Dictionary<string, object?> { ["table_index"] = (object)ansTables.Count };
            if (t.Rows > 0) cp["rows"]    = (object)t.Rows;
            if (t.Cols > 0) cp["columns"] = (object)t.Cols;
            if (t.Style != null) cp["style"] = t.Style;
            return new DiffResult("word_table", cp, Confidence: 0.9);
        }

        // Existing table structure changed
        for (int i = 0; i < Math.Min(origTables.Count, ansTables.Count); i++)
        {
            var o = origTables[i];
            var a = ansTables[i];

            if (o.Rows != a.Rows || o.Cols != a.Cols)
            {
                return new DiffResult(
                    "word_table",
                    new() { ["table_index"] = (object)(i + 1), ["rows"] = (object)a.Rows, ["columns"] = (object)a.Cols },
                    Confidence: 0.85
                );
            }

            if (o.HasMergedCells != a.HasMergedCells && a.HasMergedCells)
            {
                return new DiffResult(
                    "word_table",
                    new() { ["table_index"] = (object)(i + 1), ["has_merged_cells"] = (object)true },
                    Confidence: 0.85
                );
            }

            if (o.Style != a.Style && a.Style != null)
            {
                return new DiffResult(
                    "word_table",
                    new() { ["table_index"] = (object)(i + 1), ["style"] = a.Style },
                    Confidence: 0.9
                );
            }

            if (o.RepeatHeader != a.RepeatHeader)
            {
                return new DiffResult(
                    "word_table",
                    new() { ["table_index"] = (object)(i + 1), ["repeat_header"] = (object)a.RepeatHeader },
                    Confidence: 0.9
                );
            }
        }

        return null;
    }

    private record TableInfo(int Rows, int Cols, string? Style, bool HasMergedCells, bool RepeatHeader);

    private static List<TableInfo> GetTables(WordprocessingDocument doc)
    {
        var body = doc.MainDocumentPart?.Document.Body;
        if (body == null) return [];

        return body.Elements<Table>().Select(tbl =>
        {
            var rows     = tbl.Elements<TableRow>().ToList();
            int rowCount = rows.Count;
            int colCount = rows.FirstOrDefault()?.Elements<TableCell>().Count() ?? 0;
            string? style    = tbl.GetFirstChild<TableProperties>()?.GetFirstChild<TableStyle>()?.Val?.Value;
            bool hasMerge = rows.Any(r => r.Elements<TableCell>()
                .Any(tc => tc.TableCellProperties?.HorizontalMerge != null
                        || tc.TableCellProperties?.VerticalMerge != null));
            bool repeatHeader = rows.FirstOrDefault()?.TableRowProperties
                ?.GetFirstChild<TableHeader>() != null;

            return new TableInfo(rowCount, colCount, style, hasMerge, repeatHeader);
        }).ToList();
    }

    // ─── List ─────────────────────────────────────────────────────────────────

    private static DiffResult? DetectList(WordprocessingDocument orig, WordprocessingDocument ans)
    {
        var origBody = orig.MainDocumentPart?.Document.Body;
        var ansBody  = ans.MainDocumentPart?.Document.Body;
        if (origBody == null || ansBody == null) return null;

        foreach (var ansPara in ansBody.Elements<Paragraph>())
        {
            string text     = GetParaText(ansPara);
            if (string.IsNullOrWhiteSpace(text)) continue;

            var ansNumPr    = ansPara.ParagraphProperties?.NumberingProperties;
            var origPara    = FindParaByText(origBody, text);
            var origNumPr   = origPara?.ParagraphProperties?.NumberingProperties;

            // Paragraph became a list item
            if (ansNumPr != null && origNumPr == null)
            {
                int level    = (int)(ansNumPr.NumberingLevelReference?.Val?.Value ?? 0) + 1;
                string lType = GetListType(ans, ansNumPr);
                return new DiffResult(
                    "word_list",
                    new() { ["find_text"] = DiffUtils.Truncate(text, 100), ["list_type"] = lType, ["level"] = (object)level },
                    Confidence: 0.9
                );
            }

            // Level changed
            if (ansNumPr != null && origNumPr != null)
            {
                int origLevel = (int)(origNumPr.NumberingLevelReference?.Val?.Value ?? 0) + 1;
                int ansLevel  = (int)(ansNumPr.NumberingLevelReference?.Val?.Value ?? 0) + 1;
                if (origLevel != ansLevel)
                {
                    return new DiffResult(
                        "word_list",
                        new() { ["find_text"] = DiffUtils.Truncate(text, 100), ["level"] = (object)ansLevel },
                        Confidence: 0.9
                    );
                }
            }
        }
        return null;
    }

    private static string GetListType(WordprocessingDocument doc, NumberingProperties numPr)
    {
        var numId  = numPr.NumberingId?.Val?.Value;
        if (numId == null) return "bullet";
        var numPart = doc.MainDocumentPart?.NumberingDefinitionsPart;
        if (numPart == null) return "bullet";

        var num = numPart.Numbering.Elements<NumberingInstance>()
            .FirstOrDefault(n => n.NumberID?.Value == numId.Value);
        var absNumId = num?.AbstractNumId?.Val?.Value;
        if (absNumId == null) return "bullet";

        var absNum = numPart.Numbering.Elements<AbstractNum>()
            .FirstOrDefault(a => a.AbstractNumberId?.Value == absNumId.Value);
        int levelIdx = (int)(numPr.NumberingLevelReference?.Val?.Value ?? 0);
        var level    = absNum?.Elements<Level>().FirstOrDefault(l => l.LevelIndex?.Value == levelIdx);
        string? fmt  = level?.NumberingFormat?.Val?.ToString(); // EnumValue.ToString() returns XML string e.g. "bullet"

        return fmt == "bullet" ? "bullet" : "numbered";
    }

    // ─── Character Format (word_range_format) ─────────────────────────────────

    private static DiffResult? DetectRangeFormat(WordprocessingDocument orig, WordprocessingDocument ans)
    {
        var origBody = orig.MainDocumentPart?.Document.Body;
        var ansBody  = ans.MainDocumentPart?.Document.Body;
        if (origBody == null || ansBody == null) return null;

        foreach (var ansPara in ansBody.Elements<Paragraph>())
        {
            string text = GetParaText(ansPara);
            if (text.Length < 3) continue;

            var origPara = FindParaByText(origBody, text);
            if (origPara == null) continue;

            // Skip paragraphs where the answer added a hyperlink — inserting a hyperlink
            // restructures runs and produces apparent formatting changes that are artifacts.
            int origLinks = origPara.Descendants<Hyperlink>().Count();
            int ansLinks  = ansPara.Descendants<Hyperlink>().Count();
            if (ansLinks > origLinks) continue;

            var origRpr = GetFirstRpr(origPara);
            var ansRpr  = GetFirstRpr(ansPara);

            var expected = new Dictionary<string, object?>();
            DiffRpr(origRpr, ansRpr, expected);

            // Detect paragraph alignment change (checker supports "alignment" in expected)
            string? origAlign = GetParaAlignment(origPara);
            string? ansAlign  = GetParaAlignment(ansPara);
            if (!string.Equals(origAlign, ansAlign, StringComparison.OrdinalIgnoreCase) && ansAlign != null)
                expected["alignment"] = ansAlign;

            if (expected.Count > 0)
            {
                return new DiffResult(
                    "word_range_format",
                    new() { ["find_text"] = DiffUtils.Truncate(text, 100), ["expected"] = expected },
                    Confidence: 0.85,
                    ManualReviewHint: text.Length > 80
                        ? "find_text was truncated; narrow it to a unique substring"
                        : null
                );
            }
        }
        return null;
    }

    private static RunProperties? GetFirstRpr(Paragraph para)
        => para.Elements<Run>().FirstOrDefault()?.RunProperties;

    private static string? GetParaAlignment(Paragraph para)
    {
        // Use raw XML attribute — avoids CS9135 enum constant switch issue
        string? attr = para.ParagraphProperties?.Justification
            ?.GetAttribute("val", "http://schemas.openxmlformats.org/wordprocessingml/2006/main").Value;
        return attr switch
        {
            "center" => "center",
            "right"  => "right",
            "both"   => "justify",
            "left"   => "left",
            _        => null,
        };
    }

    private static void DiffRpr(RunProperties? orig, RunProperties? ans, Dictionary<string, object?> expected)
    {
        bool origBold = orig?.Bold != null;
        bool ansBold  = ans?.Bold  != null;
        if (origBold != ansBold) expected["bold"] = (object)ansBold;

        bool origItalic = orig?.Italic != null;
        bool ansItalic  = ans?.Italic  != null;
        if (origItalic != ansItalic) expected["italic"] = (object)ansItalic;

        bool origUnder = orig?.Underline != null && orig.Underline.Val?.Value != UnderlineValues.None;
        bool ansUnder  = ans?.Underline  != null && ans.Underline.Val?.Value  != UnderlineValues.None;
        if (origUnder != ansUnder) expected["underline"] = (object)ansUnder;

        // FontSize is in half-points ("28" = 14pt)
        double? origSize = ParseHalfPts(orig?.FontSize?.Val?.Value);
        double? ansSize  = ParseHalfPts(ans?.FontSize?.Val?.Value);
        if (origSize != ansSize && ansSize.HasValue) expected["size"] = (object)ansSize.Value;

        string? origFont = orig?.RunFonts?.Ascii?.Value;
        string? ansFont  = ans?.RunFonts?.Ascii?.Value;
        if (!string.Equals(origFont, ansFont, StringComparison.OrdinalIgnoreCase) && ansFont != null)
            expected["name"] = ansFont;

        string? origColor = orig?.Color?.Val?.Value;
        string? ansColor  = ans?.Color?.Val?.Value;
        if (!string.Equals(origColor, ansColor) && ansColor != null && ansColor != "auto")
            expected["color"] = "#" + ansColor.TrimStart('#');
    }

    private static double? ParseHalfPts(string? val)
        => val != null && double.TryParse(val, out double hp) ? hp / 2.0 : null;

    // ─── Page Layout ─────────────────────────────────────────────────────────

    private static DiffResult? DetectPageLayout(WordprocessingDocument orig, WordprocessingDocument ans)
    {
        var origSect = GetFinalSectPr(orig);
        var ansSect  = GetFinalSectPr(ans);
        if (origSect == null || ansSect == null) return null;

        var cp = new Dictionary<string, object?>();

        var origPgSz = origSect.GetFirstChild<PageSize>();
        var ansPgSz  = ansSect.GetFirstChild<PageSize>();
        if (ansPgSz != null)
        {
            string origOrient = origPgSz?.Orient?.Value == PageOrientationValues.Landscape ? "landscape" : "portrait";
            string ansOrient  = ansPgSz.Orient?.Value   == PageOrientationValues.Landscape ? "landscape" : "portrait";
            if (origOrient != ansOrient) cp["orientation"] = ansOrient;
        }

        const double TwipsPerCm = 566.929;
        var origMar = origSect.GetFirstChild<PageMargin>();
        var ansMar  = ansSect.GetFirstChild<PageMargin>();
        if (ansMar != null && origMar != null)
        {
            DiffMargin(origMar.Top?.Value    ?? 0, ansMar.Top?.Value    ?? 0, "margin_top",    TwipsPerCm, cp);
            DiffMargin(origMar.Bottom?.Value ?? 0, ansMar.Bottom?.Value ?? 0, "margin_bottom", TwipsPerCm, cp);
            DiffMargin((int)(origMar.Left?.Value ?? 0),  (int)(ansMar.Left?.Value ?? 0),  "margin_left",  TwipsPerCm, cp);
            DiffMargin((int)(origMar.Right?.Value ?? 0), (int)(ansMar.Right?.Value ?? 0), "margin_right", TwipsPerCm, cp);
        }

        var origCols = origSect.GetFirstChild<Columns>();
        var ansCols  = ansSect.GetFirstChild<Columns>();
        int origColNum = (int?)origCols?.ColumnCount?.Value ?? 1;
        int ansColNum  = (int?)ansCols?.ColumnCount?.Value  ?? 1;
        if (origColNum != ansColNum) cp["columns"] = (object)ansColNum;

        if (cp.Count == 0) return null;
        return new DiffResult("word_page_layout", cp, Confidence: 0.95);
    }

    private static void DiffMargin(int origTwips, int ansTwips, string key, double twipsPerCm, Dictionary<string, object?> cp)
    {
        if (Math.Abs(ansTwips - origTwips) > 5)
            cp[key] = Math.Round(ansTwips / twipsPerCm, 2);
    }

    private static SectionProperties? GetFinalSectPr(WordprocessingDocument doc)
        => doc.MainDocumentPart?.Document.Body?.GetFirstChild<SectionProperties>()
        ?? doc.MainDocumentPart?.Document.Body?.Elements<Paragraph>()
               .LastOrDefault()?.ParagraphProperties?.SectionProperties;

    // ─── Section Breaks ───────────────────────────────────────────────────────

    private static DiffResult? DetectSectionBreak(WordprocessingDocument orig, WordprocessingDocument ans)
    {
        var origSects = GetAllSectPrs(orig);
        var ansSects  = GetAllSectPrs(ans);
        if (origSects.Count == ansSects.Count) return null;

        int count = ansSects.Count;
        if (count > origSects.Count)
        {
            int newIdx = origSects.Count + 1;
            if (newIdx <= count)
            {
                string startType = GetSectionStartType(ansSects[newIdx - 1]);
                return new DiffResult(
                    "word_section_break",
                    new() { ["section_index"] = (object)newIdx, ["start_type"] = startType },
                    Confidence: 0.9
                );
            }
        }
        return new DiffResult(
            "word_section_break",
            new() { ["section_count"] = (object)count },
            Confidence: 0.8,
            ManualReviewHint: "Section count changed; verify which section and break type to check"
        );
    }

    private static List<SectionProperties> GetAllSectPrs(WordprocessingDocument doc)
        => doc.MainDocumentPart?.Document.Body?.Descendants<SectionProperties>().ToList() ?? [];

    private static string GetSectionStartType(SectionProperties sectPr)
    {
        string typeVal = sectPr.GetFirstChild<SectionType>()?.Val?.InnerText ?? "";
        return typeVal switch
        {
            "continuous" => "continuous",
            "nextColumn" => "new_column",
            "nextPage"   => "new_page",
            "evenPage"   => "even_page",
            "oddPage"    => "odd_page",
            _            => "new_page",
        };
    }

    // ─── Bookmarks ────────────────────────────────────────────────────────────

    private static DiffResult? DetectBookmark(WordprocessingDocument orig, WordprocessingDocument ans)
    {
        var added = GetBookmarkNames(ans).Except(GetBookmarkNames(orig), StringComparer.OrdinalIgnoreCase).ToList();
        if (added.Count == 0) return null;

        string name       = added[0];
        string anchorText = FindBookmarkAnchorText(ans, name);
        return new DiffResult(
            "word_bookmark",
            new() { ["name"] = name, ["find_text"] = anchorText },
            Confidence: 0.9,
            ManualReviewHint: added.Count > 1 ? $"Multiple bookmarks added: {string.Join(", ", added)}" : null
        );
    }

    private static HashSet<string> GetBookmarkNames(WordprocessingDocument doc)
    {
        var body = doc.MainDocumentPart?.Document.Body;
        return body?.Descendants<BookmarkStart>()
            .Where(b => !string.IsNullOrEmpty(b.Name?.Value))
            .Select(b => b.Name!.Value!)
            .ToHashSet(StringComparer.OrdinalIgnoreCase) ?? [];
    }

    private static string FindBookmarkAnchorText(WordprocessingDocument doc, string bookmarkName)
    {
        var body = doc.MainDocumentPart?.Document.Body;
        if (body == null) return bookmarkName;
        foreach (var bm in body.Descendants<BookmarkStart>())
        {
            if (!string.Equals(bm.Name?.Value, bookmarkName, StringComparison.OrdinalIgnoreCase)) continue;
            var para = bm.Ancestors<Paragraph>().FirstOrDefault();
            string text = string.Concat(para?.Descendants<DocumentFormat.OpenXml.Wordprocessing.Text>().Select(t => t.Text) ?? []).Trim();
            if (!string.IsNullOrWhiteSpace(text)) return text;
        }
        return bookmarkName;
    }

    // ─── Footnotes ────────────────────────────────────────────────────────────

    private static DiffResult? DetectFootnote(WordprocessingDocument orig, WordprocessingDocument ans)
    {
        var added = GetFootnoteTexts(ans).Except(GetFootnoteTexts(orig), StringComparer.OrdinalIgnoreCase).ToList();
        if (added.Count == 0) return null;
        string anchor = FindFootnoteAnchor(ans);
        return new DiffResult("word_footnote", new() { ["anchor_text"] = anchor, ["expected_text"] = added[0] }, Confidence: 0.85);
    }

    private static List<string> GetFootnoteTexts(WordprocessingDocument doc)
    {
        var part = doc.MainDocumentPart?.FootnotesPart;
        return part?.Footnotes.Elements<Footnote>()
            .Select(fn => string.Concat(fn.Descendants<DocumentFormat.OpenXml.Wordprocessing.Text>().Select(t => t.Text)).Trim())
            .Where(t => !string.IsNullOrEmpty(t)).ToList() ?? [];
    }

    private static string FindFootnoteAnchor(WordprocessingDocument doc)
    {
        var body = doc.MainDocumentPart?.Document.Body;
        if (body == null) return string.Empty;
        foreach (var fnRef in body.Descendants<FootnoteReference>())
        {
            var para = fnRef.Ancestors<Paragraph>().FirstOrDefault();
            string text = string.Concat(para?.Descendants<DocumentFormat.OpenXml.Wordprocessing.Text>().Select(t => t.Text) ?? []).Trim();
            if (!string.IsNullOrEmpty(text)) return text;
        }
        return string.Empty;
    }

    // ─── Endnotes ─────────────────────────────────────────────────────────────

    private static DiffResult? DetectEndnote(WordprocessingDocument orig, WordprocessingDocument ans)
    {
        var added = GetEndnoteTexts(ans).Except(GetEndnoteTexts(orig), StringComparer.OrdinalIgnoreCase).ToList();
        if (added.Count == 0) return null;
        return new DiffResult(
            "word_endnote",
            new() { ["anchor_text"] = string.Empty, ["expected_text"] = added[0] },
            Confidence: 0.8,
            ManualReviewHint: "Set anchor_text to the paragraph containing the endnote reference"
        );
    }

    private static List<string> GetEndnoteTexts(WordprocessingDocument doc)
    {
        var part = doc.MainDocumentPart?.EndnotesPart;
        return part?.Endnotes.Elements<Endnote>()
            .Select(en => string.Concat(en.Descendants<DocumentFormat.OpenXml.Wordprocessing.Text>().Select(t => t.Text)).Trim())
            .Where(t => !string.IsNullOrEmpty(t)).ToList() ?? [];
    }

    // ─── TOC ──────────────────────────────────────────────────────────────────

    private static DiffResult? DetectToc(WordprocessingDocument orig, WordprocessingDocument ans)
    {
        bool origHas = HasTocField(orig);
        bool ansHas  = HasTocField(ans);
        if (origHas == ansHas) return null;
        return new DiffResult("word_toc", new() { ["expected_exists"] = (object)ansHas });
    }

    private static bool HasTocField(WordprocessingDocument doc)
        => doc.MainDocumentPart?.Document.Body?
              .Descendants<FieldCode>().Any(fc => fc.Text.Contains("TOC", StringComparison.OrdinalIgnoreCase)) ?? false;

    // ─── Header / Footer ─────────────────────────────────────────────────────

    private static DiffResult? DetectHeaderFooter(WordprocessingDocument orig, WordprocessingDocument ans)
    {
        string origH = GetHeaderText(orig);
        string ansH  = GetHeaderText(ans);
        if (!string.Equals(origH, ansH, StringComparison.Ordinal))
            return new DiffResult("word_header_footer", new() { ["type"] = "header", ["expected_text"] = ansH }, Confidence: 0.9);

        string origF = GetFooterText(orig);
        string ansF  = GetFooterText(ans);
        if (!string.Equals(origF, ansF, StringComparison.Ordinal))
            return new DiffResult("word_header_footer", new() { ["type"] = "footer", ["expected_text"] = ansF }, Confidence: 0.9);

        return null;
    }

    private static string GetHeaderText(WordprocessingDocument doc)
    {
        var part = doc.MainDocumentPart?.HeaderParts.FirstOrDefault();
        return string.Concat(part?.Header.Descendants<DocumentFormat.OpenXml.Wordprocessing.Text>().Select(t => t.Text) ?? []).Trim();
    }

    private static string GetFooterText(WordprocessingDocument doc)
    {
        var part = doc.MainDocumentPart?.FooterParts.FirstOrDefault();
        return string.Concat(part?.Footer.Descendants<DocumentFormat.OpenXml.Wordprocessing.Text>().Select(t => t.Text) ?? []).Trim();
    }

    // ─── Comments ─────────────────────────────────────────────────────────────

    private static DiffResult? DetectComment(WordprocessingDocument orig, WordprocessingDocument ans)
    {
        int origCount = CountComments(orig);
        int ansCount  = CountComments(ans);
        if (origCount == ansCount) return null;
        bool added = ansCount > origCount;
        return new DiffResult(
            "word_comment",
            new() { ["action"] = added ? "added" : "deleted", ["expected_count"] = (object)ansCount },
            Confidence: 0.8,
            ManualReviewHint: "Specify author/text if a particular comment must be verified"
        );
    }

    private static int CountComments(WordprocessingDocument doc)
        => doc.MainDocumentPart?.WordprocessingCommentsPart?.Comments.Elements<Comment>().Count() ?? 0;

    // ─── Track Changes ────────────────────────────────────────────────────────

    private static DiffResult? DetectTrackChanges(WordprocessingDocument orig, WordprocessingDocument ans)
    {
        bool origHas = HasRevisionMarks(orig);
        bool ansHas  = HasRevisionMarks(ans);
        if (origHas && !ansHas)
            return new DiffResult("word_track_changes", new() { ["accepted"] = (object)true }, Confidence: 0.95);
        return null;
    }

    private static bool HasRevisionMarks(WordprocessingDocument doc)
    {
        var body = doc.MainDocumentPart?.Document.Body;
        return body != null && (body.Descendants<Inserted>().Any() || body.Descendants<Deleted>().Any());
    }

    // ─── Paragraph Style ─────────────────────────────────────────────────────

    private static DiffResult? DetectParagraphStyle(WordprocessingDocument orig, WordprocessingDocument ans)
    {
        var origStyles = GetParagraphStyles(orig);
        var ansStyles  = GetParagraphStyles(ans);
        foreach (var kvp in ansStyles)
        {
            if (origStyles.TryGetValue(kvp.Key, out string? origStyle) && origStyle != kvp.Value)
            {
                return new DiffResult(
                    "word_paragraph_style",
                    new() { ["find_text"] = kvp.Key, ["expected_style"] = kvp.Value },
                    Confidence: 0.85
                );
            }
        }
        return null;
    }

    private static Dictionary<string, string> GetParagraphStyles(WordprocessingDocument doc)
    {
        var result = new Dictionary<string, string>(StringComparer.Ordinal);
        var body   = doc.MainDocumentPart?.Document.Body;
        if (body == null) return result;
        foreach (var para in body.Elements<Paragraph>())
        {
            string text  = GetParaText(para);
            if (string.IsNullOrEmpty(text)) continue;
            string style = para.ParagraphProperties?.ParagraphStyleId?.Val?.Value ?? "Normal";
            result[text] = style;
        }
        return result;
    }

    // ─── Images ───────────────────────────────────────────────────────────────

    private static DiffResult? DetectImage(WordprocessingDocument orig, WordprocessingDocument ans)
    {
        int origCount = orig.MainDocumentPart?.ImageParts.Count() ?? 0;
        int ansCount  = ans.MainDocumentPart?.ImageParts.Count()  ?? 0;
        if (origCount == ansCount) return null;
        return new DiffResult(
            "word_image",
            new() { ["min_count"] = (object)ansCount },
            Confidence: 0.9,
            ManualReviewHint: "Add border/position params manually if a specific style must be verified"
        );
    }

    // ─── Find Text ────────────────────────────────────────────────────────────

    private static DiffResult? DetectFindText(WordprocessingDocument orig, WordprocessingDocument ans)
    {
        var origParas = GetParaTexts(orig);
        var ansParas  = GetParaTexts(ans);

        var removed = origParas.Except(ansParas, StringComparer.Ordinal).Where(t => t.Length > 20).ToList();
        if (removed.Count == 1)
            return new DiffResult(
                "word_find_text",
                new() { ["text"] = removed[0], ["exists"] = (object)false },
                Confidence: 0.7,
                ManualReviewHint: "Verify this removal is the intended question action"
            );

        var added = ansParas.Except(origParas, StringComparer.Ordinal).Where(t => t.Length > 20).ToList();
        if (added.Count == 1)
            return new DiffResult(
                "word_find_text",
                new() { ["text"] = added[0], ["exists"] = (object)true },
                Confidence: 0.7,
                ManualReviewHint: "Verify this is the intended check text"
            );

        return null;
    }

    // ─── Shared helpers ───────────────────────────────────────────────────────

    private static string GetParaText(Paragraph para)
        => string.Concat(para.Descendants<DocumentFormat.OpenXml.Wordprocessing.Text>().Select(t => t.Text)).Trim();

    private static Paragraph? FindParaByText(Body body, string text)
        => body.Elements<Paragraph>().FirstOrDefault(p => string.Equals(GetParaText(p), text, StringComparison.Ordinal));

    private static HashSet<string> GetParaTexts(WordprocessingDocument doc)
    {
        var body = doc.MainDocumentPart?.Document.Body;
        return body?.Elements<Paragraph>()
            .Select(GetParaText)
            .Where(t => t.Length > 0)
            .ToHashSet(StringComparer.Ordinal) ?? [];
    }

    // ─── Mail Merge ───────────────────────────────────────────────────────────

    private static DiffResult? DetectMailMerge(WordprocessingDocument orig, WordprocessingDocument ans)
    {
        const string WNS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

        var origMerge = orig.MainDocumentPart?.DocumentSettingsPart?.Settings
            ?.Elements().FirstOrDefault(e => e.LocalName == "mailMerge");
        var ansMerge  = ans.MainDocumentPart?.DocumentSettingsPart?.Settings
            ?.Elements().FirstOrDefault(e => e.LocalName == "mailMerge");

        if (ansMerge == null) return null;  // no mail merge in answer
        if (origMerge != null) return null; // was already configured before

        var cp = new Dictionary<string, object?> { ["is_main_document"] = true };

        // Extract <w:mainDocumentType w:val="formLetters"/>
        var docTypeElem = ansMerge.Elements().FirstOrDefault(e => e.LocalName == "mainDocumentType");
        string? typeVal = docTypeElem?.GetAttribute("val", WNS).Value;
        string? mappedType = typeVal switch
        {
            "formLetters"   => "form_letters",
            "mailingLabels" => "mailing_labels",
            "envelopes"     => "envelopes",
            "catalog"       => "catalog",
            _               => null,
        };
        if (mappedType != null) cp["main_doc_type"] = mappedType;

        return new DiffResult("word_mail_merge", cp, Confidence: 0.9);
    }

    // ─── Document Protection ─────────────────────────────────────────────────

    private static DiffResult? DetectDocumentProtection(WordprocessingDocument orig, WordprocessingDocument ans)
    {
        const string WNS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

        var origSettings = orig.MainDocumentPart?.DocumentSettingsPart?.Settings;
        var ansSettings  = ans.MainDocumentPart?.DocumentSettingsPart?.Settings;

        var origProt = origSettings?.Elements().FirstOrDefault(e => e.LocalName == "documentProtection");
        var ansProt  = ansSettings?.Elements().FirstOrDefault(e => e.LocalName == "documentProtection");

        if (ansProt == null) return null;

        string? editAttr        = ansProt.GetAttribute("edit", WNS).Value;
        string? enforcementAttr = ansProt.GetAttribute("enforcement", WNS).Value;
        bool enforced = enforcementAttr == "1";

        // Skip if protection already existed with the same type
        if (origProt != null)
        {
            string? origEdit = origProt.GetAttribute("edit", WNS).Value;
            if (string.Equals(editAttr, origEdit, StringComparison.OrdinalIgnoreCase)) return null;
        }

        if (!enforced) return null;

        string? protType = editAttr switch
        {
            "readOnly"       => "read_only",
            "trackedChanges" => "no_changes",
            "comments"       => "comments",
            "forms"          => "form_fields",
            _                => "read_only",
        };

        return new DiffResult(
            "word_document_protection",
            new() { ["protection_type"] = protType },
            Confidence: 1.0
        );
    }

}
