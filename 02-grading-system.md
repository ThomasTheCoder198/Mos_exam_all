# Grading System — C# COM Agent + Open XML SDK
> Đây là phần phức tạp và quan trọng nhất của dự án.
> Agent phải đọc kỹ file này trước khi implement bất kỳ checker nào.

---

## 1. Nguyên Tắc Cốt Lõi

**Không dùng XML diff. Dùng COM Automation là primary, Open XML SDK là escape hatch cho các trường hợp cụ thể.**

### Hai Approach

| Approach | Khi nào dùng | Ưu điểm | Nhược điểm |
|---|---|---|---|
| **COM Automation** | Live state (filter, sort, view, formatting) | Đọc real-time không cần save, chính xác 100% với state | ROT timing issue, deprecated API trong .NET 8 (cần P/Invoke) |
| **Open XML SDK** | Static content (metadata, SmartArt nodes, TOC, bookmarks) | Không cần Office running, không có ROT issue, nhanh hơn | Chỉ đọc được file đã save, không thấy unsaved live state |

### Quy Tắc Chọn Approach

```
Câu hỏi: Kết quả có phụ thuộc vào STATE chưa được save không?
  → Có (filter active, sort order, freeze panes view) → COM
  → Không (metadata, SmartArt content, text tìm kiếm, bookmark) → XML SDK

Câu hỏi: COM Object Model có expose property này không?
  → Có và dễ đọc → COM
  → Không hoặc limited (SmartArt nodes, TOC structure) → XML SDK
```

### Flow khi dùng XML SDK

Tauri save một bản temp copy của file trước khi trigger grading agent:
```
Candidate click Submit
→ Tauri: save_temp_file(officePath) → lưu vào %TEMP%\mos_grading\{sessionId}\exam.docx
→ Tauri: spawn GradingAgent.exe --payload <base64>  (payload có tempFilePath)
→ Checker COM: Marshal.GetActiveObject → đọc live Office
→ Checker XML: DocumentFormat.OpenXml.Open(tempFilePath) → đọc file đã save
```

---

## 2. Grading Agent Entry Point

```csharp
// Program.cs
// Nhận payload từ stdin hoặc --payload arg
// Output JSON kết quả ra stdout

static async Task Main(string[] args) {
    var payloadBase64 = GetPayload(args);
    var payload = JsonSerializer.Deserialize<GradePayload>(
        Convert.FromBase64String(payloadBase64)
    );

    var router = new CheckerRouter();
    var results = new List<CheckResult>();

    foreach (var question in payload.Questions) {
        try {
            var checker = router.GetChecker(question.CheckType);
            var result = await checker.Check(
                payload.OfficeApp,
                question.Id,
                question.CheckParams
            );
            results.Add(result);
        } catch (Exception ex) {
            results.Add(new CheckResult {
                QuestionId = question.Id,
                Passed = false,
                Detail = $"Grading error: {ex.Message}"
            });
        }
    }

    Console.WriteLine(JsonSerializer.Serialize(new GradeResponse {
        SessionId = payload.SessionId,
        Results = results
    }));
}
```

---

## 3. Checker Router

Legend: `[COM]` = dùng Marshal.GetActiveObject | `[XML]` = dùng Open XML SDK | `[FS]` = file system

```csharp
public class CheckerRouter {
    private readonly Dictionary<string, IChecker> _checkers = new() {

        // ── WORD ────────────────────────────────────────────────
        ["word_range_format"]    = new WordRangeFormatChecker(),    // [COM] live formatting
        ["word_paragraph_style"] = new WordParagraphStyleChecker(), // [COM] live style
        ["word_page_layout"]     = new WordPageLayoutChecker(),     // [COM] margin/orientation
        ["word_table"]           = new WordTableChecker(),          // [COM] table structure
        ["word_find_text"]       = new WordFindTextChecker(),       // [COM] live document
        ["word_header_footer"]   = new WordHeaderFooterChecker(),   // [COM] live header/footer
        ["word_section_break"]   = new WordSectionBreakChecker(),   // [COM] section structure
        ["word_list"]            = new WordListChecker(),           // [COM] list formatting
        ["word_track_changes"]   = new WordTrackChangesChecker(),   // [COM] live revisions state
        ["word_image"]           = new WordImageChecker(),          // [COM] image properties
        ["word_file_property"]   = new WordFilePropertyChecker(),   // [XML] core.xml metadata
        ["word_toc"]             = new WordTocChecker(),            // [XML] TOC structure phức tạp qua COM
        ["word_bookmark"]        = new WordBookmarkChecker(),       // [XML] bookmark elements đơn giản
        ["word_footnote"]        = new WordFootnoteChecker(),       // [XML] footnotes.xml part
        ["word_smartart"]        = new WordSmartArtChecker(),       // [XML] COM không expose nodes

        // ── EXCEL ───────────────────────────────────────────────
        ["excel_cell_value"]       = new ExcelCellValueChecker(),      // [COM] formula results cần live
        ["excel_cell_format"]      = new ExcelCellFormatChecker(),     // [COM] live cell format
        ["excel_range_format"]     = new ExcelRangeFormatChecker(),    // [COM] live range format
        ["excel_table"]            = new ExcelTableChecker(),          // [COM] table properties
        ["excel_chart"]            = new ExcelChartChecker(),          // [COM] chart object model
        ["excel_named_range"]      = new ExcelNamedRangeChecker(),     // [COM] named ranges
        ["excel_filter"]           = new ExcelFilterChecker(),         // [COM] volatile — không save vào XML
        ["excel_sort"]             = new ExcelSortChecker(),           // [COM] volatile — không save vào XML
        ["excel_freeze"]           = new ExcelFreezeChecker(),         // [COM] window view state
        ["excel_print"]            = new ExcelPrintChecker(),          // [COM] PageSetup live
        ["excel_conditional_fmt"]  = new ExcelConditionalFmtChecker(), // [COM] CF rules
        ["excel_sparkline"]        = new ExcelSparklineChecker(),      // [COM] sparkline groups
        ["excel_file_property"]    = new ExcelFilePropertyChecker(),   // [XML] core.xml metadata

        // ── POWERPOINT ──────────────────────────────────────────
        ["ppt_slide"]           = new PptSlideChecker(),           // [COM] slide count/layout
        ["ppt_slide_text"]      = new PptSlideTextChecker(),       // [COM] live text content
        ["ppt_shape_effect"]    = new PptShapeEffectChecker(),     // [COM] shadow/bevel properties
        ["ppt_shape_position"]  = new PptShapePositionChecker(),   // [COM] position coordinates
        ["ppt_shape_group"]     = new PptShapeGroupChecker(),      // [COM] group structure
        ["ppt_animation"]       = new PptAnimationChecker(),       // [COM] timeline sequence
        ["ppt_transition"]      = new PptTransitionChecker(),      // [COM] transition live state
        ["ppt_chart"]           = new PptChartChecker(),           // [COM] chart object model
        ["ppt_table"]           = new PptTableChecker(),           // [COM] table in slide
        ["ppt_zoom"]            = new PptZoomChecker(),            // [COM] view state
        ["ppt_section"]         = new PptSectionChecker(),         // [COM] section properties
        ["ppt_master"]          = new PptMasterChecker(),          // [COM] slide master
        ["ppt_smartart"]        = new PptSmartArtChecker(),        // [XML] COM không expose SmartArt nodes
        ["ppt_media"]           = new PptMediaChecker(),           // [XML] package relationships
        ["ppt_file_property"]   = new PptFilePropertyChecker(),    // [XML] core.xml metadata

        // ── COMMON ──────────────────────────────────────────────
        ["file_exists"]         = new FileExistsChecker(),         // [FS] File.Exists()
    };

    public IChecker GetChecker(string checkType) =>
        _checkers.TryGetValue(checkType, out var checker)
            ? checker
            : throw new NotSupportedException($"Unknown check_type: {checkType}");
}
```

---

## 4. Excel Checkers — Chi Tiết

### ExcelFilterChecker
```csharp
// check_params: { "sheet": "March", "table": "PolicyTable",
//                 "column": "Policy Type", "criteria": "MP" }
public CheckResult Check(string app, string id, JsonElement p) {
    var excel = (Excel.Application)Marshal.GetActiveObject("Excel.Application");
    var sheet = excel.ActiveWorkbook.Sheets[p.GetString("sheet")];
    var listObj = sheet.ListObjects[p.GetString("table")];

    var colName = p.GetString("column");
    var expected = p.GetString("criteria");

    // Tìm column index
    int colIdx = FindColumnIndex(listObj, colName);

    var filter = listObj.AutoFilter.Filters[colIdx];
    bool passed = filter.On &&
                  filter.Criteria1?.ToString() == expected;

    return Result(id, passed);
}
```

### ExcelSortChecker
```csharp
// check_params: { "sheet": "Orders", "table": "OrdersTable",
//   "levels": [
//     { "column": "Country", "order": "custom", "custom_list": ["Canada", "Germany"] },
//     { "column": "Product", "order": "ascending" }
//   ]
// }
public CheckResult Check(string app, string id, JsonElement p) {
    var excel = (Excel.Application)Marshal.GetActiveObject("Excel.Application");
    var sheet = excel.ActiveWorkbook.Sheets[p.GetString("sheet")];

    // Đọc actual row order từ table
    // So sánh với expected order
    // ...
}
```

### ExcelFreezeChecker
```csharp
// check_params: { "sheet": "Products", "frozen_rows": 3 }
public CheckResult Check(string app, string id, JsonElement p) {
    var excel = (Excel.Application)Marshal.GetActiveObject("Excel.Application");

    // Activate đúng sheet
    var sheet = excel.ActiveWorkbook.Sheets[p.GetString("sheet")];
    sheet.Activate();

    var window = excel.ActiveWindow;
    bool freezeOn = window.FreezePanes;
    var splitRow = (int)window.SplitRow;

    bool passed = freezeOn && splitRow == p.GetInt("frozen_rows");
    return Result(id, passed);
}
```

### ExcelPrintChecker
```csharp
// check_params: { "sheet": "January", "print_area": "A4:F12" }
public CheckResult Check(string app, string id, JsonElement p) {
    var excel = (Excel.Application)Marshal.GetActiveObject("Excel.Application");
    var sheet = excel.ActiveWorkbook.Sheets[p.GetString("sheet")];

    var actualArea = sheet.PageSetup.PrintArea;
    var expectedArea = p.GetString("print_area");

    bool passed = NormalizeRange(actualArea) == NormalizeRange(expectedArea);
    return Result(id, passed);
}
```

### ExcelChartChecker
```csharp
// check_params: { "sheet": "Summary", "chart_name": "Account Balances",
//   "checks": {
//     "legend_visible": false,
//     "data_labels": { "show": true, "position": "above" }
//   }
// }
public CheckResult Check(string app, string id, JsonElement p) {
    var excel = (Excel.Application)Marshal.GetActiveObject("Excel.Application");
    var sheet = excel.ActiveWorkbook.Sheets[p.GetString("sheet")];

    Chart chart = null;
    // Tìm chart theo tên hoặc lấy chart đầu tiên
    foreach (ChartObject co in sheet.ChartObjects()) {
        if (co.Name == p.GetString("chart_name") || p.GetString("chart_name") == null) {
            chart = co.Chart;
            break;
        }
    }

    if (chart == null) return Result(id, false, "Chart not found");

    var checks = p.GetProperty("checks");
    bool allPassed = true;

    if (checks.TryGetProperty("legend_visible", out var legendProp)) {
        bool expectedLegend = legendProp.GetBoolean();
        bool actualLegend = chart.HasLegend;
        allPassed &= actualLegend == expectedLegend;
    }

    if (checks.TryGetProperty("data_labels", out var labelProp)) {
        // Check data labels per series
        // ...
    }

    return Result(id, allPassed);
}
```

---

## 5. Word Checkers — Chi Tiết

### WordRangeFormatChecker
```csharp
// check_params: { "find_text": "hehe",
//   "expected": { "bold": true, "size": 14, "color": "#FF0000" }
// }
public CheckResult Check(string app, string id, JsonElement p) {
    var word = (Word.Application)Marshal.GetActiveObject("Word.Application");
    var doc = word.ActiveDocument;

    var findText = p.GetString("find_text");
    var expected = p.GetProperty("expected");

    // Find text trong document
    var find = doc.Range().Find;
    find.Text = findText;
    find.Execute();

    if (!find.Found) return Result(id, false, $"Text '{findText}' not found");

    var range = doc.Range().Find.Parent as Word.Range;
    bool allPassed = true;

    if (expected.TryGetProperty("bold", out var boldProp))
        allPassed &= range.Bold == (boldProp.GetBoolean() ? 1 : 0);

    if (expected.TryGetProperty("size", out var sizeProp))
        allPassed &= Math.Abs(range.Font.Size - sizeProp.GetSingle()) < 0.5f;

    if (expected.TryGetProperty("color", out var colorProp))
        allPassed &= CompareColor(range.Font.Color, colorProp.GetString());

    return Result(id, allPassed);
}
```

### WordFilePropertyChecker `[XML]`
```csharp
// check_params: { "property": "category", "expected": "Dinosaur" }
// Dùng XML SDK — đọc core.xml, không cần Office running
public CheckResult Check(string app, string id, JsonElement p) {
    var property = p.GetString("property");
    var expected = p.GetString("expected");

    using var doc = WordprocessingDocument.Open(_tempFilePath, false);
    var props = doc.PackageProperties;
    string actual = property switch {
        "category" => props.Category,
        "title"    => props.Title,
        "subject"  => props.Subject,
        "creator"  => props.Creator,
        "keywords" => props.Keywords,
        _          => null
    };

    // hidden_properties_removed: check RemovePersonalInformation vẫn cần COM
    if (property == "hidden_properties_removed") {
        var word = ComHelper.GetActiveWord();
        actual = word.ActiveDocument.RemovePersonalInformation ? "true" : "false";
        expected = "true";
    }

    bool passed = actual?.Trim() == expected?.Trim();
    return Result(id, passed);
}
```

### WordTrackChangesChecker
```csharp
// check_params: {
//   "accept_insertions": true,
//   "accept_deletions": true,
//   "reject_format_changes": true
// }
public CheckResult Check(string app, string id, JsonElement p) {
    var word = (Word.Application)Marshal.GetActiveObject("Word.Application");
    var doc = word.ActiveDocument;

    // Check không còn tracked changes pending
    var revisions = doc.Revisions;
    bool noInsertionsDeletions = true;
    bool noFormatAccepted = true;

    foreach (Word.Revision rev in revisions) {
        if (rev.Type == Word.WdRevisionType.wdRevisionInsert ||
            rev.Type == Word.WdRevisionType.wdRevisionDelete) {
            noInsertionsDeletions = false;
        }
        if (rev.Type == Word.WdRevisionType.wdRevisionProperty ||
            rev.Type == Word.WdRevisionType.wdRevisionStyle) {
            noFormatAccepted = false;
        }
    }

    bool passed = noInsertionsDeletions && !noFormatAccepted;
    return Result(id, passed);
}
```

---

## 6. PowerPoint Checkers — Chi Tiết

### PptTransitionChecker
```csharp
// check_params: { "apply_to": "all", "type": "Rotate",
//   "effect_option": "FromLeft", "duration": 3.0 }
public CheckResult Check(string app, string id, JsonElement p) {
    var ppt = (PowerPoint.Application)Marshal.GetActiveObject("PowerPoint.Application");
    var pres = ppt.ActivePresentation;

    var expectedType = p.GetString("type");
    var expectedDuration = p.GetDouble("duration");
    var applyTo = p.GetString("apply_to"); // "all" | slide index

    bool allPassed = true;

    foreach (PowerPoint.Slide slide in pres.Slides) {
        var transition = slide.SlideShowTransition;

        // Check transition type
        // PowerPoint COM: transition.EntryEffect
        bool typeMatch = CheckTransitionType(transition, expectedType);
        bool durationMatch = Math.Abs(transition.Duration - expectedDuration) < 0.1;

        allPassed &= typeMatch && durationMatch;
    }

    return Result(id, allPassed);
}
```

### PptShapeEffectChecker
```csharp
// check_params: { "slide_index": 6, "shape_filter": "arrow",
//   "effect_type": "innerShadow",
//   "properties": { "direction": "topLeft", "distance": 3 }
// }
public CheckResult Check(string app, string id, JsonElement p) {
    var ppt = (PowerPoint.Application)Marshal.GetActiveObject("PowerPoint.Application");
    var slide = ppt.ActivePresentation.Slides[p.GetInt("slide_index")];

    // Filter shapes by type
    var shapes = FilterShapes(slide, p.GetString("shape_filter"));
    if (!shapes.Any()) return Result(id, false, "Shapes not found");

    bool allPassed = true;
    foreach (var shape in shapes) {
        var shadow = shape.Shadow;
        var props = p.GetProperty("properties");

        bool hasShadow = shadow.Visible == Microsoft.Office.Core.MsoTriState.msoTrue;
        bool distanceMatch = Math.Abs(shadow.OffsetX - props.GetDouble("distance")) < 0.5;

        allPassed &= hasShadow && distanceMatch;
    }

    return Result(id, allPassed);
}
```

### PptAnimationChecker
```csharp
// check_params: { "slide_index": 3, "shape_name": "list_placeholder",
//   "effect_type": "fly_in", "direction": "FromLeft", "duration": 1.5 }
public CheckResult Check(string app, string id, JsonElement p) {
    var ppt = (PowerPoint.Application)Marshal.GetActiveObject("PowerPoint.Application");
    var slide = ppt.ActivePresentation.Slides[p.GetInt("slide_index")];

    var timeline = slide.TimeLine;
    bool found = false;

    foreach (PowerPoint.Effect effect in timeline.MainSequence) {
        if (effect.Shape.Name == p.GetString("shape_name") ||
            MatchesShapeFilter(effect.Shape, p.GetString("shape_name"))) {

            bool typeMatch = CheckAnimationType(effect, p.GetString("effect_type"));
            bool durationMatch = Math.Abs(
                effect.Timing.Duration - p.GetDouble("duration")) < 0.1;

            if (typeMatch && durationMatch) {
                found = true;
                break;
            }
        }
    }

    return Result(id, found);
}
```

---

## 7. FileExistsChecker

```csharp
// check_params: { "folder": "Documents", "filename": "Risk",
//   "extension": ".pdf" }
// Dùng cho câu hỏi Save As
public CheckResult Check(string app, string id, JsonElement p) {
    var folder = p.GetString("folder");
    var filename = p.GetString("filename");
    var extension = p.GetString("extension");

    string folderPath = folder == "Documents"
        ? Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments)
        : folder;

    string fullPath = Path.Combine(folderPath, filename + extension);
    bool exists = File.Exists(fullPath);

    return Result(id, exists,
        exists ? null : $"File not found: {fullPath}");
}
```

---

## 8. XML SDK Checkers — Chi Tiết

> NuGet: `DocumentFormat.OpenXml` (v3.x). Tất cả XML checkers nhận `_tempFilePath` qua constructor.

### ComHelper — P/Invoke thay Marshal.GetActiveObject (.NET 8)

```csharp
// Helpers/ComHelper.cs
// Marshal.GetActiveObject bị deprecated trong .NET 8 — phải dùng P/Invoke
public static class ComHelper {
    [DllImport("ole32.dll")]
    static extern int CLSIDFromProgIDEx([MarshalAs(UnmanagedType.LPWStr)] string progId, out Guid clsid);

    [DllImport("oleaut32.dll")]
    static extern int GetActiveObject(ref Guid clsid, IntPtr reserved,
        [MarshalAs(UnmanagedType.IUnknown)] out object obj);

    public static T GetActiveComObject<T>(string progId) {
        CLSIDFromProgIDEx(progId, out var clsid);
        GetActiveObject(ref clsid, IntPtr.Zero, out var obj);
        return (T)obj;
    }

    // Retry 5 lần vì Office chưa đăng ký ROT ngay sau khi launch
    public static Excel.Application GetActiveExcel() =>
        RetryGetActive<Excel.Application>("Excel.Application");

    public static Word.Application GetActiveWord() =>
        RetryGetActive<Word.Application>("Word.Application");

    public static PowerPoint.Application GetActivePpt() =>
        RetryGetActive<PowerPoint.Application>("PowerPoint.Application");

    static T RetryGetActive<T>(string progId, int maxAttempts = 5) {
        for (int i = 0; i < maxAttempts; i++) {
            try { return GetActiveComObject<T>(progId); }
            catch (COMException) when (i < maxAttempts - 1) {
                Thread.Sleep(1000); // ROT chưa register
            }
        }
        throw new COMException($"Cannot connect to {progId} after {maxAttempts} attempts");
    }
}
```

---

### FilePropertyChecker (Word / Excel / PPT) `[XML]`

```csharp
// check_params: { "property": "category", "expected": "Dinosaur" }
// Dùng chung cho word_file_property, excel_file_property, ppt_file_property
public class FilePropertyChecker : IChecker {
    public CheckResult Check(string officeApp, string id, JsonElement p) {
        var property = p.GetString("property");
        var expected = p.GetString("expected");
        string actual;

        using var pkg = OpenPackage(officeApp, _tempFilePath);
        var props = pkg.PackageProperties;

        actual = property switch {
            "category" => props.Category,
            "title"    => props.Title,
            "subject"  => props.Subject,
            "creator"  => props.Creator,
            "keywords" => props.Keywords,
            _          => throw new NotSupportedException($"Unknown property: {property}")
        };

        return Result(id, actual?.Trim() == expected?.Trim());
    }

    static OpenXmlPackage OpenPackage(string app, string path) => app switch {
        "word"  => WordprocessingDocument.Open(path, false),
        "excel" => SpreadsheetDocument.Open(path, false),
        "ppt"   => PresentationDocument.Open(path, false),
        _       => throw new NotSupportedException(app)
    };
}
```

---

### PptSmartArtChecker `[XML]`

```csharp
// check_params: { "slide_index": 2, "expected_texts": ["Strategy", "Growth", "Revenue"] }
// COM không expose SmartArt node content — phải dùng XML SDK
public CheckResult Check(string app, string id, JsonElement p) {
    using var pptDoc = PresentationDocument.Open(_tempFilePath, false);
    var slideIndex = p.GetInt("slide_index") - 1; // 0-based
    var expectedTexts = p.GetProperty("expected_texts")
                         .EnumerateArray()
                         .Select(x => x.GetString())
                         .ToList();

    var slidePart = pptDoc.PresentationPart.SlideParts.ElementAt(slideIndex);

    // SmartArt data là DiagramDataPart trong slide
    var dgDataParts = slidePart.DiagramDataParts.ToList();
    if (!dgDataParts.Any()) return Result(id, false, "No SmartArt found on slide");

    // Extract tất cả text nodes từ SmartArt XML
    var actualTexts = dgDataParts
        .SelectMany(dp => dp.DataModelRoot.Descendants<DocumentFormat.OpenXml.Drawing.Diagrams.Point>())
        .Where(pt => pt.Type?.Value == DocumentFormat.OpenXml.Drawing.Diagrams.STPointType.Node)
        .SelectMany(pt => pt.ShapeProperties?.Descendants<DocumentFormat.OpenXml.Drawing.Text>() ?? [])
        .Select(t => t.Text?.Trim())
        .Where(t => !string.IsNullOrEmpty(t))
        .ToList();

    bool passed = expectedTexts.All(e => actualTexts.Contains(e));
    return Result(id, passed, passed ? null : $"Missing: {string.Join(", ", expectedTexts.Except(actualTexts))}");
}
```

---

### WordBookmarkChecker `[XML]`

```csharp
// check_params: { "bookmark_name": "Section1", "exists": true }
public CheckResult Check(string app, string id, JsonElement p) {
    using var doc = WordprocessingDocument.Open(_tempFilePath, false);
    var bookmarkName = p.GetString("bookmark_name");
    var shouldExist = p.GetProperty("exists").GetBoolean();

    var exists = doc.MainDocumentPart.Document.Body
        .Descendants<DocumentFormat.OpenXml.Wordprocessing.BookmarkStart>()
        .Any(b => b.Name?.Value == bookmarkName);

    return Result(id, exists == shouldExist);
}
```

---

### WordFootnoteChecker `[XML]`

```csharp
// check_params: { "contains_text": "See page 12" }
public CheckResult Check(string app, string id, JsonElement p) {
    using var doc = WordprocessingDocument.Open(_tempFilePath, false);
    var expectedText = p.GetString("contains_text");

    var footnotesPart = doc.MainDocumentPart.FootnotesPart;
    if (footnotesPart == null) return Result(id, false, "No footnotes in document");

    bool found = footnotesPart.Footnotes
        .Descendants<DocumentFormat.OpenXml.Wordprocessing.Text>()
        .Any(t => t.Text?.Contains(expectedText) == true);

    return Result(id, found);
}
```

---

### PptMediaChecker `[XML]`

```csharp
// check_params: { "slide_index": 3, "media_type": "video", "exists": true }
// Kiểm tra slide có embed media (video/audio) không
public CheckResult Check(string app, string id, JsonElement p) {
    using var pptDoc = PresentationDocument.Open(_tempFilePath, false);
    var slideIndex = p.GetInt("slide_index") - 1;
    var mediaType = p.GetString("media_type"); // "video" | "audio" | "image"
    var shouldExist = p.GetProperty("exists").GetBoolean();

    var slidePart = pptDoc.PresentationPart.SlideParts.ElementAt(slideIndex);

    bool exists = mediaType switch {
        "video" => slidePart.DataPartReferenceRelationships
                    .OfType<VideoReferenceRelationship>().Any(),
        "audio" => slidePart.DataPartReferenceRelationships
                    .OfType<AudioReferenceRelationship>().Any(),
        "image" => slidePart.ImageParts.Any(),
        _       => false
    };

    return Result(id, exists == shouldExist);
}
```

---

## 10. Không Handle Được — Draw Highlighter

**PPT Câu 41: Draw Tab Highlighter**
```
"Dùng tab Draw tô nổi text bằng yellow 6mm highlighter"
→ Ink annotation lưu dạng binary blob
→ COM Object Model không expose content đủ để verify
→ KHÔNG implement được
→ Giải pháp: auto-pass câu này, thông báo khách hàng
```

---

## 11. Tolerance Values

| Property | Tolerance |
|---|---|
| Font size | ±0.5pt |
| Measurements (cm, inch) | ±0.05 |
| Animation duration | ±0.1s |
| Transition duration | ±0.1s |
| Shadow distance | ±0.5pt |
| Position coordinates | ±5px |
| Color | Exact match (normalize case) |
| Text content | Exact match (trim whitespace) |

---

## 12. Error Handling Rules

```csharp
// LUÔN wrap COM calls trong try/catch
// COM có thể throw COMException bất cứ lúc nào

public CheckResult SafeCheck(string id, Func<bool> checkFn) {
    try {
        bool passed = checkFn();
        return Result(id, passed);
    }
    catch (COMException ex) {
        // Office có thể không responsive
        return Result(id, false, $"COM Error: {ex.Message}");
    }
    catch (Exception ex) {
        return Result(id, false, $"Error: {ex.Message}");
    }
}
```
