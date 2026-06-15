using System.Text.Json;
using DiffEngine.Diffors;
using DiffEngine.Diffors.Excel;
using DiffEngine.Diffors.Ppt;
using DiffEngine.Diffors.Word;
using DiffEngine.Models;

// UTF-8 stdout so JSON with Unicode paths/text is safe.
Console.OutputEncoding = System.Text.Encoding.UTF8;

// ── Parse args ──────────────────────────────────────────────────────────────
// Usage: DiffEngine.exe --original <path> --answer <path> --app <word|excel|ppt> [--question-id <id>]
string? originalPath = null;
string? answerPath   = null;
string? app          = null;
string? questionId   = null;

for (int i = 0; i < args.Length - 1; i++)
{
    switch (args[i].ToLowerInvariant())
    {
        case "--original":    originalPath = args[++i]; break;
        case "--answer":      answerPath   = args[++i]; break;
        case "--app":         app          = args[++i].ToLowerInvariant(); break;
        case "--question-id": questionId   = args[++i]; break;
    }
}

if (originalPath == null || answerPath == null || app == null)
{
    Console.Error.WriteLine("Usage: DiffEngine --original <path> --answer <path> --app <word|excel|ppt> [--question-id <id>]");
    Console.WriteLine(JsonSerializer.Serialize(new DiffResponse(
        questionId, [], ["Missing required arguments: --original, --answer, --app"],
        ManualReviewRequired: true), JsonOpts.Default));
    return 1;
}

if (!File.Exists(originalPath))
{
    Console.WriteLine(JsonSerializer.Serialize(new DiffResponse(
        questionId, [], [$"Original file not found: {originalPath}"],
        ManualReviewRequired: true), JsonOpts.Default));
    return 1;
}

if (!File.Exists(answerPath))
{
    Console.WriteLine(JsonSerializer.Serialize(new DiffResponse(
        questionId, [], [$"Answer file not found: {answerPath}"],
        ManualReviewRequired: true), JsonOpts.Default));
    return 1;
}

// ── Run the differ ──────────────────────────────────────────────────────────
try
{
    IDocDiffer differ = app switch
    {
        "word"  => new WordDiffer(),
        "excel" => new ExcelDiffer(),
        "ppt"   => new PptDiffer(),
        _       => throw new NotSupportedException($"Unknown app '{app}'. Expected word | excel | ppt.")
    };

    List<DiffResult> results = differ.Diff(originalPath, answerPath);
    var warnings = new List<string>();

    if (results.Count == 0)
    {
        warnings.Add(
            "No structural difference detected. The change may be volatile-state only " +
            "(e.g. sort order, conditional format rule, chart series color). " +
            "Manual check_params authoring required.");
    }
    else if (results.Count > 1)
    {
        warnings.Add(
            $"{results.Count} changes detected. Each question should produce exactly 1. " +
            "Review and delete the ones that are not the question's target change.");
    }

    // Collect manual-review hints as warnings
    foreach (var r in results.Where(r => r.ManualReviewHint != null))
        warnings.Add($"[{r.CheckType}] {r.ManualReviewHint}");

    bool needsReview = results.Count == 0 || results.Any(r => r.ManualReviewHint != null);

    var response = new DiffResponse(questionId, results, warnings, needsReview);
    Console.WriteLine(JsonSerializer.Serialize(response, JsonOpts.Pretty));
    return 0;
}
catch (Exception ex)
{
    var response = new DiffResponse(
        questionId, [],
        [$"Diff error: {ex.GetType().Name}: {ex.Message}"],
        ManualReviewRequired: true);
    Console.WriteLine(JsonSerializer.Serialize(response, JsonOpts.Default));
    return 2;
}
