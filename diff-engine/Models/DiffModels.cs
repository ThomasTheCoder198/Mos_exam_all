using System.Text.Json;
using System.Text.Json.Serialization;

namespace DiffEngine.Models;

public record DiffPayload(
    string OriginalPath,
    string AnswerPath,
    string OfficeApp,
    string? QuestionId = null
);

/// <summary>
/// A single detected change: the check_type + check_params the grading agent
/// will use to verify this question at exam time.
/// CheckParams is a plain Dictionary so it serialises to the exact JSON shape
/// each checker already expects.
/// </summary>
public record DiffResult(
    string CheckType,
    Dictionary<string, object?> CheckParams,
    double Confidence = 1.0,
    string? ManualReviewHint = null
);

public record DiffResponse(
    string? QuestionId,
    List<DiffResult> Results,
    List<string> Warnings,
    bool ManualReviewRequired = false
);

/// <summary>Shared serializer options — snake_case, write null as null.</summary>
public static class JsonOpts
{
    public static readonly JsonSerializerOptions Default = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.SnakeCaseLower,
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
        WriteIndented = false,
    };

    public static readonly JsonSerializerOptions Pretty = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.SnakeCaseLower,
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
        WriteIndented = true,
    };
}
