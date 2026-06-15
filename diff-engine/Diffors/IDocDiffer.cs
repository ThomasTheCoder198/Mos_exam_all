using DiffEngine.Models;

namespace DiffEngine.Diffors;

/// <summary>
/// One implementation per Office app. Each differ opens both files with the
/// Open XML SDK (no COM, no Office required) and runs a battery of detectors.
/// Returns all detected changes — typically exactly one per question file pair.
/// </summary>
public interface IDocDiffer
{
    List<DiffResult> Diff(string originalPath, string answerPath);
}
