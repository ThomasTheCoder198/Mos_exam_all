using DocumentFormat.OpenXml.Packaging;
using DiffEngine.Models;

namespace DiffEngine.Diffors;

public abstract class DocDifferBase<TDoc> : IDocDiffer where TDoc : OpenXmlPackage
{
    public List<DiffResult> Diff(string originalPath, string answerPath)
    {
        using var orig = OpenDoc(originalPath);
        using var ans  = OpenDoc(answerPath);
        return RunDetectors(orig, ans).Where(r => r != null).Cast<DiffResult>().ToList();
    }

    protected abstract TDoc OpenDoc(string path);
    protected abstract IEnumerable<DiffResult?> RunDetectors(TDoc orig, TDoc ans);
}
