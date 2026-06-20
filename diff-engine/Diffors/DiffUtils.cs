using DocumentFormat.OpenXml.Packaging;
using DiffEngine.Models;

namespace DiffEngine.Diffors;

internal static class DiffUtils
{
    internal static DiffResult? DetectFileProperty<T>(T orig, T ans, string checkType) where T : OpenXmlPackage
    {
        foreach (var prop in new[] { "category", "title", "subject", "keywords", "description" })
        {
            string? o = GetCoreProp(orig, prop);
            string? a = GetCoreProp(ans,  prop);
            if (!string.IsNullOrEmpty(a) && !string.Equals(o?.Trim(), a.Trim(), StringComparison.OrdinalIgnoreCase))
                return new DiffResult(checkType, new() { ["property"] = prop, ["expected"] = a });
        }
        return null;
    }

    private static string? GetCoreProp(OpenXmlPackage doc, string prop) => prop switch
    {
        "category"    => doc.PackageProperties.Category,
        "title"       => doc.PackageProperties.Title,
        "subject"     => doc.PackageProperties.Subject,
        "keywords"    => doc.PackageProperties.Keywords,
        "description" => doc.PackageProperties.Description,
        _             => null,
    };

    internal static bool IsAscending(List<string> values)
    {
        if (values.Count < 2) return false;
        if (values.Distinct(StringComparer.OrdinalIgnoreCase).Count() == 1) return false;
        if (values.All(v => double.TryParse(v, System.Globalization.NumberStyles.Any,
                System.Globalization.CultureInfo.InvariantCulture, out _)))
        {
            var nums = values.Select(v => double.Parse(v, System.Globalization.CultureInfo.InvariantCulture)).ToList();
            return nums.Zip(nums.Skip(1), (a, b) => a <= b).All(x => x);
        }
        return values.Zip(values.Skip(1), (a, b) =>
            string.Compare(a, b, StringComparison.OrdinalIgnoreCase) <= 0).All(x => x);
    }

    internal static bool IsDescending(List<string> values)
    {
        if (values.Count < 2) return false;
        if (values.Distinct(StringComparer.OrdinalIgnoreCase).Count() == 1) return false;
        if (values.All(v => double.TryParse(v, System.Globalization.NumberStyles.Any,
                System.Globalization.CultureInfo.InvariantCulture, out _)))
        {
            var nums = values.Select(v => double.Parse(v, System.Globalization.CultureInfo.InvariantCulture)).ToList();
            return nums.Zip(nums.Skip(1), (a, b) => a >= b).All(x => x);
        }
        return values.Zip(values.Skip(1), (a, b) =>
            string.Compare(a, b, StringComparison.OrdinalIgnoreCase) >= 0).All(x => x);
    }

    internal static string Truncate(string s, int max)
        => s.Length <= max ? s : s[..max];
}
