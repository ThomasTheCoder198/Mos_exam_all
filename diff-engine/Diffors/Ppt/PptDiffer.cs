using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using DiffEngine.Models;
using A = DocumentFormat.OpenXml.Drawing;

namespace DiffEngine.Diffors.Ppt;

/// <summary>
/// Diffs two .pptx files using the Open XML SDK. No COM; no Office required.
/// </summary>
public sealed class PptDiffer : DocDifferBase<PresentationDocument>
{
    protected override PresentationDocument OpenDoc(string path)
        => PresentationDocument.Open(path, false);

    protected override IEnumerable<DiffResult?> RunDetectors(PresentationDocument orig, PresentationDocument ans)
    {
        var results = new List<DiffResult?>();
        results.Add(DetectSlideCount(orig, ans));
        results.Add(DetectTransition(orig, ans));
        results.Add(DetectSection(orig, ans));
        results.Add(DetectMedia(orig, ans));
        results.Add(DetectSlideText(orig, ans));
        results.Add(DetectMaster(orig, ans));
        results.Add(DetectAnimation(orig, ans));
        results.Add(DetectShapeEffect(orig, ans));
        results.Add(DetectShapeGroup(orig, ans));
        results.Add(DetectShapePosition(orig, ans));
        results.Add(DetectChartInSlide(orig, ans));
        results.Add(DetectTableInSlide(orig, ans));
        results.Add(DetectZoom(orig, ans));
        results.Add(DetectSmartArtInSlide(orig, ans));
        results.Add(DiffUtils.DetectFileProperty(orig, ans, "ppt_file_property"));
        results.Add(DetectShapeFill(orig, ans));
        return results;
    }

    // ─── Slide Count ──────────────────────────────────────────────────────────

    private static DiffResult? DetectSlideCount(PresentationDocument orig, PresentationDocument ans)
    {
        int origCount = CountSlides(orig);
        int ansCount  = CountSlides(ans);
        if (origCount == ansCount) return null;

        return new DiffResult(
            "ppt_slide",
            new() { ["expected_count"] = (object)ansCount },
            Confidence: 0.9
        );
    }

    private static int CountSlides(PresentationDocument doc)
        => doc.PresentationPart?.Presentation.SlideIdList?.Count() ?? 0;

    // ─── Transitions ─────────────────────────────────────────────────────────

    private static DiffResult? DetectTransition(PresentationDocument orig, PresentationDocument ans)
    {
        var origTransitions = GetSlideTransitions(orig);
        var ansTransitions  = GetSlideTransitions(ans);

        bool allHadNone = origTransitions.All(t => !t.HasTransition);
        bool allHaveNow = ansTransitions.All(t => t.HasTransition) && ansTransitions.Count > 0;
        if (allHadNone && allHaveNow)
        {
            var cp = new Dictionary<string, object?> { ["apply_to"] = "all" };
            var durs = ansTransitions.Where(t => t.DurationSec.HasValue)
                .Select(t => t.DurationSec!.Value).Distinct().ToList();
            if (durs.Count == 1) cp["duration"] = durs[0];
            return new DiffResult("ppt_transition", cp, Confidence: 0.9,
                ManualReviewHint: "Add entry_effect integer (PpEntryEffect enum) if a specific transition type must be checked");
        }

        for (int i = 0; i < Math.Min(origTransitions.Count, ansTransitions.Count); i++)
        {
            if (!origTransitions[i].HasTransition && ansTransitions[i].HasTransition)
            {
                var cp = new Dictionary<string, object?> { ["apply_to"] = (object)(i + 1) };
                if (ansTransitions[i].DurationSec.HasValue) cp["duration"] = ansTransitions[i].DurationSec!.Value;
                if (ansTransitions[i].TypeName != null) cp["type"] = ansTransitions[i].TypeName;
                return new DiffResult("ppt_transition", cp, Confidence: 0.85,
                    ManualReviewHint: "Add entry_effect integer if specific transition type must be checked");
            }
        }

        return null;
    }

    private record SlideTransitionInfo(bool HasTransition, double? DurationSec, string? TypeName);

    private static List<SlideTransitionInfo> GetSlideTransitions(PresentationDocument doc)
    {
        var result = new List<SlideTransitionInfo>();
        foreach (var rId in GetSlideRIds(doc))
        {
            var slidePart  = doc.PresentationPart?.GetPartById(rId) as SlidePart;
            var transition = slidePart?.Slide.Descendants<Transition>().FirstOrDefault();

            double? durSec   = null;
            string? typeName = null;
            if (transition != null)
            {
                string durAttr = transition.GetAttribute("dur", "").Value;
                if (int.TryParse(durAttr, out int durMs) && durMs > 0)
                    durSec = Math.Round(durMs / 1000.0, 2);
                typeName = transition.ChildElements.FirstOrDefault()?.LocalName;
            }

            result.Add(new(transition != null, durSec, typeName));
        }
        return result;
    }

    // ─── Sections ─────────────────────────────────────────────────────────────

    private static DiffResult? DetectSection(PresentationDocument orig, PresentationDocument ans)
    {
        int origCount = CountSections(orig);
        int ansCount  = CountSections(ans);
        if (origCount == ansCount) return null;

        string? firstName = GetFirstNewSectionName(orig, ans);
        var cp = new Dictionary<string, object?> { ["expected_count"] = (object)ansCount };
        if (firstName != null) cp["name"] = firstName;
        return new DiffResult("ppt_section", cp, Confidence: 0.9);
    }

    private static int CountSections(PresentationDocument doc)
    {
        var extList = doc.PresentationPart?.Presentation.PresentationExtensionList;
        return extList?.Descendants().Count(e => e.LocalName == "section") ?? 0;
    }

    private static string? GetFirstNewSectionName(PresentationDocument orig, PresentationDocument ans)
    {
        var origNames = GetSectionNames(orig);
        var ansNames  = GetSectionNames(ans);
        return ansNames.Except(origNames, StringComparer.OrdinalIgnoreCase).FirstOrDefault();
    }

    private static List<string> GetSectionNames(PresentationDocument doc)
    {
        var extList = doc.PresentationPart?.Presentation.PresentationExtensionList;
        if (extList == null) return [];
        return extList.Descendants()
            .Where(e => e.LocalName == "section")
            .Select(e => e.GetAttribute("name", string.Empty).Value)
            .Where(n => !string.IsNullOrEmpty(n))
            .ToList()!;
    }

    // ─── Media ────────────────────────────────────────────────────────────────

    private static DiffResult? DetectMedia(PresentationDocument orig, PresentationDocument ans)
    {
        int origCount = CountMediaParts(orig);
        int ansCount  = CountMediaParts(ans);
        if (origCount == ansCount) return null;

        return new DiffResult(
            "ppt_media",
            new() { ["expected_count"] = (object)ansCount },
            Confidence: 0.85,
            ManualReviewHint: "Specify slide_index and media_type if a particular media element must be checked"
        );
    }

    private static int CountMediaParts(PresentationDocument doc)
    {
        int count = 0;
        foreach (var rId in GetSlideRIds(doc))
        {
            var slidePart = doc.PresentationPart?.GetPartById(rId) as SlidePart;
            count += slidePart?.DataPartReferenceRelationships.Count() ?? 0;
        }
        return count;
    }

    // ─── Slide Text ───────────────────────────────────────────────────────────

    private static DiffResult? DetectSlideText(PresentationDocument orig, PresentationDocument ans)
    {
        var origTexts = GetSlideTexts(orig);
        var ansTexts  = GetSlideTexts(ans);

        for (int i = 0; i < Math.Min(origTexts.Count, ansTexts.Count); i++)
        {
            if (origTexts[i] != ansTexts[i])
            {
                return new DiffResult(
                    "ppt_slide_text",
                    new() { ["slide_index"] = (object)(i + 1), ["expected_text"] = ansTexts[i] },
                    Confidence: 0.8
                );
            }
        }
        return null;
    }

    private static List<string> GetSlideTexts(PresentationDocument doc)
    {
        var result = new List<string>();
        foreach (var rId in GetSlideRIds(doc))
        {
            var slidePart = doc.PresentationPart?.GetPartById(rId) as SlidePart;
            string text = string.Concat(
                slidePart?.Slide.Descendants<A.Text>().Select(t => t.Text) ?? []).Trim();
            result.Add(text);
        }
        return result;
    }

    // ─── Master Layouts ───────────────────────────────────────────────────────

    private static DiffResult? DetectMaster(PresentationDocument orig, PresentationDocument ans)
    {
        int origLayouts = CountLayouts(orig);
        int ansLayouts  = CountLayouts(ans);
        if (origLayouts == ansLayouts) return null;

        return new DiffResult(
            "ppt_master",
            new() { ["layout_count"] = (object)ansLayouts },
            Confidence: 0.85
        );
    }

    private static int CountLayouts(PresentationDocument doc)
        => doc.PresentationPart?.SlideMasterParts
            .Sum(m => m.SlideLayoutParts.Count()) ?? 0;

    // ─── Animation ────────────────────────────────────────────────────────────

    private static DiffResult? DetectAnimation(PresentationDocument orig, PresentationDocument ans)
    {
        var origAnims = GetAnimatedShapes(orig);
        var ansAnims  = GetAnimatedShapes(ans);

        foreach (var anim in ansAnims)
        {
            bool existed = origAnims.Any(o => o.SlideIndex == anim.SlideIndex && o.ShapeName == anim.ShapeName);
            if (existed) continue;

            var cp = new Dictionary<string, object?>
            {
                ["slide_index"] = (object)anim.SlideIndex,
                ["shape_name"]  = anim.ShapeName,
            };
            if (anim.DurationSec.HasValue) cp["duration"] = anim.DurationSec.Value;
            string? effectType = anim.PresetId.HasValue ? PresetIdToEffectType(anim.PresetId.Value) : null;
            if (effectType != null) cp["effect_type"] = effectType;

            return new DiffResult(
                "ppt_animation", cp, Confidence: effectType != null ? 0.8 : 0.7,
                ManualReviewHint: effectType == null
                    ? $"presetID={anim.PresetId}; map to effect_type (e.g. fly_in) and add direction from PowerPoint's Animation panel"
                    : "Add direction (e.g. from_left) from PowerPoint's Animation panel if required"
            );
        }
        return null;
    }

    private record AnimInfo(int SlideIndex, string ShapeName, double? DurationSec, int? PresetId);

    private static List<AnimInfo> GetAnimatedShapes(PresentationDocument doc)
    {
        var result   = new List<AnimInfo>();
        var slideRIds = GetSlideRIds(doc);

        for (int i = 0; i < slideRIds.Count; i++)
        {
            var slidePart = doc.PresentationPart?.GetPartById(slideRIds[i]) as SlidePart;
            if (slidePart == null) continue;

            var timing = slidePart.Slide.Timing;
            if (timing == null) continue;

            // Shape ID → Name map from the slide's shape tree
            var shapeMap = new Dictionary<uint, string>();
            foreach (var shape in slidePart.Slide.CommonSlideData?.ShapeTree?.Elements<Shape>() ?? [])
            {
                uint? sid  = shape.NonVisualShapeProperties?.NonVisualDrawingProperties?.Id?.Value;
                string? nm = shape.NonVisualShapeProperties?.NonVisualDrawingProperties?.Name?.Value;
                if (sid.HasValue && nm != null) shapeMap[sid.Value] = nm;
            }

            // ShapeTarget elements in timing identify which shapes are animated
            foreach (var spTgt in timing.Descendants<ShapeTarget>())
            {
                // spid attribute maps to the shape's cNvPr id
                uint? shapeId = null;
                string spidStr = spTgt.GetAttribute("spid", string.Empty).Value;
                if (uint.TryParse(spidStr, out uint sid)) shapeId = sid;
                if (shapeId == null) continue;

                string shapeName = shapeMap.GetValueOrDefault(shapeId.Value, $"Shape {shapeId}");
                double? dur      = FindAnimDuration(spTgt);
                int?    preset   = FindAnimPresetId(spTgt);
                result.Add(new AnimInfo(i + 1, shapeName, dur, preset));
                break; // one animation per slide is enough to confirm the detector fired
            }
        }
        return result;
    }

    private static double? FindAnimDuration(ShapeTarget spTgt)
    {
        foreach (var ctn in spTgt.Ancestors<CommonTimeNode>())
        {
            string? durStr = ctn.Duration?.Value;
            if (string.IsNullOrEmpty(durStr) || durStr == "indefinite") continue;
            if (double.TryParse(durStr, out double ms) && ms > 0 && ms < 1_000_000)
                return ms / 1000.0;
        }
        return null;
    }

    private static int? FindAnimPresetId(ShapeTarget spTgt)
    {
        foreach (var ctn in spTgt.Ancestors<CommonTimeNode>())
        {
            int? id = ctn.PresetId?.Value;
            if (id.HasValue && id.Value > 0) return id.Value;
        }
        return null;
    }

    private static string? PresetIdToEffectType(int presetId) => presetId switch
    {
        1  => "appear",
        2  => "fly_in",
        10 => "fade",
        13 => "split",
        22 => "wipe",
        23 => "zoom",
        _  => null,
    };

    // ─── Shape Effects ────────────────────────────────────────────────────────

    private static DiffResult? DetectShapeEffect(PresentationDocument orig, PresentationDocument ans)
    {
        var origEffects = GetShapeEffects(orig);
        var ansEffects  = GetShapeEffects(ans);

        foreach (var effect in ansEffects)
        {
            bool existed = origEffects.Any(o =>
                o.SlideIndex == effect.SlideIndex
                && o.ShapeName == effect.ShapeName
                && o.EffectType == effect.EffectType);
            if (existed) continue;

            return new DiffResult(
                "ppt_shape_effect",
                new()
                {
                    ["slide_index"]   = (object)effect.SlideIndex,
                    ["shape_filter"]  = effect.ShapeName,
                    ["effect_type"]   = effect.EffectType,
                    ["properties"]    = new Dictionary<string, object?>(),
                },
                Confidence: 0.7,
                ManualReviewHint: "Populate 'properties' (e.g. distance, size, transparency) from the Format Shape → Effects panel"
            );
        }
        return null;
    }

    private record ShapeEffectInfo(int SlideIndex, string ShapeName, string EffectType);

    private static List<ShapeEffectInfo> GetShapeEffects(PresentationDocument doc)
    {
        var result   = new List<ShapeEffectInfo>();
        var slideRIds = GetSlideRIds(doc);

        for (int i = 0; i < slideRIds.Count; i++)
        {
            var slidePart = doc.PresentationPart?.GetPartById(slideRIds[i]) as SlidePart;
            if (slidePart == null) continue;

            foreach (var shape in slidePart.Slide.CommonSlideData?.ShapeTree?.Elements<Shape>() ?? [])
            {
                string shapeName = shape.NonVisualShapeProperties?.NonVisualDrawingProperties?.Name?.Value
                    ?? string.Empty;

                var effectList = shape.Descendants<A.EffectList>().FirstOrDefault();
                if (effectList == null) continue;

                string effectType = "effect";
                if (effectList.GetFirstChild<A.OuterShadow>() != null
                    || effectList.GetFirstChild<A.InnerShadow>() != null)
                    effectType = "shadow";
                else if (effectList.GetFirstChild<A.Glow>() != null)
                    effectType = "glow";
                else if (effectList.GetFirstChild<A.Reflection>() != null)
                    effectType = "reflection";

                result.Add(new ShapeEffectInfo(i + 1, shapeName, effectType));
            }
        }
        return result;
    }

    // ─── Shape Groups ─────────────────────────────────────────────────────────

    private static DiffResult? DetectShapeGroup(PresentationDocument orig, PresentationDocument ans)
    {
        var origGroups = GetGroupCountPerSlide(orig);
        var ansGroups  = GetGroupCountPerSlide(ans);

        for (int i = 0; i < Math.Max(origGroups.Count, ansGroups.Count); i++)
        {
            int origCount = i < origGroups.Count ? origGroups[i] : 0;
            int ansCount  = i < ansGroups.Count  ? ansGroups[i]  : 0;
            if (ansCount <= origCount) continue;

            // Try to read the new group's name
            string? grpName = null;
            string? rId     = GetSlideRIds(ans).ElementAtOrDefault(i);
            if (rId != null)
            {
                var slidePart = ans.PresentationPart?.GetPartById(rId) as SlidePart;
                grpName = slidePart?.Slide.CommonSlideData?.ShapeTree?.Elements<GroupShape>()
                    .Skip(origCount)
                    .Select(g => g.NonVisualGroupShapeProperties?.NonVisualDrawingProperties?.Name?.Value)
                    .FirstOrDefault();
            }

            var cp = new Dictionary<string, object?> { ["slide_index"] = (object)(i + 1), ["min_items"] = (object)2 };
            if (!string.IsNullOrEmpty(grpName)) cp["group_name"] = grpName;

            return new DiffResult("ppt_shape_group", cp, Confidence: 0.85);
        }
        return null;
    }

    private static List<int> GetGroupCountPerSlide(PresentationDocument doc)
    {
        var result = new List<int>();
        foreach (var rId in GetSlideRIds(doc))
        {
            var slidePart = doc.PresentationPart?.GetPartById(rId) as SlidePart;
            int count = slidePart?.Slide.CommonSlideData?.ShapeTree?.Elements<GroupShape>().Count() ?? 0;
            result.Add(count);
        }
        return result;
    }

    // ─── Charts in Slides ─────────────────────────────────────────────────────

    private static DiffResult? DetectChartInSlide(PresentationDocument orig, PresentationDocument ans)
    {
        var origCounts = GetChartCountPerSlide(orig);
        var ansCounts  = GetChartCountPerSlide(ans);

        for (int i = 0; i < Math.Max(origCounts.Count, ansCounts.Count); i++)
        {
            int origCount = i < origCounts.Count ? origCounts[i] : 0;
            int ansCount  = i < ansCounts.Count  ? ansCounts[i]  : 0;
            if (ansCount <= origCount) continue;

            return new DiffResult(
                "ppt_chart",
                new() { ["slide_index"] = (object)(i + 1), ["has_chart"] = (object)true },
                Confidence: 0.75,
                ManualReviewHint: "Add chart_type, has_title, title, legend_visible params from the chart's Format panel"
            );
        }
        return null;
    }

    private static List<int> GetChartCountPerSlide(PresentationDocument doc)
    {
        const string chartUri = "http://schemas.openxmlformats.org/drawingml/2006/chart";
        var result = new List<int>();
        foreach (var rId in GetSlideRIds(doc))
        {
            var slidePart = doc.PresentationPart?.GetPartById(rId) as SlidePart;
            int count = slidePart?.Slide.CommonSlideData?.ShapeTree?
                .Elements<GraphicFrame>()
                .Count(gf => gf.Graphic?.GraphicData?.Uri?.Value == chartUri) ?? 0;
            result.Add(count);
        }
        return result;
    }

    // ─── Tables in Slides ─────────────────────────────────────────────────────

    private static DiffResult? DetectTableInSlide(PresentationDocument orig, PresentationDocument ans)
    {
        var origPerSlide = GetTablesPerSlide(orig);
        var ansPerSlide  = GetTablesPerSlide(ans);

        for (int i = 0; i < Math.Max(origPerSlide.Count, ansPerSlide.Count); i++)
        {
            var origList = i < origPerSlide.Count ? origPerSlide[i] : [];
            var ansList  = i < ansPerSlide.Count  ? ansPerSlide[i]  : [];
            if (ansList.Count <= origList.Count) continue;

            var tbl = ansList.Last();
            return new DiffResult(
                "ppt_table",
                new() { ["slide_index"] = (object)(i + 1), ["rows"] = (object)tbl.Rows, ["columns"] = (object)tbl.Cols },
                Confidence: 0.9
            );
        }
        return null;
    }

    private record PptTableInfo(int Rows, int Cols);

    private static List<List<PptTableInfo>> GetTablesPerSlide(PresentationDocument doc)
    {
        const string tableUri = "http://schemas.openxmlformats.org/drawingml/2006/table";
        var result = new List<List<PptTableInfo>>();

        foreach (var rId in GetSlideRIds(doc))
        {
            var slidePart = doc.PresentationPart?.GetPartById(rId) as SlidePart;
            var tables    = new List<PptTableInfo>();

            foreach (var gf in slidePart?.Slide.CommonSlideData?.ShapeTree?.Elements<GraphicFrame>()
                ?? Enumerable.Empty<GraphicFrame>())
            {
                if (gf.Graphic?.GraphicData?.Uri?.Value != tableUri) continue;

                var tbl  = gf.Graphic.GraphicData.GetFirstChild<A.Table>();
                if (tbl  == null) continue;

                int rows = tbl.Elements<A.TableRow>().Count();
                int cols = tbl.Elements<A.TableRow>().FirstOrDefault()
                              ?.Elements<A.TableCell>().Count() ?? 0;
                tables.Add(new PptTableInfo(rows, cols));
            }
            result.Add(tables);
        }
        return result;
    }

    // ─── Zoom Objects ─────────────────────────────────────────────────────────

    private static DiffResult? DetectZoom(PresentationDocument orig, PresentationDocument ans)
    {
        var origZooms = GetZoomSlides(orig);
        var ansZooms  = GetZoomSlides(ans);

        var newZooms = ansZooms.Except(origZooms).ToList();
        if (newZooms.Count == 0) return null;

        return new DiffResult(
            "ppt_zoom",
            new() { ["slide_index"] = (object)newZooms[0], ["exists"] = (object)true },
            Confidence: 0.8
        );
    }

    private static List<int> GetZoomSlides(PresentationDocument doc)
    {
        var result   = new List<int>();
        var slideRIds = GetSlideRIds(doc);

        for (int i = 0; i < slideRIds.Count; i++)
        {
            var slidePart = doc.PresentationPart?.GetPartById(slideRIds[i]) as SlidePart;
            bool hasZoom  = slidePart?.Slide.CommonSlideData?.ShapeTree?
                .Elements<Shape>()
                .Any(s => (s.NonVisualShapeProperties?.NonVisualDrawingProperties?.Name?.Value ?? "")
                    .Contains("Zoom", StringComparison.OrdinalIgnoreCase)) ?? false;
            if (hasZoom) result.Add(i + 1);
        }
        return result;
    }

    // ─── SmartArt in Slides ───────────────────────────────────────────────────

    private static DiffResult? DetectSmartArtInSlide(PresentationDocument orig, PresentationDocument ans)
    {
        var origTextsPerSlide = GetSmartArtTextsPerSlide(orig);
        var ansTextsPerSlide  = GetSmartArtTextsPerSlide(ans);

        for (int i = 0; i < ansTextsPerSlide.Count; i++)
        {
            var ansTexts  = ansTextsPerSlide[i];
            var origTexts = i < origTextsPerSlide.Count ? origTextsPerSlide[i] : [];

            bool changed = ansTexts.Count != origTexts.Count
                || ansTexts.Except(origTexts, StringComparer.OrdinalIgnoreCase).Any();
            if (!changed || ansTexts.Count == 0) continue;

            return new DiffResult(
                "ppt_smartart",
                new() { ["slide_index"] = (object)(i + 1), ["expected_texts"] = ansTexts },
                Confidence: 0.9
            );
        }
        return null;
    }

    private static List<List<string>> GetSmartArtTextsPerSlide(PresentationDocument doc)
    {
        var result = new List<List<string>>();
        foreach (var rId in GetSlideRIds(doc))
        {
            var slidePart = doc.PresentationPart?.GetPartById(rId) as SlidePart;
            var texts = slidePart?.DiagramDataParts
                .SelectMany(dp => dp.DataModelRoot?.Descendants<A.Text>() ?? [])
                .Select(t => t.Text?.Trim() ?? "")
                .Where(t => !string.IsNullOrEmpty(t))
                .ToList() ?? [];
            result.Add(texts);
        }
        return result;
    }

    // ─── Shape Position ───────────────────────────────────────────────────────

    private static DiffResult? DetectShapePosition(PresentationDocument orig, PresentationDocument ans)
    {
        var origPos = GetShapePositions(orig);
        var ansPos  = GetShapePositions(ans);

        const long EMU_PER_PT = 12700L;
        const long TOLERANCE  = 5L * EMU_PER_PT; // ±5 pt

        foreach (var a in ansPos)
        {
            var o = origPos.FirstOrDefault(p =>
                p.SlideIndex == a.SlideIndex &&
                string.Equals(p.ShapeName, a.ShapeName, StringComparison.OrdinalIgnoreCase));
            if (o == null) continue;

            bool xChanged  = Math.Abs(o.X  - a.X)  > TOLERANCE;
            bool yChanged  = Math.Abs(o.Y  - a.Y)  > TOLERANCE;
            bool cxChanged = Math.Abs(o.CX - a.CX) > TOLERANCE;
            bool cyChanged = Math.Abs(o.CY - a.CY) > TOLERANCE;
            if (!xChanged && !yChanged && !cxChanged && !cyChanged) continue;

            var cp = new Dictionary<string, object?>
            {
                ["slide_index"] = (object)a.SlideIndex,
                ["shape_name"]  = a.ShapeName,
            };
            if (xChanged)  cp["left"]   = Math.Round((double)a.X  / EMU_PER_PT, 1);
            if (yChanged)  cp["top"]    = Math.Round((double)a.Y  / EMU_PER_PT, 1);
            if (cxChanged) cp["width"]  = Math.Round((double)a.CX / EMU_PER_PT, 1);
            if (cyChanged) cp["height"] = Math.Round((double)a.CY / EMU_PER_PT, 1);

            return new DiffResult("ppt_shape_position", cp, Confidence: 0.85);
        }
        return null;
    }

    private record ShapePosInfo(int SlideIndex, string ShapeName, long X, long Y, long CX, long CY);

    private static List<ShapePosInfo> GetShapePositions(PresentationDocument doc)
    {
        var result   = new List<ShapePosInfo>();
        var slideRIds = GetSlideRIds(doc);

        for (int i = 0; i < slideRIds.Count; i++)
        {
            var slidePart = doc.PresentationPart?.GetPartById(slideRIds[i]) as SlidePart;
            if (slidePart == null) continue;

            var tree = slidePart.Slide.CommonSlideData?.ShapeTree;
            if (tree == null) continue;

            foreach (var elem in tree.ChildElements)
            {
                if (elem.LocalName is not ("sp" or "pic" or "graphicFrame")) continue;

                string? name = elem.Descendants()
                    .FirstOrDefault(e => e.LocalName == "cNvPr")
                    ?.GetAttribute("name", "").Value;
                if (string.IsNullOrEmpty(name)) continue;

                var off = elem.Descendants<A.Offset>().FirstOrDefault();
                var ext = elem.Descendants<A.Extents>().FirstOrDefault();
                if (off == null || ext == null) continue;

                long x  = off.X?.Value  ?? 0L;
                long y  = off.Y?.Value  ?? 0L;
                long cx = ext.Cx?.Value ?? 0L;
                long cy = ext.Cy?.Value ?? 0L;
                if (cx == 0 && cy == 0) continue;

                result.Add(new ShapePosInfo(i + 1, name, x, y, cx, cy));
            }
        }
        return result;
    }

    // ─── Shared helpers ───────────────────────────────────────────────────────

    private static List<string> GetSlideRIds(PresentationDocument doc)
        => doc.PresentationPart?.Presentation.SlideIdList?.Elements<SlideId>()
            .Select(s => s.RelationshipId?.Value ?? string.Empty)
            .Where(s => !string.IsNullOrEmpty(s))
            .ToList() ?? [];

    // ─── Shape Fill ───────────────────────────────────────────────────────────

    private static DiffResult? DetectShapeFill(PresentationDocument orig, PresentationDocument ans)
    {
        var slideRIds = GetSlideRIds(ans);
        var origRIds  = GetSlideRIds(orig);

        for (int i = 0; i < slideRIds.Count; i++)
        {
            var ansPart = ans.PresentationPart?.GetPartById(slideRIds[i]) as SlidePart;
            if (ansPart == null) continue;

            var origPart = i < origRIds.Count
                ? orig.PresentationPart?.GetPartById(origRIds[i]) as SlidePart
                : null;

            var origFills = GetShapeFills(origPart);

            foreach (var (shapeName, fillInfo) in GetShapeFills(ansPart))
            {
                origFills.TryGetValue(shapeName, out string? origFill);
                if (string.Equals(fillInfo, origFill, StringComparison.OrdinalIgnoreCase)) continue;

                // Parse the fill info string: "solid:#FF0000" or "gradient" or "none" etc.
                string fillType   = fillInfo.Split(':')[0];
                string? colorHex  = fillInfo.Contains(':') ? fillInfo.Split(':')[1] : null;

                var cp = new Dictionary<string, object?>
                {
                    ["slide_index"] = (object)(i + 1),
                    ["shape_name"]  = shapeName,
                    ["fill_type"]   = fillType,
                };
                if (colorHex != null) cp["color"] = "#" + colorHex;

                return new DiffResult("ppt_shape_fill", cp, Confidence: 0.9);
            }
        }
        return null;
    }

    // Returns shape_name → fill descriptor ("solid:FF0000", "gradient", "none", etc.)
    private static Dictionary<string, string> GetShapeFills(SlidePart? slidePart)
    {
        var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        if (slidePart == null) return result;

        var tree = slidePart.Slide.CommonSlideData?.ShapeTree;
        if (tree == null) return result;

        foreach (var shape in tree.Elements<Shape>())
        {
            string? name = shape.NonVisualShapeProperties?.NonVisualDrawingProperties?.Name?.Value;
            if (string.IsNullOrEmpty(name)) continue;

            var spPr = shape.ShapeProperties;
            if (spPr == null) continue;

            // Check for known fill types using LocalName (avoids A. alias conflicts)
            var solidFill = spPr.Elements().FirstOrDefault(e => e.LocalName == "solidFill");
            if (solidFill != null)
            {
                // Try to get hex color from <a:srgbClr val="FF0000"/>
                string? hex = solidFill.Elements()
                    .FirstOrDefault(e => e.LocalName == "srgbClr")
                    ?.GetAttribute("val", "").Value;
                result[name] = hex != null ? $"solid:{hex.ToUpperInvariant()}" : "solid";
                continue;
            }

            if (spPr.Elements().Any(e => e.LocalName == "gradFill")) { result[name] = "gradient"; continue; }
            if (spPr.Elements().Any(e => e.LocalName == "noFill"))   { result[name] = "none";     continue; }
            if (spPr.Elements().Any(e => e.LocalName == "pattFill")) { result[name] = "pattern";  continue; }
            if (spPr.Elements().Any(e => e.LocalName == "blipFill")) { result[name] = "picture";  continue; }
        }
        return result;
    }
}
