using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using DiffEngine.Models;
using A = DocumentFormat.OpenXml.Drawing;

namespace DiffEngine.Diffors.Ppt;

/// <summary>
/// Diffs two .pptx files using the Open XML SDK. No COM; no Office required.
/// </summary>
public sealed class PptDiffer : IDocDiffer
{
    public List<DiffResult> Diff(string originalPath, string answerPath)
    {
        using var orig = PresentationDocument.Open(originalPath, false);
        using var ans  = PresentationDocument.Open(answerPath,  false);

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
        results.Add(DetectChartInSlide(orig, ans));
        results.Add(DetectTableInSlide(orig, ans));
        results.Add(DetectZoom(orig, ans));
        results.Add(DetectSmartArtInSlide(orig, ans));
        results.Add(DetectFileProperty(orig, ans));

        return results.Where(r => r != null).Cast<DiffResult>().ToList();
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
            // All slides got the same transition — take the first one's details
            var sample  = ansTransitions.FirstOrDefault(t => t.HasTransition);
            var cp      = new Dictionary<string, object?> { ["apply_to"] = "all" };
            if (sample?.Type != null)         cp["type"]          = sample.Type;
            if (sample?.EffectOption != null) cp["effect_option"] = sample.EffectOption;
            if (sample?.DurationSec != null)  cp["duration"]      = sample.DurationSec;

            bool hasType = sample?.Type != null;
            return new DiffResult(
                "ppt_transition", cp, Confidence: hasType ? 0.95 : 0.9,
                ManualReviewHint: hasType ? null : "Verify transition type manually (newer Office effects use extension namespaces)"
            );
        }

        for (int i = 0; i < Math.Min(origTransitions.Count, ansTransitions.Count); i++)
        {
            if (origTransitions[i].HasTransition || !ansTransitions[i].HasTransition) continue;

            var ti  = ansTransitions[i];
            var cp  = new Dictionary<string, object?> { ["apply_to"] = (object)(i + 1) };
            if (ti.Type != null)         cp["type"]          = ti.Type;
            if (ti.EffectOption != null) cp["effect_option"] = ti.EffectOption;
            if (ti.DurationSec != null)  cp["duration"]      = ti.DurationSec;

            return new DiffResult(
                "ppt_transition", cp, Confidence: ti.Type != null ? 0.9 : 0.85,
                ManualReviewHint: ti.Type == null ? "Verify transition type manually" : null
            );
        }

        return null;
    }

    private record SlideTransitionInfo(bool HasTransition, string? Type, string? EffectOption, double? DurationSec);

    private static List<SlideTransitionInfo> GetSlideTransitions(PresentationDocument doc)
    {
        var result = new List<SlideTransitionInfo>();
        foreach (var rId in GetSlideRIds(doc))
        {
            var slidePart  = doc.PresentationPart?.GetPartById(rId) as SlidePart;
            var transition = slidePart?.Slide.Descendants<Transition>().FirstOrDefault();
            if (transition == null) { result.Add(new(false, null, null, null)); continue; }

            (string? type, string? effectOption) = ReadTransitionType(transition);
            double? dur = ReadTransitionDuration(transition);
            result.Add(new(true, type, effectOption, dur));
        }
        return result;
    }

    private static (string? Type, string? EffectOption) ReadTransitionType(Transition transition)
    {
        // First meaningful child (skip sound/extLst) → transition type name
        var typeEl = transition.ChildElements
            .FirstOrDefault(e => e.LocalName is not ("extLst" or "sndAc" or "snd"));
        if (typeEl == null) return (null, null);

        string typeName     = TransitionLocalNameToType(typeEl.LocalName);
        string? dir         = typeEl.GetAttribute("dir",    string.Empty).Value;
        string? orient      = typeEl.GetAttribute("orient", string.Empty).Value;
        string? effectOption = DirToEffectOption(typeEl.LocalName, dir, orient);
        return (typeName, effectOption);
    }

    private static string TransitionLocalNameToType(string localName) => localName switch
    {
        "fade"      => "Fade",
        "push"      => "Push",
        "wipe"      => "Wipe",
        "split"     => "Split",
        "wheel"     => "Wheel",
        "zoom"      => "Zoom",
        "cover"     => "Cover",
        "pull"      => "Uncover",
        "cut"       => "Cut",
        "strips"    => "Strips",
        "blinds"    => "Blinds",
        "checker"   => "Checker",
        "comb"      => "Comb",
        "dissolve"  => "Dissolve",
        "diamond"   => "Diamond",
        "newsflash" => "Newsflash",
        "plus"      => "Plus",
        "randomBar" => "RandomBars",
        "random"    => "Random",
        "wedge"     => "Wedge",
        // Office 2010+ extension elements (p14: namespace) fall through to raw name
        _           => localName,
    };

    private static string? DirToEffectOption(string localName, string? dir, string? orient)
    {
        if (localName == "split")
        {
            return (orient?.ToLowerInvariant(), dir?.ToLowerInvariant()) switch
            {
                ("vert",  "in")  => "VerticalIn",
                ("vert",  "out") => "VerticalOut",
                ("horiz", "in")  => "HorizontalIn",
                ("horiz", "out") => "HorizontalOut",
                _                => orient,
            };
        }

        return dir?.ToLowerInvariant() switch
        {
            "l" => "FromLeft",
            "r" => "FromRight",
            "u" => "FromTop",
            "d" => "FromBottom",
            _   => string.IsNullOrEmpty(dir) ? null : dir,
        };
    }

    private static double? ReadTransitionDuration(Transition transition)
    {
        string? durStr = transition.GetAttribute("dur", string.Empty).Value;
        if (string.IsNullOrEmpty(durStr)) return null;
        return double.TryParse(durStr, out double ms) ? Math.Round(ms / 1000.0, 1) : null;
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
            if (anim.EffectType != null)   cp["effect_type"] = anim.EffectType;
            if (anim.Direction  != null)   cp["direction"]   = anim.Direction;
            if (anim.DurationSec.HasValue) cp["duration"]    = anim.DurationSec.Value;

            bool hasType = anim.EffectType != null;
            return new DiffResult(
                "ppt_animation", cp, Confidence: hasType ? 0.85 : 0.7,
                ManualReviewHint: hasType ? null : "Verify effect_type and direction from PowerPoint's Animation panel"
            );
        }
        return null;
    }

    private record AnimInfo(int SlideIndex, string ShapeName, string? EffectType, string? Direction, double? DurationSec);

    private static List<AnimInfo> GetAnimatedShapes(PresentationDocument doc)
    {
        var result    = new List<AnimInfo>();
        var slideRIds = GetSlideRIds(doc);

        for (int i = 0; i < slideRIds.Count; i++)
        {
            var slidePart = doc.PresentationPart?.GetPartById(slideRIds[i]) as SlidePart;
            if (slidePart == null) continue;

            var timing = slidePart.Slide.Timing;
            if (timing == null) continue;

            var shapeMap = new Dictionary<uint, string>();
            foreach (var shape in slidePart.Slide.CommonSlideData?.ShapeTree?.Elements<Shape>() ?? [])
            {
                uint? sid  = shape.NonVisualShapeProperties?.NonVisualDrawingProperties?.Id?.Value;
                string? nm = shape.NonVisualShapeProperties?.NonVisualDrawingProperties?.Name?.Value;
                if (sid.HasValue && nm != null) shapeMap[sid.Value] = nm;
            }

            foreach (var spTgt in timing.Descendants<ShapeTarget>())
            {
                string spidStr = spTgt.GetAttribute("spid", string.Empty).Value;
                if (!uint.TryParse(spidStr, out uint sid)) continue;

                string shapeName = shapeMap.GetValueOrDefault(sid, $"Shape {sid}");

                // Walk up to find the CommonTimeNode that carries preset info
                var animCtn = spTgt.Ancestors<CommonTimeNode>()
                    .FirstOrDefault(c => c.PresetId?.Value > 0);

                string? effectType = null;
                string? direction  = null;
                double? dur        = null;

                if (animCtn != null)
                {
                    uint   presetId      = animCtn.PresetId?.Value ?? 0;
                    int    presetSubtype = animCtn.PresetSubtype?.Value ?? 0;
                    string presetClass   = animCtn.PresetClass?.InnerText ?? string.Empty;
                    effectType = PresetIdToEffectType(presetId, presetClass);
                    direction  = PresetSubtypeToDirection(presetId, presetSubtype);
                    string? durStr = animCtn.Duration?.Value;
                    if (!string.IsNullOrEmpty(durStr) && durStr != "indefinite"
                        && double.TryParse(durStr, out double ms) && ms is > 0 and < 1_000_000)
                        dur = Math.Round(ms / 1000.0, 1);
                }

                result.Add(new AnimInfo(i + 1, shapeName, effectType, direction, dur));
                break; // one per slide is enough to confirm the detector fired
            }
        }
        return result;
    }

    // ECMA-376 Part 4 preset IDs (most common entrance effects)
    private static string? PresetIdToEffectType(uint presetId, string presetClass)
    {
        bool exit = presetClass.Equals("exit", StringComparison.OrdinalIgnoreCase);
        return presetId switch
        {
            1  => "appear",
            2  => exit ? "fly_out"     : "fly_in",
            3  => exit ? "float_out"   : "float_in",
            10 => "fade",
            11 => "blinds",
            12 => "box",
            13 => "checkerboard",
            15 => exit ? "crawl_out"   : "crawl_in",
            17 => "dissolve_in",
            21 => exit ? "peek_out"    : "peek_in",
            22 => "plus",
            23 => "random_bars",
            26 => "split",
            27 => "strips",
            28 => "swivel",
            29 => "wedge",
            30 => "wheel",
            31 => "wipe",
            32 => exit ? "zoom_out"    : "zoom_in",
            _  => null,
        };
    }

    // presetSubtype for fly_in/fly_out (presetID 2)
    private static string? PresetSubtypeToDirection(uint presetId, int subtype)
    {
        if (presetId != 2) return null; // direction only applies to fly_in/out
        return subtype switch
        {
            4   => "from_bottom",
            8   => "from_left",
            16  => "from_right",
            32  => "from_top",
            64  => "from_top_right",
            128 => "from_top_left",
            256 => "from_bottom_right",
            512 => "from_bottom_left",
            _   => null,
        };
    }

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

    // ─── File Properties ─────────────────────────────────────────────────────

    private static DiffResult? DetectFileProperty(PresentationDocument orig, PresentationDocument ans)
    {
        foreach (var prop in new[] { "category", "title", "subject", "keywords", "description" })
        {
            string? o = GetCoreProp(orig, prop);
            string? a = GetCoreProp(ans,  prop);
            if (!string.IsNullOrEmpty(a) && !string.Equals(o?.Trim(), a.Trim(), StringComparison.OrdinalIgnoreCase))
                return new DiffResult("ppt_file_property", new() { ["property"] = prop, ["expected"] = a });
        }
        return null;
    }

    private static string? GetCoreProp(PresentationDocument doc, string prop) => prop switch
    {
        "category"    => doc.PackageProperties.Category,
        "title"       => doc.PackageProperties.Title,
        "subject"     => doc.PackageProperties.Subject,
        "keywords"    => doc.PackageProperties.Keywords,
        "description" => doc.PackageProperties.Description,
        _             => null,
    };

    // ─── Shared helpers ───────────────────────────────────────────────────────

    private static List<string> GetSlideRIds(PresentationDocument doc)
        => doc.PresentationPart?.Presentation.SlideIdList?.Elements<SlideId>()
            .Select(s => s.RelationshipId?.Value ?? string.Empty)
            .Where(s => !string.IsNullOrEmpty(s))
            .ToList() ?? [];
}
