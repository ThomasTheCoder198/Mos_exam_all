# Reference Engine Foundation Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Build the COM-free core of the reference-based grading engine — registries, the `IPropertyReader`/`IComparator` abstractions, the authoring `DeriveRules` confidence gate, and the grading loop — proven end-to-end on one file-based property (`excel.range.name`).

**Architecture:** A new `net8.0` class library `reference-engine/` with **no COM and no Office dependency**, so it builds and tests on any machine (CI-friendly). A `PropertyReader` reads one normalized property from a document; it is used **both** at authoring time (diff original vs answer → derive a `GradingRule`) and at grade time (read candidate → compare to the stored `expected`). The first reader reads from the saved file via Open XML SDK; COM-backed readers implement the same interface in later plans and live in `grading-agent/`.

**Tech Stack:** C# / .NET 8, `DocumentFormat.OpenXml` 3.1.0, `System.Text.Json` (in-box), `System.IO.Compression` (in-box), xUnit for tests.

## Global Constraints

- Target framework: **`net8.0`** for `reference-engine` (NOT `net8.0-windows` — the core must be COM-free and OS-agnostic). `Nullable` enable, `ImplicitUsings` enable, `LangVersion latest`.
- **Never** reference Office COM, `Microsoft.CSharp` `dynamic`, or `System.Runtime.InteropServices` Office calls from `reference-engine`. COM readers live in `grading-agent` in a later plan.
- JSON naming policy is **snake_case** for any persisted/transported shape, matching `grading-agent/Models/JsonOpts.cs` (`JsonNamingPolicy.SnakeCaseLower`).
- `expected` values are `System.Text.Json.Nodes.JsonNode?` — serializable and stored server-side; **never** returned to the candidate client (existing hard rule).
- Policy enum values are exactly: `auto` | `produced_file` | `app_capture` | `auto_pass`.
- Authoring status values are exactly: `OK` | `NEEDS_REVIEW` | `NEEDS_READER` (not persisted on the rule).
- TDD: every task writes the failing test first, watches it fail, implements minimally, watches it pass, commits.
- Reader id for the vertical slice is exactly `excel.range.name`; comparator id is exactly `exact`.
- Per-task test commands use the short form `--filter <ClassName>` for readability. dotnet interprets this as `FullyQualifiedName~<ClassName>`. If a filter ever matches **0 tests**, use the explicit form `--filter "FullyQualifiedName~<ClassName>"`. The authoritative run is Task 10 Step 3 (full suite, no filter).

---

## Design Note: COM vs XML (read before authoring any reader)

The project's Hard Rule (CLAUDE.md) and the approved spec both stand: **COM is the primary
backend; Open XML SDK is the escape hatch for what COM does not expose; never use XML *diff*
for grading.** This plan does **not** weaken that rule. Two clarifications the executor must
internalize so this slice does not set a wrong precedent:

1. **This is value-read-and-compare, not XML diff.** A reader reads ONE normalized property and
   a comparator checks it against the stored `expected`. That is categorically different from
   diffing two documents' XML to infer a grade.
2. **Why the first reader is XML-based.** `excel.range.name` (defined names) is **stable-in-file**
   — XML and COM return the same value — and the engine core is deliberately **COM-free** so it
   builds and tests headless in CI. So XML is correct here, not merely convenient.
3. **The decision rule still governs per reader.** When COM-backed readers arrive (Future Plan
   #1), **volatile** properties (filter, freeze panes, sort view, any non-persisted state) are
   **COM-only** — do **not** copy this XML pattern for them. `ReaderContext` will gain a live-app
   handle there; file-based readers like this one remain XML because their property is persisted.

---

## File Structure

```
reference-engine/
  ReferenceEngine.csproj                 — net8.0 lib, OpenXml pkg
  Model/
    TargetDescriptor.cs                  — { Kind, Selector }
    GradingRule.cs                       — the persisted rule
    AuthoringStatus.cs                   — enum OK/NEEDS_REVIEW/NEEDS_READER
    DeriveResult.cs                      — { Rules, Status, Message }
  Abstractions/
    IPropertyReader.cs                   — Read(ReaderContext, TargetDescriptor) -> JsonNode?
    ReaderContext.cs                     — { FilePath, OfficeApp }
    IComparator.cs                       — Equal(JsonNode?, JsonNode?) -> bool
    IChangeScanner.cs                    — Scan(orig, answer, app) -> IEnumerable<GradingRule>
  Registries/
    ReaderRegistry.cs
    ComparatorRegistry.cs
    ScannerRegistry.cs
  Comparators/
    ExactComparator.cs
  Readers/
    Excel/ExcelDefinedNamesReader.cs     — file-based, Open XML
  Authoring/
    ContentDiffProbe.cs                  — NEEDS_READER fail-safe
    DefinedNamesScanner.cs
    AuthoringService.cs                  — DeriveRules + confidence gate
  Grading/
    GradingService.cs                    — Grade(rule, candidatePath)

reference-engine.tests/
  ReferenceEngine.Tests.csproj           — xunit, ProjectReference to engine
  WorkbookFixture.cs                     — builds tiny .xlsx via Open XML
  ModelTests.cs
  ExactComparatorTests.cs
  RegistryTests.cs
  ExcelDefinedNamesReaderTests.cs
  DefinedNamesScannerTests.cs
  AuthoringServiceTests.cs
  GradingServiceTests.cs
  EndToEndTests.cs
```

---

### Task 1: Scaffold the engine library and test project

**Files:**
- Create: `reference-engine/ReferenceEngine.csproj`
- Create: `reference-engine.tests/ReferenceEngine.Tests.csproj`
- Create: `reference-engine.tests/SmokeTest.cs`

**Interfaces:**
- Consumes: nothing.
- Produces: assembly `ReferenceEngine` (root namespace `ReferenceEngine`) and a runnable xUnit project referencing it.

- [ ] **Step 1: Create the library csproj**

`reference-engine/ReferenceEngine.csproj`:
```xml
<Project Sdk="Microsoft.NET.Sdk">
  <PropertyGroup>
    <TargetFramework>net8.0</TargetFramework>
    <ImplicitUsings>enable</ImplicitUsings>
    <Nullable>enable</Nullable>
    <RootNamespace>ReferenceEngine</RootNamespace>
    <AssemblyName>ReferenceEngine</AssemblyName>
    <LangVersion>latest</LangVersion>
  </PropertyGroup>
  <ItemGroup>
    <PackageReference Include="DocumentFormat.OpenXml" Version="3.1.0" />
  </ItemGroup>
</Project>
```

- [ ] **Step 2: Create the test csproj**

`reference-engine.tests/ReferenceEngine.Tests.csproj`:
```xml
<Project Sdk="Microsoft.NET.Sdk">
  <PropertyGroup>
    <TargetFramework>net8.0</TargetFramework>
    <ImplicitUsings>enable</ImplicitUsings>
    <Nullable>enable</Nullable>
    <IsPackable>false</IsPackable>
  </PropertyGroup>
  <ItemGroup>
    <PackageReference Include="Microsoft.NET.Test.Sdk" Version="17.11.1" />
    <PackageReference Include="xunit" Version="2.9.2" />
    <PackageReference Include="xunit.runner.visualstudio" Version="2.8.2" />
  </ItemGroup>
  <ItemGroup>
    <ProjectReference Include="..\reference-engine\ReferenceEngine.csproj" />
  </ItemGroup>
</Project>
```

- [ ] **Step 3: Write a smoke test**

`reference-engine.tests/SmokeTest.cs`:
```csharp
namespace ReferenceEngine.Tests;

public class SmokeTest
{
    [Fact]
    public void Engine_assembly_is_referenced()
    {
        Assert.Equal("ReferenceEngine", typeof(ReferenceEngine.Marker).Assembly.GetName().Name);
    }
}
```

- [ ] **Step 4: Add the marker type so the smoke test compiles**

`reference-engine/Marker.cs`:
```csharp
namespace ReferenceEngine;

/// <summary>Empty anchor type so tests can reference the assembly by a known symbol.</summary>
public static class Marker { }
```

- [ ] **Step 5: Run the test and verify it passes**

Run: `dotnet test reference-engine.tests/ReferenceEngine.Tests.csproj`
Expected: PASS (1 test). If `dotnet` restore fails on package versions, run `dotnet restore` first and confirm the SDK is 8.x with `dotnet --version`.

- [ ] **Step 6: Commit**

```bash
git add reference-engine/ reference-engine.tests/
git commit -m "feat(engine): scaffold reference-engine library and xUnit test project"
```

---

### Task 2: Core models

**Files:**
- Create: `reference-engine/Model/TargetDescriptor.cs`
- Create: `reference-engine/Model/AuthoringStatus.cs`
- Create: `reference-engine/Model/GradingRule.cs`
- Create: `reference-engine/Model/DeriveResult.cs`
- Test: `reference-engine.tests/ModelTests.cs`

**Interfaces:**
- Consumes: nothing.
- Produces:
  - `record TargetDescriptor(string Kind, string? Selector = null)`
  - `enum AuthoringStatus { OK, NEEDS_REVIEW, NEEDS_READER }`
  - `record GradingRule { string QuestionId; string OfficeApp; TargetDescriptor Target; string ReaderId; JsonNode? Expected; string ComparatorId; string Policy = "auto"; }`
  - `record DeriveResult(IReadOnlyList<GradingRule> Rules, AuthoringStatus Status, string? Message = null)`

- [ ] **Step 1: Write the failing test**

`reference-engine.tests/ModelTests.cs`:
```csharp
using System.Text.Json.Nodes;
using ReferenceEngine.Model;

namespace ReferenceEngine.Tests;

public class ModelTests
{
    [Fact]
    public void GradingRule_defaults_to_auto_policy()
    {
        var rule = new GradingRule
        {
            QuestionId = "q1",
            OfficeApp = "excel",
            Target = new TargetDescriptor("defined_name", "SpringSales"),
            ReaderId = "excel.range.name",
            Expected = JsonValue.Create("Sheet1!$G$9:$G$14"),
            ComparatorId = "exact",
        };

        Assert.Equal("auto", rule.Policy);
        Assert.Equal("SpringSales", rule.Target.Selector);
        Assert.Equal("Sheet1!$G$9:$G$14", rule.Expected!.GetValue<string>());
    }

    [Fact]
    public void DeriveResult_carries_status_and_message()
    {
        var result = new DeriveResult(new List<GradingRule>(), AuthoringStatus.NEEDS_REVIEW, "no change");
        Assert.Equal(AuthoringStatus.NEEDS_REVIEW, result.Status);
        Assert.Equal("no change", result.Message);
    }
}
```

- [ ] **Step 2: Run test to verify it fails**

Run: `dotnet test reference-engine.tests/ --filter ModelTests`
Expected: FAIL — types `TargetDescriptor`, `GradingRule`, `DeriveResult`, `AuthoringStatus` do not exist.

- [ ] **Step 3: Write the models**

`reference-engine/Model/TargetDescriptor.cs`:
```csharp
namespace ReferenceEngine.Model;

/// <summary>
/// Identifies which object a rule concerns. Kind is interpreted by the reader
/// (e.g. "defined_name", "cell", "shape", "document"); Selector is the
/// kind-specific locator string (e.g. the name, "A1", a shape name).
/// </summary>
public sealed record TargetDescriptor(string Kind, string? Selector = null);
```

`reference-engine/Model/AuthoringStatus.cs`:
```csharp
namespace ReferenceEngine.Model;

/// <summary>
/// Outcome of deriving rules from an (original, answer) pair. Never persisted on
/// the rule; it is feedback to the admin at authoring time.
/// </summary>
public enum AuthoringStatus
{
    OK,
    NEEDS_REVIEW,
    NEEDS_READER,
}
```

`reference-engine/Model/GradingRule.cs`:
```csharp
using System.Text.Json.Nodes;

namespace ReferenceEngine.Model;

/// <summary>
/// One persisted grading rule: a property of a target compared to an expected
/// value. Expected is computed once at authoring and stored server-side; it is
/// never returned to the candidate client.
/// </summary>
public sealed record GradingRule
{
    public required string QuestionId { get; init; }
    public required string OfficeApp { get; init; }
    public required TargetDescriptor Target { get; init; }
    public required string ReaderId { get; init; }
    public JsonNode? Expected { get; init; }
    public required string ComparatorId { get; init; }

    /// <summary>auto | produced_file | app_capture | auto_pass</summary>
    public string Policy { get; init; } = "auto";
}
```

`reference-engine/Model/DeriveResult.cs`:
```csharp
namespace ReferenceEngine.Model;

/// <summary>Result of AuthoringService.DeriveRules.</summary>
public sealed record DeriveResult(
    IReadOnlyList<GradingRule> Rules,
    AuthoringStatus Status,
    string? Message = null);
```

- [ ] **Step 4: Run test to verify it passes**

Run: `dotnet test reference-engine.tests/ --filter ModelTests`
Expected: PASS (2 tests).

- [ ] **Step 5: Commit**

```bash
git add reference-engine/Model/ reference-engine.tests/ModelTests.cs
git commit -m "feat(engine): core models — TargetDescriptor, GradingRule, DeriveResult"
```

---

### Task 3: Comparator abstraction + ExactComparator + registry

**Files:**
- Create: `reference-engine/Abstractions/IComparator.cs`
- Create: `reference-engine/Comparators/ExactComparator.cs`
- Create: `reference-engine/Registries/ComparatorRegistry.cs`
- Test: `reference-engine.tests/ExactComparatorTests.cs`

**Interfaces:**
- Consumes: nothing.
- Produces:
  - `interface IComparator { string Id { get; } bool Equal(JsonNode? expected, JsonNode? actual); }`
  - `class ExactComparator : IComparator` with `Id == "exact"`
  - `class ComparatorRegistry` with `void Add(IComparator)`, `IComparator Get(string id)` (throws `KeyNotFoundException` on miss), and a static `ComparatorRegistry.Default()` pre-loaded with `exact`.

- [ ] **Step 1: Write the failing test**

`reference-engine.tests/ExactComparatorTests.cs`:
```csharp
using System.Text.Json.Nodes;
using ReferenceEngine.Comparators;
using ReferenceEngine.Registries;

namespace ReferenceEngine.Tests;

public class ExactComparatorTests
{
    private readonly ExactComparator _cmp = new();

    [Fact]
    public void Equal_strings_match()
        => Assert.True(_cmp.Equal(JsonValue.Create("A1"), JsonValue.Create("A1")));

    [Fact]
    public void Different_strings_do_not_match()
        => Assert.False(_cmp.Equal(JsonValue.Create("A1"), JsonValue.Create("B2")));

    [Fact]
    public void Both_null_match()
        => Assert.True(_cmp.Equal(null, null));

    [Fact]
    public void Null_vs_value_does_not_match()
        => Assert.False(_cmp.Equal(null, JsonValue.Create("A1")));

    [Fact]
    public void Object_values_match_by_canonical_json()
    {
        var a = new JsonObject { ["name"] = "x", ["refers_to"] = "Sheet1!$A$1" };
        var b = new JsonObject { ["refers_to"] = "Sheet1!$A$1", ["name"] = "x" };
        Assert.True(_cmp.Equal(a, b));
    }

    [Fact]
    public void Registry_default_has_exact()
        => Assert.Equal("exact", ComparatorRegistry.Default().Get("exact").Id);

    [Fact]
    public void Registry_get_unknown_throws()
        => Assert.Throws<KeyNotFoundException>(() => ComparatorRegistry.Default().Get("nope"));
}
```

- [ ] **Step 2: Run test to verify it fails**

Run: `dotnet test reference-engine.tests/ --filter ExactComparatorTests`
Expected: FAIL — `IComparator`, `ExactComparator`, `ComparatorRegistry` do not exist.

- [ ] **Step 3: Write the abstraction, comparator, and registry**

`reference-engine/Abstractions/IComparator.cs`:
```csharp
using System.Text.Json.Nodes;

namespace ReferenceEngine.Abstractions;

/// <summary>Compares an expected value to an actual value under one rule.</summary>
public interface IComparator
{
    string Id { get; }
    bool Equal(JsonNode? expected, JsonNode? actual);
}
```

`reference-engine/Comparators/ExactComparator.cs`:
```csharp
using System.Text.Json.Nodes;
using ReferenceEngine.Abstractions;

namespace ReferenceEngine.Comparators;

/// <summary>
/// Deep, order-insensitive value equality via canonical JSON. .NET 8 has no
/// JsonNode.DeepEquals, so we compare canonicalized serializations.
/// </summary>
public sealed class ExactComparator : IComparator
{
    public string Id => "exact";

    public bool Equal(JsonNode? expected, JsonNode? actual)
    {
        if (expected is null && actual is null) return true;
        if (expected is null || actual is null) return false;
        return Canonical(expected) == Canonical(actual);
    }

    private static string Canonical(JsonNode node) => node switch
    {
        JsonObject obj => "{" + string.Join(",", obj
            .OrderBy(kv => kv.Key, StringComparer.Ordinal)
            .Select(kv => $"\"{kv.Key}\":{(kv.Value is null ? "null" : Canonical(kv.Value))}")) + "}",
        JsonArray arr => "[" + string.Join(",", arr.Select(e => e is null ? "null" : Canonical(e))) + "]",
        _ => node.ToJsonString(),
    };
}
```

`reference-engine/Registries/ComparatorRegistry.cs`:
```csharp
using ReferenceEngine.Abstractions;
using ReferenceEngine.Comparators;

namespace ReferenceEngine.Registries;

/// <summary>Maps comparator id -> IComparator, mirroring CheckerRouter's pattern.</summary>
public sealed class ComparatorRegistry
{
    private readonly Dictionary<string, IComparator> _map =
        new(StringComparer.OrdinalIgnoreCase);

    public void Add(IComparator comparator) => _map[comparator.Id] = comparator;

    public IComparator Get(string id) => _map.TryGetValue(id, out var c)
        ? c
        : throw new KeyNotFoundException($"Unknown comparator id: {id}");

    /// <summary>Registry pre-loaded with the built-in comparators.</summary>
    public static ComparatorRegistry Default()
    {
        var r = new ComparatorRegistry();
        r.Add(new ExactComparator());
        return r;
    }
}
```

- [ ] **Step 4: Run test to verify it passes**

Run: `dotnet test reference-engine.tests/ --filter ExactComparatorTests`
Expected: PASS (7 tests).

- [ ] **Step 5: Commit**

```bash
git add reference-engine/Abstractions/IComparator.cs reference-engine/Comparators/ reference-engine/Registries/ComparatorRegistry.cs reference-engine.tests/ExactComparatorTests.cs
git commit -m "feat(engine): IComparator, ExactComparator, ComparatorRegistry"
```

---

### Task 4: Reader abstraction + context + registry

**Files:**
- Create: `reference-engine/Abstractions/ReaderContext.cs`
- Create: `reference-engine/Abstractions/IPropertyReader.cs`
- Create: `reference-engine/Registries/ReaderRegistry.cs`
- Test: `reference-engine.tests/RegistryTests.cs`

**Interfaces:**
- Consumes: `TargetDescriptor` (Task 2).
- Produces:
  - `sealed record ReaderContext(string FilePath, string OfficeApp)`
  - `interface IPropertyReader { string Id { get; } JsonNode? Read(ReaderContext ctx, TargetDescriptor target); }`
  - `class ReaderRegistry` with `void Add(IPropertyReader)`, `IPropertyReader Get(string id)` (throws `KeyNotFoundException`), `bool Has(string id)`.

- [ ] **Step 1: Write the failing test**

`reference-engine.tests/RegistryTests.cs`:
```csharp
using System.Text.Json.Nodes;
using ReferenceEngine.Abstractions;
using ReferenceEngine.Model;
using ReferenceEngine.Registries;

namespace ReferenceEngine.Tests;

public class RegistryTests
{
    private sealed class FakeReader : IPropertyReader
    {
        public string Id => "fake.reader";
        public JsonNode? Read(ReaderContext ctx, TargetDescriptor target)
            => JsonValue.Create($"{ctx.OfficeApp}:{target.Selector}");
    }

    [Fact]
    public void Add_then_get_returns_reader()
    {
        var reg = new ReaderRegistry();
        reg.Add(new FakeReader());
        Assert.True(reg.Has("fake.reader"));
        var value = reg.Get("fake.reader")
            .Read(new ReaderContext("x.xlsx", "excel"), new TargetDescriptor("k", "sel"));
        Assert.Equal("excel:sel", value!.GetValue<string>());
    }

    [Fact]
    public void Get_unknown_throws()
        => Assert.Throws<KeyNotFoundException>(() => new ReaderRegistry().Get("nope"));
}
```

- [ ] **Step 2: Run test to verify it fails**

Run: `dotnet test reference-engine.tests/ --filter RegistryTests`
Expected: FAIL — `ReaderContext`, `IPropertyReader`, `ReaderRegistry` do not exist.

- [ ] **Step 3: Write the abstraction and registry**

`reference-engine/Abstractions/ReaderContext.cs`:
```csharp
namespace ReferenceEngine.Abstractions;

/// <summary>
/// What a reader needs to read a property. FilePath is the document on disk
/// (Open XML readers use it). COM-backed readers in grading-agent extend this
/// with a live-app handle in a later plan; the core stays COM-free.
/// </summary>
public sealed record ReaderContext(string FilePath, string OfficeApp);
```

`reference-engine/Abstractions/IPropertyReader.cs`:
```csharp
using System.Text.Json.Nodes;
using ReferenceEngine.Model;

namespace ReferenceEngine.Abstractions;

/// <summary>
/// Reads ONE normalized property of a target from a document. The same reader
/// is used at authoring time (original & answer) and grade time (candidate).
/// Returns null when the target/property is absent.
/// </summary>
public interface IPropertyReader
{
    string Id { get; }
    JsonNode? Read(ReaderContext ctx, TargetDescriptor target);
}
```

`reference-engine/Registries/ReaderRegistry.cs`:
```csharp
using ReferenceEngine.Abstractions;

namespace ReferenceEngine.Registries;

/// <summary>Maps reader id -> IPropertyReader.</summary>
public sealed class ReaderRegistry
{
    private readonly Dictionary<string, IPropertyReader> _map =
        new(StringComparer.OrdinalIgnoreCase);

    public void Add(IPropertyReader reader) => _map[reader.Id] = reader;

    public bool Has(string id) => _map.ContainsKey(id);

    public IPropertyReader Get(string id) => _map.TryGetValue(id, out var r)
        ? r
        : throw new KeyNotFoundException($"Unknown reader id: {id}");
}
```

- [ ] **Step 4: Run test to verify it passes**

Run: `dotnet test reference-engine.tests/ --filter RegistryTests`
Expected: PASS (2 tests).

- [ ] **Step 5: Commit**

```bash
git add reference-engine/Abstractions/ reference-engine/Registries/ReaderRegistry.cs reference-engine.tests/RegistryTests.cs
git commit -m "feat(engine): IPropertyReader, ReaderContext, ReaderRegistry"
```

---

### Task 5: Test fixture builder for .xlsx with defined names

**Files:**
- Create: `reference-engine.tests/WorkbookFixture.cs`
- Test: `reference-engine.tests/WorkbookFixtureTests.cs`
- Modify: `reference-engine.tests/ReferenceEngine.Tests.csproj` (add OpenXml package)

**Interfaces:**
- Consumes: `DocumentFormat.OpenXml` (transitively via the engine's package; add the package to the **test** project too so the builder compiles).
- Produces: `static class WorkbookFixture` with
  `string Build(string path, params (string name, string refersTo)[] definedNames)` — writes a minimal one-sheet workbook (Sheet1) with optional defined names, returns `path`; and
  `string BuildWithCell(string path, string cellRef, string value)` — one sheet, one inline-ish numeric cell, **no** defined names (used to simulate a change in a domain no reader covers).

- [ ] **Step 1: Add OpenXml to the test project**

Edit `reference-engine.tests/ReferenceEngine.Tests.csproj` — add inside the existing `<ItemGroup>` that holds package references:
```xml
    <PackageReference Include="DocumentFormat.OpenXml" Version="3.1.0" />
```

- [ ] **Step 2: Write the failing self-test**

`reference-engine.tests/WorkbookFixtureTests.cs`:
```csharp
using DocumentFormat.OpenXml.Packaging;

namespace ReferenceEngine.Tests;

public class WorkbookFixtureTests
{
    [Fact]
    public void Build_writes_a_readable_workbook_with_defined_name()
    {
        var path = Path.Combine(Path.GetTempPath(), $"wf_{Guid.NewGuid():N}.xlsx");
        try
        {
            WorkbookFixture.Build(path, ("SpringSales", "Sheet1!$G$9:$G$14"));
            using var doc = SpreadsheetDocument.Open(path, false);
            var names = doc.WorkbookPart!.Workbook.DefinedNames!;
            Assert.Single(names.ChildElements);
        }
        finally { File.Delete(path); }
    }
}
```

- [ ] **Step 3: Run test to verify it fails**

Run: `dotnet test reference-engine.tests/ --filter WorkbookFixtureTests`
Expected: FAIL — `WorkbookFixture` does not exist.

- [ ] **Step 4: Write the fixture builder**

`reference-engine.tests/WorkbookFixture.cs`:
```csharp
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace ReferenceEngine.Tests;

/// <summary>Builds tiny, hermetic .xlsx files for reader/authoring tests.</summary>
public static class WorkbookFixture
{
    public static string Build(string path, params (string name, string refersTo)[] definedNames)
    {
        using var doc = SpreadsheetDocument.Create(path, SpreadsheetDocumentType.Workbook);
        var wbPart = doc.AddWorkbookPart();
        wbPart.Workbook = new Workbook();

        var wsPart = wbPart.AddNewPart<WorksheetPart>();
        wsPart.Worksheet = new Worksheet(new SheetData());

        var sheets = wbPart.Workbook.AppendChild(new Sheets());
        sheets.Append(new Sheet { Id = wbPart.GetIdOfPart(wsPart), SheetId = 1U, Name = "Sheet1" });

        if (definedNames.Length > 0)
        {
            var dn = new DefinedNames();
            foreach (var (name, refersTo) in definedNames)
                dn.Append(new DefinedName(refersTo) { Name = name });
            // Schema order: DefinedNames must come after Sheets.
            wbPart.Workbook.InsertAfter(dn, sheets);
        }

        wbPart.Workbook.Save();
        return path;
    }

    public static string BuildWithCell(string path, string cellRef, string value)
    {
        using var doc = SpreadsheetDocument.Create(path, SpreadsheetDocumentType.Workbook);
        var wbPart = doc.AddWorkbookPart();
        wbPart.Workbook = new Workbook();

        var wsPart = wbPart.AddNewPart<WorksheetPart>();
        var sheetData = new SheetData();
        var row = new Row { RowIndex = 1U };
        row.Append(new Cell
        {
            CellReference = cellRef,
            DataType = CellValues.Number,
            CellValue = new CellValue(value),
        });
        sheetData.Append(row);
        wsPart.Worksheet = new Worksheet(sheetData);

        var sheets = wbPart.Workbook.AppendChild(new Sheets());
        sheets.Append(new Sheet { Id = wbPart.GetIdOfPart(wsPart), SheetId = 1U, Name = "Sheet1" });

        wbPart.Workbook.Save();
        return path;
    }
}
```

- [ ] **Step 5: Run test to verify it passes**

Run: `dotnet test reference-engine.tests/ --filter WorkbookFixtureTests`
Expected: PASS (1 test).

- [ ] **Step 6: Commit**

```bash
git add reference-engine.tests/WorkbookFixture.cs reference-engine.tests/WorkbookFixtureTests.cs reference-engine.tests/ReferenceEngine.Tests.csproj
git commit -m "test(engine): hermetic .xlsx fixture builder"
```

---

### Task 6: ExcelDefinedNamesReader (file-based, Open XML)

**Files:**
- Create: `reference-engine/Readers/Excel/ExcelDefinedNamesReader.cs`
- Test: `reference-engine.tests/ExcelDefinedNamesReaderTests.cs`

**Interfaces:**
- Consumes: `IPropertyReader`, `ReaderContext`, `TargetDescriptor`.
- Produces:
  - `class ExcelDefinedNamesReader : IPropertyReader` with `Id == "excel.range.name"`.
    `Read(ctx, target)` where `target.Kind == "defined_name"` and `target.Selector` is the name returns a `JsonValue` of the refers-to formula (without leading `=`), or `null` if absent.
  - `static IReadOnlyDictionary<string,string> ReadAll(string path)` — every defined name → refers-to. Used by the scanner (Task 7).

- [ ] **Step 1: Write the failing test**

`reference-engine.tests/ExcelDefinedNamesReaderTests.cs`:
```csharp
using ReferenceEngine.Abstractions;
using ReferenceEngine.Model;
using ReferenceEngine.Readers.Excel;

namespace ReferenceEngine.Tests;

public class ExcelDefinedNamesReaderTests
{
    private static string Temp() => Path.Combine(Path.GetTempPath(), $"dn_{Guid.NewGuid():N}.xlsx");

    [Fact]
    public void Reads_refers_to_for_a_named_range()
    {
        var path = Temp();
        try
        {
            WorkbookFixture.Build(path, ("SpringSales", "Sheet1!$G$9:$G$14"));
            var reader = new ExcelDefinedNamesReader();
            var value = reader.Read(
                new ReaderContext(path, "excel"),
                new TargetDescriptor("defined_name", "SpringSales"));
            Assert.Equal("Sheet1!$G$9:$G$14", value!.GetValue<string>());
        }
        finally { File.Delete(path); }
    }

    [Fact]
    public void Returns_null_when_name_absent()
    {
        var path = Temp();
        try
        {
            WorkbookFixture.Build(path); // no names
            var reader = new ExcelDefinedNamesReader();
            var value = reader.Read(
                new ReaderContext(path, "excel"),
                new TargetDescriptor("defined_name", "Missing"));
            Assert.Null(value);
        }
        finally { File.Delete(path); }
    }

    [Fact]
    public void ReadAll_returns_every_name()
    {
        var path = Temp();
        try
        {
            WorkbookFixture.Build(path, ("A", "Sheet1!$A$1"), ("B", "Sheet1!$B$2"));
            var all = ExcelDefinedNamesReader.ReadAll(path);
            Assert.Equal(2, all.Count);
            Assert.Equal("Sheet1!$B$2", all["B"]);
        }
        finally { File.Delete(path); }
    }
}
```

- [ ] **Step 2: Run test to verify it fails**

Run: `dotnet test reference-engine.tests/ --filter ExcelDefinedNamesReaderTests`
Expected: FAIL — `ExcelDefinedNamesReader` does not exist.

- [ ] **Step 3: Write the reader**

`reference-engine/Readers/Excel/ExcelDefinedNamesReader.cs`:
```csharp
using System.Text.Json.Nodes;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using ReferenceEngine.Abstractions;
using ReferenceEngine.Model;

namespace ReferenceEngine.Readers.Excel;

/// <summary>
/// [XML] Reads workbook defined names. Target: { Kind="defined_name",
/// Selector=&lt;name&gt; } -> the refers-to formula (leading '=' stripped), or
/// null if absent. File-based: runs identically at authoring and grade time.
/// </summary>
public sealed class ExcelDefinedNamesReader : IPropertyReader
{
    public string Id => "excel.range.name";

    public JsonNode? Read(ReaderContext ctx, TargetDescriptor target)
    {
        if (target.Selector is null) return null;
        var all = ReadAll(ctx.FilePath);
        return all.TryGetValue(target.Selector, out var refersTo)
            ? JsonValue.Create(refersTo)
            : null;
    }

    public static IReadOnlyDictionary<string, string> ReadAll(string path)
    {
        var result = new Dictionary<string, string>(StringComparer.Ordinal);
        using var doc = SpreadsheetDocument.Open(path, false);
        var defined = doc.WorkbookPart?.Workbook?.DefinedNames;
        if (defined is null) return result;

        foreach (var dn in defined.Elements<DefinedName>())
        {
            var name = dn.Name?.Value;
            if (string.IsNullOrEmpty(name)) continue;
            result[name] = dn.Text.TrimStart('='); // inner text is the refers-to formula
        }
        return result;
    }
}
```

- [ ] **Step 4: Run test to verify it passes**

Run: `dotnet test reference-engine.tests/ --filter ExcelDefinedNamesReaderTests`
Expected: PASS (3 tests).

- [ ] **Step 5: Commit**

```bash
git add reference-engine/Readers/ reference-engine.tests/ExcelDefinedNamesReaderTests.cs
git commit -m "feat(engine): ExcelDefinedNamesReader (excel.range.name, file-based)"
```

---

### Task 7: Change scanner + scanner registry

**Files:**
- Create: `reference-engine/Abstractions/IChangeScanner.cs`
- Create: `reference-engine/Authoring/DefinedNamesScanner.cs`
- Create: `reference-engine/Registries/ScannerRegistry.cs`
- Test: `reference-engine.tests/DefinedNamesScannerTests.cs`

**Interfaces:**
- Consumes: `ExcelDefinedNamesReader.ReadAll` (Task 6), `GradingRule`, `TargetDescriptor`.
- Produces:
  - `interface IChangeScanner { IEnumerable<GradingRule> Scan(string originalPath, string answerPath, string officeApp, string questionId); }`
  - `class DefinedNamesScanner : IChangeScanner` — emits one `GradingRule` (reader `excel.range.name`, comparator `exact`, policy `auto`) per name **added or changed** in answer vs original.
  - `class ScannerRegistry` with `void Add(IChangeScanner)` and `IReadOnlyList<IChangeScanner> All { get; }`; static `ScannerRegistry.Default()` pre-loaded with `DefinedNamesScanner`.

- [ ] **Step 1: Write the failing test**

`reference-engine.tests/DefinedNamesScannerTests.cs`:
```csharp
using ReferenceEngine.Authoring;

namespace ReferenceEngine.Tests;

public class DefinedNamesScannerTests
{
    private static string Temp() => Path.Combine(Path.GetTempPath(), $"sc_{Guid.NewGuid():N}.xlsx");

    [Fact]
    public void Emits_rule_for_added_name()
    {
        var orig = Temp(); var ans = Temp();
        try
        {
            WorkbookFixture.Build(orig); // no names
            WorkbookFixture.Build(ans, ("SpringSales", "Sheet1!$G$9:$G$14"));

            var rules = new DefinedNamesScanner().Scan(orig, ans, "excel", "q1").ToList();

            Assert.Single(rules);
            var rule = rules[0];
            Assert.Equal("excel.range.name", rule.ReaderId);
            Assert.Equal("exact", rule.ComparatorId);
            Assert.Equal("auto", rule.Policy);
            Assert.Equal("defined_name", rule.Target.Kind);
            Assert.Equal("SpringSales", rule.Target.Selector);
            Assert.Equal("Sheet1!$G$9:$G$14", rule.Expected!.GetValue<string>());
            Assert.Equal("q1", rule.QuestionId);
        }
        finally { File.Delete(orig); File.Delete(ans); }
    }

    [Fact]
    public void Emits_nothing_when_names_unchanged()
    {
        var orig = Temp(); var ans = Temp();
        try
        {
            WorkbookFixture.Build(orig, ("A", "Sheet1!$A$1"));
            WorkbookFixture.Build(ans, ("A", "Sheet1!$A$1"));
            Assert.Empty(new DefinedNamesScanner().Scan(orig, ans, "excel", "q1"));
        }
        finally { File.Delete(orig); File.Delete(ans); }
    }
}
```

- [ ] **Step 2: Run test to verify it fails**

Run: `dotnet test reference-engine.tests/ --filter DefinedNamesScannerTests`
Expected: FAIL — `IChangeScanner`, `DefinedNamesScanner` do not exist.

- [ ] **Step 3: Write the scanner abstraction, scanner, and registry**

`reference-engine/Abstractions/IChangeScanner.cs`:
```csharp
using ReferenceEngine.Model;

namespace ReferenceEngine.Abstractions;

/// <summary>
/// Diffs one property domain between original and answer, emitting a candidate
/// GradingRule per detected change. The authoring-time counterpart of a reader.
/// </summary>
public interface IChangeScanner
{
    IEnumerable<GradingRule> Scan(string originalPath, string answerPath, string officeApp, string questionId);
}
```

`reference-engine/Authoring/DefinedNamesScanner.cs`:
```csharp
using System.Text.Json.Nodes;
using ReferenceEngine.Abstractions;
using ReferenceEngine.Model;
using ReferenceEngine.Readers.Excel;

namespace ReferenceEngine.Authoring;

/// <summary>Detects defined names added or changed in answer vs original.</summary>
public sealed class DefinedNamesScanner : IChangeScanner
{
    public IEnumerable<GradingRule> Scan(string originalPath, string answerPath, string officeApp, string questionId)
    {
        if (officeApp != "excel") yield break;

        var before = ExcelDefinedNamesReader.ReadAll(originalPath);
        var after = ExcelDefinedNamesReader.ReadAll(answerPath);

        foreach (var (name, refersTo) in after)
        {
            var changed = !before.TryGetValue(name, out var old) || old != refersTo;
            if (!changed) continue;

            yield return new GradingRule
            {
                QuestionId = questionId,
                OfficeApp = "excel",
                Target = new TargetDescriptor("defined_name", name),
                ReaderId = "excel.range.name",
                Expected = JsonValue.Create(refersTo),
                ComparatorId = "exact",
                Policy = "auto",
            };
        }
    }
}
```

`reference-engine/Registries/ScannerRegistry.cs`:
```csharp
using ReferenceEngine.Abstractions;
using ReferenceEngine.Authoring;

namespace ReferenceEngine.Registries;

/// <summary>Holds the change scanners run by AuthoringService.DeriveRules.</summary>
public sealed class ScannerRegistry
{
    private readonly List<IChangeScanner> _scanners = new();

    public void Add(IChangeScanner scanner) => _scanners.Add(scanner);

    public IReadOnlyList<IChangeScanner> All => _scanners;

    public static ScannerRegistry Default()
    {
        var r = new ScannerRegistry();
        r.Add(new DefinedNamesScanner());
        return r;
    }
}
```

- [ ] **Step 4: Run test to verify it passes**

Run: `dotnet test reference-engine.tests/ --filter DefinedNamesScannerTests`
Expected: PASS (2 tests).

- [ ] **Step 5: Commit**

```bash
git add reference-engine/Abstractions/IChangeScanner.cs reference-engine/Authoring/DefinedNamesScanner.cs reference-engine/Registries/ScannerRegistry.cs reference-engine.tests/DefinedNamesScannerTests.cs
git commit -m "feat(engine): IChangeScanner, DefinedNamesScanner, ScannerRegistry"
```

---

### Task 8: AuthoringService.DeriveRules + confidence gate

**Files:**
- Create: `reference-engine/Authoring/ContentDiffProbe.cs`
- Create: `reference-engine/Authoring/AuthoringService.cs`
- Test: `reference-engine.tests/AuthoringServiceTests.cs`

**Interfaces:**
- Consumes: `ScannerRegistry` (Task 7), `DeriveResult`/`AuthoringStatus` (Task 2), `WorkbookFixture.BuildWithCell` (Task 5).
- Produces:
  - `static class ContentDiffProbe { static bool AnyContentDifference(string a, string b); }` — true if the workbook/worksheet XML parts differ (used only to distinguish NEEDS_REVIEW from NEEDS_READER).
  - `class AuthoringService(ScannerRegistry scanners)` with `DeriveResult DeriveRules(string originalPath, string answerPath, string officeApp, string questionId)`.

**Confidence gate (spec §5.1):**
- ≥1 candidate rule → `Status = OK`, return the rules.
- 0 candidate rules **and** content differs → `NEEDS_READER` ("files differ but no registered reader detected the change").
- 0 candidate rules **and** content identical → `NEEDS_REVIEW` ("no detectable change — re-save the answer").

- [ ] **Step 1: Write the failing test**

`reference-engine.tests/AuthoringServiceTests.cs`:
```csharp
using ReferenceEngine.Authoring;
using ReferenceEngine.Model;
using ReferenceEngine.Registries;

namespace ReferenceEngine.Tests;

public class AuthoringServiceTests
{
    private static string Temp() => Path.Combine(Path.GetTempPath(), $"au_{Guid.NewGuid():N}.xlsx");
    private static AuthoringService Service() => new(ScannerRegistry.Default());

    [Fact]
    public void One_clean_change_yields_OK_with_rule()
    {
        var orig = Temp(); var ans = Temp();
        try
        {
            WorkbookFixture.Build(orig);
            WorkbookFixture.Build(ans, ("SpringSales", "Sheet1!$G$9:$G$14"));

            var result = Service().DeriveRules(orig, ans, "excel", "q1");

            Assert.Equal(AuthoringStatus.OK, result.Status);
            Assert.Single(result.Rules);
        }
        finally { File.Delete(orig); File.Delete(ans); }
    }

    [Fact]
    public void No_change_yields_NEEDS_REVIEW()
    {
        var orig = Temp(); var ans = Temp();
        try
        {
            WorkbookFixture.Build(orig, ("A", "Sheet1!$A$1"));
            WorkbookFixture.Build(ans, ("A", "Sheet1!$A$1"));

            var result = Service().DeriveRules(orig, ans, "excel", "q1");

            Assert.Equal(AuthoringStatus.NEEDS_REVIEW, result.Status);
            Assert.Empty(result.Rules);
        }
        finally { File.Delete(orig); File.Delete(ans); }
    }

    [Fact]
    public void Change_no_reader_covers_yields_NEEDS_READER()
    {
        var orig = Temp(); var ans = Temp();
        try
        {
            // The change is a cell value — no registered scanner covers it.
            WorkbookFixture.BuildWithCell(orig, "A1", "100");
            WorkbookFixture.BuildWithCell(ans, "A1", "200");

            var result = Service().DeriveRules(orig, ans, "excel", "q1");

            Assert.Equal(AuthoringStatus.NEEDS_READER, result.Status);
            Assert.Empty(result.Rules);
        }
        finally { File.Delete(orig); File.Delete(ans); }
    }
}
```

- [ ] **Step 2: Run test to verify it fails**

Run: `dotnet test reference-engine.tests/ --filter AuthoringServiceTests`
Expected: FAIL — `AuthoringService`, `ContentDiffProbe` do not exist.

- [ ] **Step 3: Write the probe and service**

`reference-engine/Authoring/ContentDiffProbe.cs`:
```csharp
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;

namespace ReferenceEngine.Authoring;

/// <summary>
/// Cheap "did the meaningful content change at all?" check, used ONLY to tell
/// NEEDS_REVIEW (identical) from NEEDS_READER (differs but unscanned). Hashes the
/// workbook + worksheet parts, ignoring volatile metadata (timestamps, docProps).
/// </summary>
public static class ContentDiffProbe
{
    public static bool AnyContentDifference(string a, string b)
        => ContentSignature(a) != ContentSignature(b);

    private static string ContentSignature(string path)
    {
        using var zip = ZipFile.OpenRead(path);
        var sb = new StringBuilder();
        var parts = zip.Entries
            .Where(e => e.FullName == "xl/workbook.xml"
                        || e.FullName.StartsWith("xl/worksheets/", StringComparison.Ordinal))
            .OrderBy(e => e.FullName, StringComparer.Ordinal);

        foreach (var e in parts)
        {
            using var s = e.Open();
            using var ms = new MemoryStream();
            s.CopyTo(ms);
            sb.Append(e.FullName).Append(':')
              .Append(Convert.ToBase64String(SHA256.HashData(ms.ToArray())))
              .Append('\n');
        }
        return sb.ToString();
    }
}
```

`reference-engine/Authoring/AuthoringService.cs`:
```csharp
using ReferenceEngine.Model;
using ReferenceEngine.Registries;

namespace ReferenceEngine.Authoring;

/// <summary>
/// Derives grading rules from an (original, answer) pair by running every
/// registered change scanner, then applies the confidence gate. This is the only
/// feedback to the admin — a bad answer key or an unsupported type surfaces here,
/// never as a silent mis-grade at submit time.
/// </summary>
public sealed class AuthoringService
{
    private readonly ScannerRegistry _scanners;

    public AuthoringService(ScannerRegistry scanners) => _scanners = scanners;

    public DeriveResult DeriveRules(string originalPath, string answerPath, string officeApp, string questionId)
    {
        var rules = new List<GradingRule>();
        foreach (var scanner in _scanners.All)
            rules.AddRange(scanner.Scan(originalPath, answerPath, officeApp, questionId));

        if (rules.Count > 0)
            return new DeriveResult(rules, AuthoringStatus.OK);

        if (ContentDiffProbe.AnyContentDifference(originalPath, answerPath))
            return new DeriveResult(rules, AuthoringStatus.NEEDS_READER,
                "files differ but no registered reader detected the change");

        return new DeriveResult(rules, AuthoringStatus.NEEDS_REVIEW,
            "no detectable change — re-save the answer file");
    }
}
```

- [ ] **Step 4: Run test to verify it passes**

Run: `dotnet test reference-engine.tests/ --filter AuthoringServiceTests`
Expected: PASS (3 tests).

- [ ] **Step 5: Commit**

```bash
git add reference-engine/Authoring/ContentDiffProbe.cs reference-engine/Authoring/AuthoringService.cs reference-engine.tests/AuthoringServiceTests.cs
git commit -m "feat(engine): AuthoringService.DeriveRules with OK/NEEDS_REVIEW/NEEDS_READER gate"
```

---

### Task 9: GradingService.Grade

**Files:**
- Create: `reference-engine/Grading/GradingService.cs`
- Test: `reference-engine.tests/GradingServiceTests.cs`

**Interfaces:**
- Consumes: `ReaderRegistry`, `ComparatorRegistry`, `GradingRule`, `ReaderContext`.
- Produces:
  - `sealed record GradeOutcome(string QuestionId, bool Passed, string? Detail)`
  - `class GradingService(ReaderRegistry readers, ComparatorRegistry comparators)` with
    `GradeOutcome Grade(GradingRule rule, string candidatePath)`:
    - `policy == "auto_pass"` → Passed=true, Detail="auto_pass (not checked)".
    - `policy == "produced_file"` or `"app_capture"` → out of scope here → Passed=false, Detail="policy '<p>' not handled by core grader" (handled in a later plan).
    - else read candidate via `readers.Get(rule.ReaderId)`, compare with `comparators.Get(rule.ComparatorId)`.
  - A reader/comparator exception fails only this rule (Detail carries the message); it never throws out of `Grade`.

- [ ] **Step 1: Write the failing test**

`reference-engine.tests/GradingServiceTests.cs`:
```csharp
using System.Text.Json.Nodes;
using ReferenceEngine.Comparators;
using ReferenceEngine.Grading;
using ReferenceEngine.Model;
using ReferenceEngine.Readers.Excel;
using ReferenceEngine.Registries;

namespace ReferenceEngine.Tests;

public class GradingServiceTests
{
    private static string Temp() => Path.Combine(Path.GetTempPath(), $"gr_{Guid.NewGuid():N}.xlsx");

    private static GradingService Service()
    {
        var readers = new ReaderRegistry();
        readers.Add(new ExcelDefinedNamesReader());
        return new GradingService(readers, ComparatorRegistry.Default());
    }

    private static GradingRule Rule(string policy = "auto") => new()
    {
        QuestionId = "q1",
        OfficeApp = "excel",
        Target = new TargetDescriptor("defined_name", "SpringSales"),
        ReaderId = "excel.range.name",
        Expected = JsonValue.Create("Sheet1!$G$9:$G$14"),
        ComparatorId = "exact",
        Policy = policy,
    };

    [Fact]
    public void Passes_when_candidate_matches_expected()
    {
        var path = Temp();
        try
        {
            WorkbookFixture.Build(path, ("SpringSales", "Sheet1!$G$9:$G$14"));
            var outcome = Service().Grade(Rule(), path);
            Assert.True(outcome.Passed);
        }
        finally { File.Delete(path); }
    }

    [Fact]
    public void Fails_when_candidate_differs()
    {
        var path = Temp();
        try
        {
            WorkbookFixture.Build(path, ("SpringSales", "Sheet1!$A$1"));
            var outcome = Service().Grade(Rule(), path);
            Assert.False(outcome.Passed);
        }
        finally { File.Delete(path); }
    }

    [Fact]
    public void Fails_when_name_absent()
    {
        var path = Temp();
        try
        {
            WorkbookFixture.Build(path); // no names
            var outcome = Service().Grade(Rule(), path);
            Assert.False(outcome.Passed);
        }
        finally { File.Delete(path); }
    }

    [Fact]
    public void Auto_pass_policy_always_passes()
    {
        var path = Temp();
        try
        {
            WorkbookFixture.Build(path); // name absent, but policy is auto_pass
            var outcome = Service().Grade(Rule("auto_pass"), path);
            Assert.True(outcome.Passed);
            Assert.Contains("auto_pass", outcome.Detail);
        }
        finally { File.Delete(path); }
    }
}
```

- [ ] **Step 2: Run test to verify it fails**

Run: `dotnet test reference-engine.tests/ --filter GradingServiceTests`
Expected: FAIL — `GradingService`, `GradeOutcome` do not exist.

- [ ] **Step 3: Write the grading service**

`reference-engine/Grading/GradingService.cs`:
```csharp
using ReferenceEngine.Abstractions;
using ReferenceEngine.Model;
using ReferenceEngine.Registries;

namespace ReferenceEngine.Grading;

public sealed record GradeOutcome(string QuestionId, bool Passed, string? Detail);

/// <summary>
/// Grades one rule against a candidate file. Fully automatic: reads only the
/// candidate (expected was computed at authoring). A reader/comparator throwing
/// fails only this rule — never the run (mirrors grading-agent's SafeCheck).
/// </summary>
public sealed class GradingService
{
    private readonly ReaderRegistry _readers;
    private readonly ComparatorRegistry _comparators;

    public GradingService(ReaderRegistry readers, ComparatorRegistry comparators)
    {
        _readers = readers;
        _comparators = comparators;
    }

    public GradeOutcome Grade(GradingRule rule, string candidatePath)
    {
        if (rule.Policy == "auto_pass")
            return new GradeOutcome(rule.QuestionId, true, "auto_pass (not checked)");

        if (rule.Policy is "produced_file" or "app_capture")
            return new GradeOutcome(rule.QuestionId, false,
                $"policy '{rule.Policy}' not handled by core grader");

        try
        {
            var reader = _readers.Get(rule.ReaderId);
            var actual = reader.Read(new ReaderContext(candidatePath, rule.OfficeApp), rule.Target);
            var comparator = _comparators.Get(rule.ComparatorId);
            var passed = comparator.Equal(rule.Expected, actual);
            return new GradeOutcome(rule.QuestionId, passed,
                passed ? null : $"expected {rule.Expected?.ToJsonString() ?? "null"}, got {actual?.ToJsonString() ?? "null"}");
        }
        catch (Exception ex)
        {
            return new GradeOutcome(rule.QuestionId, false, $"reader/comparator error: {ex.Message}");
        }
    }
}
```

- [ ] **Step 4: Run test to verify it passes**

Run: `dotnet test reference-engine.tests/ --filter GradingServiceTests`
Expected: PASS (4 tests).

- [ ] **Step 5: Commit**

```bash
git add reference-engine/Grading/GradingService.cs reference-engine.tests/GradingServiceTests.cs
git commit -m "feat(engine): GradingService.Grade (auto + auto_pass)"
```

---

### Task 10: End-to-end authoring → grading

**Files:**
- Test: `reference-engine.tests/EndToEndTests.cs`

**Interfaces:**
- Consumes: `AuthoringService`, `GradingService`, `ScannerRegistry`, `ReaderRegistry`, `ComparatorRegistry`, `ExcelDefinedNamesReader`, `WorkbookFixture`.
- Produces: nothing new — this task only proves the whole loop and locks the contract.

- [ ] **Step 1: Write the failing test**

`reference-engine.tests/EndToEndTests.cs`:
```csharp
using ReferenceEngine.Authoring;
using ReferenceEngine.Grading;
using ReferenceEngine.Model;
using ReferenceEngine.Readers.Excel;
using ReferenceEngine.Registries;

namespace ReferenceEngine.Tests;

public class EndToEndTests
{
    private static string Temp() => Path.Combine(Path.GetTempPath(), $"e2e_{Guid.NewGuid():N}.xlsx");

    [Fact]
    public void Authoring_then_grading_passes_correct_and_fails_incorrect_candidate()
    {
        var orig = Temp();
        var answer = Temp();
        var goodCandidate = Temp();
        var badCandidate = Temp();
        try
        {
            // Authoring: admin opens original, names a range, saves answer.
            WorkbookFixture.Build(orig);
            WorkbookFixture.Build(answer, ("SpringSales", "Sheet1!$G$9:$G$14"));

            var authoring = new AuthoringService(ScannerRegistry.Default());
            var derived = authoring.DeriveRules(orig, answer, "excel", "q1");

            Assert.Equal(AuthoringStatus.OK, derived.Status);
            var rule = Assert.Single(derived.Rules);

            // Grading: reuse the same reader to grade candidates.
            var readers = new ReaderRegistry();
            readers.Add(new ExcelDefinedNamesReader());
            var grader = new GradingService(readers, ComparatorRegistry.Default());

            // Correct candidate = the answer's named range.
            WorkbookFixture.Build(goodCandidate, ("SpringSales", "Sheet1!$G$9:$G$14"));
            Assert.True(grader.Grade(rule, goodCandidate).Passed);

            // Incorrect candidate = original, unchanged (no such name).
            WorkbookFixture.Build(badCandidate);
            Assert.False(grader.Grade(rule, badCandidate).Passed);
        }
        finally
        {
            foreach (var p in new[] { orig, answer, goodCandidate, badCandidate })
                File.Delete(p);
        }
    }
}
```

- [ ] **Step 2: Run test to verify it fails, then passes**

Run: `dotnet test reference-engine.tests/ --filter EndToEndTests`
Expected: With all prior tasks done, this should PASS on first run (it composes existing, tested units). If it FAILS, the failure localizes the contract break — fix the offending unit, not this test.

- [ ] **Step 3: Run the full suite**

Run: `dotnet test reference-engine.tests/ReferenceEngine.Tests.csproj`
Expected: PASS — all tests across Tasks 1–10 green.

- [ ] **Step 4: Commit**

```bash
git add reference-engine.tests/EndToEndTests.cs
git commit -m "test(engine): end-to-end authoring->grading vertical slice (excel.range.name)"
```

---

## Future Plans (out of scope here — one plan each)

These reuse this skeleton; each is independently testable software:

1. **COM reader bridge + migrate the first COM checker.** Extend `ReaderContext` with a live-app handle in `grading-agent`; wrap `ComHelper.GetActive()`; migrate one existing checker (e.g. `excel_named_range` → already file-based here; pick a volatile one like `excel_filter`) into an `IPropertyReader` + `IComparator`, proving COM-backed readers plug into the same registries. Establish the migration-parity test (old checker vs new reader on the same data).
2. **Reader backlog — Excel** (`property-coverage-synthesis.md` §5): number_format detector + reader, conditional_format, cell.style, hyperlink, note, pivot, scenario, protection (password-hash comparator), print margins/breaks, vba.module.
3. **Reader backlog — Word** (§4): style.definition, field, theme sets, index, content_control, protection, default_font, hyphenation, comment, footnote, watermark, section, mail_merge, vba.module.
4. **Reader backlog — PPT** (§6): section, theme, slide_size, footer, handout/notes master, shape fill/line, crop, picture style/artistic/alt-text, table, model3d, zoom, comment, media trim/audio, slideshow.
5. **Produced-file & resource provisioning** (§3): the `produced_file` policy grader + per-session writable `Documents/` tree; desktop-app capture of the output folder.
6. **App-state capture (optional v2)** for the §2 runtime residual (print copies, AutoRecover, Trust Center) if the client wants them graded instead of `auto_pass`.
7. **Authoring/grading wiring into the pipeline**: replace/augment `diff-engine` authoring with `AuthoringService`; have `grading-agent` load `GradingRule`s and call `GradingService`; admin UI surfaces the `NEEDS_REVIEW`/`NEEDS_READER` status.
   - **Known risk to fix here:** `ContentDiffProbe` currently hashes raw `workbook.xml`/worksheet bytes. Real Office saves inject volatile attributes (`fileVersion rupBuild/lastEdited`, `calcId`, rsids), so against real answer files the probe will over-report and emit spurious `NEEDS_READER`. Before the probe runs on real files, normalize/whitelist those attributes (strip volatile attrs prior to hashing). Symptom if skipped: the `No_change → NEEDS_REVIEW` behavior flakes to `NEEDS_READER` on real documents.
