using System.Text;
using DocxPrint;
using Xunit;

namespace DocxPrint.Tests;

public class SetSchemeStoreTests : IDisposable
{
    private readonly string _dir = Path.Combine(Path.GetTempPath(), "docxprint-scheme-" + Guid.NewGuid().ToString("N"));

    public SetSchemeStoreTests() => Directory.CreateDirectory(_dir);

    public void Dispose()
    {
        try { Directory.Delete(_dir, recursive: true); } catch { }
    }

    private static SetScheme Sample(string name = "签证/资料:成套") => new(
        name,
        SetBatchGrouping.PerSubfolder,
        2,
        new[]
        {
            new SetSlotRule("现场签证申请单", SetSlotKind.Word, "*DQ-*", "*变更*", SetSlotMultiMatch.Confirm, true, ""),
            new SetSlotRule("工程联络单", SetSlotKind.Pdf, "*", "", SetSlotMultiMatch.Confirm, false, ""),
            new SetSlotRule("签证预算", SetSlotKind.Spreadsheet, "*", "", SetSlotMultiMatch.Confirm, true, "1"),
        });

    [Fact]
    public void ExportImport_RoundTripPreservesRulesAndChinese()
    {
        var store = new SetSchemeStore(Path.Combine(_dir, "library.json"));
        var file = Path.Combine(_dir, "out.set-scheme.json");
        store.Export(Sample(), file);

        var text = File.ReadAllText(file, Encoding.UTF8);
        Assert.Contains("\"kind\": \"docxprint.set-scheme\"", text);
        Assert.Contains("\"schemaVersion\": 1", text);
        Assert.Contains("现场签证申请单", text);
        Assert.DoesNotContain("\"path\"", text);
        Assert.DoesNotContain(":\\\\", text);

        var imported = store.Import(file);
        Assert.Equal(Sample().Name, imported.Name);
        Assert.Equal(Sample().Grouping, imported.Grouping);
        Assert.Equal(Sample().DefaultCopies, imported.DefaultCopies);
        Assert.Equal(Sample().Slots, imported.Slots);
        Assert.Equal(2, imported.DefaultCopies);
        Assert.Equal(3, imported.Slots.Count);
        Assert.Equal("1", imported.Slots[2].Range);
        Assert.Equal(SetSlotMultiMatch.Confirm, imported.Slots[0].MultiMatch);
    }

    [Fact]
    public void Import_InvalidFiles_RejectWithClearErrorAndDoNotTouchLibrary()
    {
        var store = new SetSchemeStore(Path.Combine(_dir, "library.json"));
        var file = Path.Combine(_dir, "bad.set-scheme.json");

        File.WriteAllText(file, "{ not json", Encoding.UTF8);
        var ex = Assert.Throws<SetSchemeStoreException>(() => store.Import(file));
        Assert.Contains("JSON", ex.Message);

        File.WriteAllText(file, "{\"kind\":\"other\",\"schemaVersion\":1,\"scheme\":null}", Encoding.UTF8);
        Assert.Contains("类型标识", Assert.Throws<SetSchemeStoreException>(() => store.Import(file)).Message);

        File.WriteAllText(file, "{\"kind\":\"docxprint.set-scheme\",\"schemaVersion\":2,\"scheme\":{}}", Encoding.UTF8);
        Assert.Contains("更新版本", Assert.Throws<SetSchemeStoreException>(() => store.Import(file)).Message);

        File.WriteAllText(file, "{\"kind\":\"docxprint.set-scheme\",\"schemaVersion\":0,\"scheme\":{}}", Encoding.UTF8);
        Assert.Contains("版本", Assert.Throws<SetSchemeStoreException>(() => store.Import(file)).Message);

        File.WriteAllText(file, "{\"kind\":\"docxprint.set-scheme\",\"schemaVersion\":1,\"scheme\":null}", Encoding.UTF8);
        Assert.Contains("没有方案内容", Assert.Throws<SetSchemeStoreException>(() => store.Import(file)).Message);

        File.WriteAllText(file, "{\"kind\":\"docxprint.set-scheme\",\"schemaVersion\":1,\"scheme\":{\"name\":\"x\",\"grouping\":\"perSubfolder\",\"defaultCopies\":1,\"slots\":[]}}", Encoding.UTF8);
        Assert.Contains("至少", Assert.Throws<SetSchemeStoreException>(() => store.Import(file)).Message);

        File.WriteAllText(file, "{\"kind\":\"docxprint.set-scheme\",\"schemaVersion\":1,\"scheme\":{\"name\":\"x\",\"grouping\":\"bogus\",\"defaultCopies\":1,\"slots\":[{\"role\":\"a\",\"kind\":\"word\",\"includePattern\":\"\",\"excludePattern\":\"\",\"multiMatch\":\"confirm\",\"required\":true,\"range\":\"\"}]}}", Encoding.UTF8);
        Assert.Throws<SetSchemeStoreException>(() => store.Import(file));

        Assert.Throws<SetSchemeStoreException>(() => store.Import(Path.Combine(_dir, "missing.json")));
        File.WriteAllBytes(file, new byte[SetSchemeStore.MaxImportBytes + 1]);
        Assert.Contains("过大", Assert.Throws<SetSchemeStoreException>(() => store.Import(file)).Message);
        Assert.False(File.Exists(store.LibraryPath));
    }

    [Fact]
    public void Export_InvalidScheme_RejectsAndDoesNotCreateFile()
    {
        var store = new SetSchemeStore(Path.Combine(_dir, "library.json"));
        var file = Path.Combine(_dir, "x.set-scheme.json");
        var bad = Sample() with { DefaultCopies = 0 };
        Assert.Throws<SetSchemeStoreException>(() => store.Export(bad, file));
        Assert.False(File.Exists(file));
    }

    [Fact]
    public void Library_MissingFileIsEmptyWithoutWarning_SaveLoadRoundTrip()
    {
        var store = new SetSchemeStore(Path.Combine(_dir, "nested", "set-schemes.json"));
        var first = store.LoadLibrary();
        Assert.Empty(first.Schemes);
        Assert.Null(first.Warning);

        var a = Sample("方案A");
        var b = new SetScheme("方案B", SetBatchGrouping.SingleFolder, 1, new[]
        {
            new SetSlotRule("任意", SetSlotKind.Any, "*.pdf", "", SetSlotMultiMatch.All, false, "2-4"),
        });
        store.SaveLibrary(new[] { a, b });
        var second = store.LoadLibrary();
        Assert.Null(second.Warning);
        Assert.Equal(2, second.Schemes.Count);
        Assert.Equal(a.Name, second.Schemes[0].Name);
        Assert.Equal(a.Slots, second.Schemes[0].Slots);
        Assert.Equal(b.Name, second.Schemes[1].Name);
        Assert.Equal(b.Grouping, second.Schemes[1].Grouping);
        Assert.Equal(b.Slots, second.Schemes[1].Slots);
        Assert.Empty(Directory.GetFiles(Path.GetDirectoryName(store.LibraryPath)!, "*.tmp-*"));
    }

    [Fact]
    public void Library_CorruptFile_ReportsWarningKeepsOriginal_AndBacksUpBeforeNextSave()
    {
        var path = Path.Combine(_dir, "set-schemes.json");
        var original = "{ broken";
        File.WriteAllText(path, original, Encoding.UTF8);
        var store = new SetSchemeStore(path);
        var loaded = store.LoadLibrary();
        Assert.Empty(loaded.Schemes);
        Assert.NotNull(loaded.Warning);
        Assert.Contains("损坏", loaded.Warning);
        Assert.Equal(original, File.ReadAllText(path, Encoding.UTF8));

        store.SaveLibrary(new[] { Sample("新方案") });
        Assert.Single(store.LoadLibrary().Schemes);
        var backups = Directory.GetFiles(_dir, "set-schemes.json.corrupt-*.bak");
        var backup = Assert.Single(backups);
        Assert.Equal(original, File.ReadAllText(backup, Encoding.UTF8));
    }

    [Fact]
    public void Library_SkipsInvalidAndDuplicateEntries_WithWarning()
    {
        var path = Path.Combine(_dir, "set-schemes.json");
        File.WriteAllText(path, """
            {
              "kind": "docxprint.set-schemes",
              "schemaVersion": 1,
              "schemes": [
                { "name": "好方案", "grouping": "perSubfolder", "defaultCopies": 2, "slots": [
                  { "role": "Word", "kind": "word", "includePattern": "", "excludePattern": "", "multiMatch": "confirm", "required": false, "range": "" } ] },
                { "name": "坏方案", "grouping": "perSubfolder", "defaultCopies": 0, "slots": [] },
                { "name": "好方案", "grouping": "singleFolder", "defaultCopies": 1, "slots": [
                  { "role": "Word", "kind": "word", "includePattern": "", "excludePattern": "", "multiMatch": "confirm", "required": false, "range": "" } ] }
              ]
            }
            """, Encoding.UTF8);
        var result = new SetSchemeStore(path).LoadLibrary();
        var only = Assert.Single(result.Schemes);
        Assert.Equal("好方案", only.Name);
        Assert.NotNull(result.Warning);
        Assert.Contains("2 条", result.Warning);
    }

    [Fact]
    public void Library_FutureVersionOrWrongKind_ReturnsWarningAndNoSchemes()
    {
        var path = Path.Combine(_dir, "set-schemes.json");
        var store = new SetSchemeStore(path);
        File.WriteAllText(path, "{\"kind\":\"docxprint.set-schemes\",\"schemaVersion\":9,\"schemes\":[]}", Encoding.UTF8);
        var future = store.LoadLibrary();
        Assert.Empty(future.Schemes);
        Assert.Contains("更新版本", future.Warning);
        File.WriteAllText(path, "{\"kind\":\"other\",\"schemaVersion\":1,\"schemes\":[]}", Encoding.UTF8);
        var wrong = store.LoadLibrary();
        Assert.Empty(wrong.Schemes);
        Assert.Contains("格式不匹配", wrong.Warning);
    }

    [Fact]
    public void SaveLibrary_RejectsDuplicateOrInvalidSchemes()
    {
        var store = new SetSchemeStore(Path.Combine(_dir, "set-schemes.json"));
        Assert.Throws<SetSchemeStoreException>(() => store.SaveLibrary(new[] { Sample("同名"), Sample("同名") }));
        Assert.Throws<SetSchemeStoreException>(() => store.SaveLibrary(new[] { Sample("同名") with { Slots = Array.Empty<SetSlotRule>() } }));
        Assert.False(File.Exists(store.LibraryPath));
    }

    [Theory]
    [InlineData("签证资料成套", "签证资料成套.set-scheme.json")]
    [InlineData("a/b:c*?\"<>|\r\n", "a_b_c______.set-scheme.json")]
    [InlineData("  .  ", "方案.set-scheme.json")]
    [InlineData("", "方案.set-scheme.json")]
    public void SuggestExportFileName_Sanitizes(string name, string expected)
    {
        Assert.Equal(expected, SetSchemeStore.SuggestExportFileName(name));
    }

    [Fact]
    public void MakeUniqueName_HandlesCaseInsensitiveConflictsAndLength()
    {
        Assert.Equal("方案A", SetSchemeStore.MakeUniqueName(" 方案A ", new[] { "方案B" }));
        Assert.Equal("方案A (2)", SetSchemeStore.MakeUniqueName("方案A", new[] { "方案a", "方案A (3)" }));
        Assert.Equal("方案A (3)", SetSchemeStore.MakeUniqueName("方案A", new[] { "方案A", "方案A (2)" }));
        Assert.Equal("方案", SetSchemeStore.MakeUniqueName("", Array.Empty<string>()));
        var longName = new string('长', 80);
        var unique = SetSchemeStore.MakeUniqueName(longName, new[] { longName });
        Assert.True(unique.Length <= 80);
        Assert.EndsWith(" (2)", unique);
    }
}
