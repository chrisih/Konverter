using System.IO.Compression;
using Konverter.Core.Planning;
using Konverter.Infrastructure.Documents;

namespace Konverter.Integration.Tests;

public sealed class LegacyImportTests
{
    [Theory]
    [InlineData("GoDi_Plan.xlsm")]
    [InlineData("Christnacht.xlsm")]
    public async Task ExistingWorkbooksPreserveRowsAndNeverExpandManualVerses(string name)
    {
        var root = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "../../../../../"));
        await using var input = File.OpenRead(Path.Combine(root, "Konverter", name));
        var report = await new LegacyPlanImporter().ReadAsync(input, name);
        Assert.Equal("Ablauf", report.Worksheet);
        Assert.NotEmpty(report.Rows);
        Assert.Equal(report.Rows.Count, report.Rows.Select(r => r.Number).Distinct().Count());
        Assert.All(report.Rows.Where(r => r.Item?.Kind is SlideKind.Gemeindelied or SlideKind.Gebet), r => Assert.Equal(ContentMode.Manual, r.Item!.Mode));
        Assert.All(report.Rows.Where(r => r.MediaReference is not null), r => Assert.Null(r.Item!.AssetVersionId));
    }

    [Fact]
    public async Task FormulaWithoutCacheUnknownTypeAndRowsBeyondOldRangeRemainVisible()
    {
        using var input = Workbook("""
            <row r="4"><c r="B4" t="inlineStr"><is><t>Predigt</t></is></c><c r="C4"><f>1+1</f></c></row>
            <row r="200"><c r="B200" t="inlineStr"><is><t>Unbekannt</t></is></c></row>
            <row r="201"><c r="B201" t="inlineStr"><is><t>Gemeindelied</t></is></c><c r="C201" t="inlineStr"><is><t>Vers eins</t></is></c></row>
            """);
        var report = await new LegacyPlanImporter().ReadAsync(input, "test.xlsx");
        Assert.Equal(3, report.Rows.Count);
        Assert.Contains("Formel", report.Rows[0].Error);
        Assert.Null(report.Rows[1].Item);
        Assert.NotNull(report.Rows[1].Error);
        Assert.Contains(report.Rows[2].Warnings, w => w.Contains("B4:G199"));
        Assert.Equal(ContentMode.Manual, report.Rows[2].Item!.Mode);
    }

    [Fact]
    public async Task BinaryWorkbookAndExternalSheetAreRejected()
    {
        await Assert.ThrowsAsync<InvalidDataException>(() => new LegacyPlanImporter().ReadAsync(new MemoryStream(), "old.xls"));
        using var external = Workbook("", external: true);
        await Assert.ThrowsAsync<InvalidDataException>(() => new LegacyPlanImporter().ReadAsync(external, "external.xlsx"));
    }

    [Fact]
    public async Task RepeatedSharedStringsCannotAmplifyACompactWorkbookBeyondThePlanBudget()
    {
        var rows = new System.Text.StringBuilder();
        for (var number = 4; number < 1404; number++)
            rows.Append($"<row r=\"{number}\"><c r=\"B{number}\" t=\"inlineStr\"><is><t>Predigt</t></is></c><c r=\"C{number}\" t=\"s\"><v>0</v></c></row>");
        using var input = Workbook(rows.ToString(), sharedText: new string('x', 1600));
        var error = await Assert.ThrowsAsync<InvalidDataException>(() => new LegacyPlanImporter().ReadAsync(input, "large.xlsx"));
        Assert.Contains("Textmenge", error.Message);
    }

    private static MemoryStream Workbook(string rows, bool external = false, string? sharedText = null)
    {
        var bytes = new MemoryStream();
        using (var zip = new ZipArchive(bytes, ZipArchiveMode.Create, true))
        {
            void Add(string path, string xml) { using var writer = new StreamWriter(zip.CreateEntry(path).Open()); writer.Write(xml); }
            Add("xl/workbook.xml", """<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Ablauf" r:id="s1"/></sheets></workbook>""");
            Add("xl/_rels/workbook.xml.rels", $"<Relationships><Relationship Id=\"s1\" Target=\"worksheets/sheet1.xml\"{(external ? " TargetMode=\"External\"" : "")}/></Relationships>");
            Add("xl/worksheets/sheet1.xml", $"<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>{rows}</sheetData></worksheet>");
            if (sharedText is not null)
                Add("xl/sharedStrings.xml", $"<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><si><t>{sharedText}</t></si></sst>");
        }
        bytes.Position = 0;
        return bytes;
    }
}
