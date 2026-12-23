using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using Sample;
using TXTextControl.TXSheetControl.Server;

string root = SampleRuntime.FindRoot();
string output = Path.Combine(root, "TestResults");
var checks = new List<string>();
void Check(string name, bool pass) { if (!pass) throw new InvalidOperationException("Verification failed: " + name); checks.Add(name); }
string templatePath = Path.Combine(root, "Fixtures/sales-template.txwb");
byte[] templateHash = SHA256.HashData(await File.ReadAllBytesAsync(templatePath));

var result = await Workflow.RunAsync(root, output);
await using var reopened = await SampleRuntime.CreateAsync();
var imported = await reopened.LoadAsync(Path.Combine(output, result.Xlsx), StreamType.SpreadsheetML);
Check("Generated XLSX reopens without import warnings", JsonSerializer.SerializeToElement(imported.Warnings).GetArrayLength() == 0);
Check("Worksheet count is retained", await reopened.Workbook.Sheets.GetCountAsync() == result.Worksheets);
var sheet = await reopened.Workbook.Sheets.AtAsync(0);
Check("Worksheet name is retained", await sheet.GetNameAsync() == "Report");
Check("PDF is a nonempty PDF document", new FileInfo(Path.Combine(output, result.Pdf)).Length > 1000 && Encoding.ASCII.GetString((await File.ReadAllBytesAsync(Path.Combine(output, result.Pdf))).Take(5).ToArray()) == "%PDF-");

byte[] finalTemplateHash = SHA256.HashData(await File.ReadAllBytesAsync(templatePath));
Check("Original template is unchanged", templateHash.SequenceEqual(finalTemplateHash));
using var data = JsonDocument.Parse(await File.ReadAllTextAsync(Path.Combine(root, "Fixtures/sales.json")));
var orders = data.RootElement.GetProperty("orders").EnumerateArray().ToArray();
bool allRows = true;
for (int i = 0; i < orders.Length; i++)
{
    int row = 8 + i;
    allRows &= (await sheet.Cell($"A{row}").GetValueAsync()).GetString() == orders[i].GetProperty("product").GetString();
    allRows &= (await sheet.Cell($"C{row}").GetValueAsync()).GetDecimal() == orders[i].GetProperty("quantity").GetDecimal();
}
Check("Every JSON record maps to a repeated detail row", allRows && orders.Length == 5);
Check("Nested header binding is applied", (await sheet.Cell("C4").GetValueAsync()).GetString() == "Alpine Retail");
var cached = ReadFormulaCache(Path.Combine(output, result.Xlsx), "E14");
Check("Total formula expands with the detail rows", cached.Formula == "SUM(E8:E12)" && cached.CachedValue is null && (await sheet.Cell("E14").GetValueAsync()).GetDecimal() == 2995m);
Check("Merged formatting is retained", (await sheet.Cell("D12").GetStyleAsync()).GetProperty("numberFormatCode").GetString() == "$#,##0.00");
await using var native = await SampleRuntime.CreateAsync();
await native.LoadAsync(Path.Combine(output, "sales-report.txwb"), StreamType.InternalWorkbookFormat);
Check("Native report output reopens with its total", (await (await native.Workbook.Sheets.AtAsync(0)).Cell("E14").GetValueAsync()).GetDecimal() == 2995m);
await using var templateControl = await SampleRuntime.CreateAsync();
await templateControl.LoadAsync(templatePath, StreamType.InternalWorkbookFormat);
var metadata = await templateControl.Workbook.GetMailMergeAsync();
Check("Native template retains its repeating block", metadata.GetProperty("repeatBlocks")[0].GetProperty("templateRange").GetString() == "A8:E8");
using var diagnostics = JsonDocument.Parse(await File.ReadAllTextAsync(Path.Combine(output, "merge-diagnostics.json")));
Check("Merge reports no formula errors", diagnostics.RootElement.GetProperty("formulaErrors").GetArrayLength() == 0);

await SampleRuntime.WriteJsonAsync(Path.Combine(output, "verification.json"), new { Passed = true, Package = "TXTextControl.TXSheetControl.Server", Version = "2.0.0", Checks = checks, Count = checks.Count });
Console.WriteLine(JsonSerializer.Serialize(new { Passed = true, Checks = checks, Count = checks.Count }, new JsonSerializerOptions { WriteIndented = true }));

static (string Formula, decimal? CachedValue) ReadFormulaCache(string file, string address)
{
    using var archive = ZipFile.OpenRead(file);
    using var stream = archive.GetEntry("xl/worksheets/sheet1.xml")!.Open();
    var document = XDocument.Load(stream);
    XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    var cell = document.Descendants(ns + "c").Single(c => (string?)c.Attribute("r") == address);
    return (cell.Element(ns + "f")!.Value.TrimStart('='), cell.Element(ns + "v") is { } cached ? decimal.Parse(cached.Value, System.Globalization.CultureInfo.InvariantCulture) : null);
}
