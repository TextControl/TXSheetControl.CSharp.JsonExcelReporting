using System.Text.Json;
using TXTextControl.TXSheetControl.Server;

namespace Sample;

public static class Workflow
{
    public static async Task CreateFixtureAsync(string root)
    {
        await using var control = await SampleRuntime.CreateAsync("Report");
        var sheet = await control.Workbook.Sheets.AtAsync(0);
        await sheet.Range("A1:E1").MergeAsync();
        await sheet.Range("A2:E2").MergeAsync();
        await sheet.Cell("A1").SetTextAsync("Regional sales report");
        await sheet.Cell("A2").SetTextAsync("Northwind Services · Reusable report template");
        await sheet.Cell("A3").SetTextAsync("Reporting period");
        await sheet.Cell("C3").SetTextAsync("Prepared for");
        await sheet.Cell("A4").SetTextAsync("[period]");
        await sheet.Cell("C4").SetTextAsync("[customer.name]");
        await sheet.Range("A7:E8").SetValuesAsync(new object?[][]
        {
            ["Product", "Region", "Units", "Unit price", "Amount"],
            ["[product]", "[region]", 0, 0, null]
        });
        await sheet.Cell("E8").SetFormulaAsync("=ROUND(C8*D8,2)");
        await sheet.Cell("D10").SetTextAsync("Grand total");
        await sheet.Cell("E10").SetFormulaAsync("=SUM(E8:E8)");
        await sheet.Range("A12:E12").MergeAsync();
        await sheet.Cell("A12").SetTextAsync("Prepared from the approved sales records.");
        await sheet.Range("A1:E14").FormatAsync(new { fontFamily = "Liberation Sans", fontSize = 11, textColor = "#30273b" });
        await sheet.Range("A1:E1").FormatAsync(new { fontSize = 22, bold = true, textColor = "#60358b" });
        await sheet.Range("A2:E2").FormatAsync(new { textColor = "#74677e", fontSize = 10 });
        await sheet.Range("A3:E3").FormatAsync(new { textColor = "#74677e", fontSize = 9 });
        await sheet.Range("A4:E4").FormatAsync(new { bold = true, fontSize = 12 });
        await sheet.Range("A7:E7").FormatAsync(new { bold = true, fillColor = "#60358b", textColor = "#ffffff" });
        await sheet.Range("A8:E8").FormatAsync(new { fillColor = "#f5f0f9" });
        await sheet.Range("D8:E10").FormatAsync(new { numberFormatCode = "$#,##0.00" });
        await sheet.Range("D10:E10").FormatAsync(new { bold = true, fillColor = "#ede5f5" });
        string[] labels = ["A", "B", "C", "D", "E"];
        int[] widths = [210, 135, 80, 120, 140];
        for (int i = 0; i < labels.Length; i++) await sheet.Columns.Get(labels[i]).SetWidthAsync(new { pixels = widths[i] });
        await sheet.Rows.Get(1).SetHeightAsync(new { pixels = 44 });
        await sheet.Rows.Get(2).SetHeightAsync(new { pixels = 28 });
        await sheet.Rows.Get(7).SetHeightAsync(new { pixels = 30 });
        await sheet.Rows.Get(8).SetHeightAsync(new { pixels = 30 });
        await sheet.Rows.Get(10).SetHeightAsync(new { pixels = 32 });
        await control.Workbook.SetMailMergeAsync(new
        {
            version = 1,
            bindings = new[]
            {
                new { sheetId = sheet.Id, cell = "A4", path = "period", type = "string" },
                new { sheetId = sheet.Id, cell = "C4", path = "customer.name", type = "string" }
            },
            repeatBlocks = new[]
            {
                new
                {
                    id = "orders", sheetId = sheet.Id, source = "orders", templateRange = "A8:E8",
                    fields = new[]
                    {
                        new { cell = "A8", path = "product", type = "string" },
                        new { cell = "B8", path = "region", type = "string" },
                        new { cell = "C8", path = "quantity", type = "number" },
                        new { cell = "D8", path = "unitPrice", type = "number" }
                    }
                }
            }
        });
        await SampleRuntime.ConfigurePrintAsync(sheet, "A1:E14", false);
        Directory.CreateDirectory(Path.Combine(root, "Fixtures"));
        await control.SaveAsync(Path.Combine(root, "Fixtures/sales-template.txwb"), StreamType.InternalWorkbookFormat);
        await SampleRuntime.WriteJsonAsync(Path.Combine(root, "Fixtures/provenance.json"), new { Producer = "TX Sheet Control 2.0.0 public .NET API", Method = "Workflow.CreateFixtureAsync", Template = "sales-template.txwb", RepeatRange = "A8:E8" });
    }

    public static async Task<RunResult> RunAsync(string root, string output)
    {
        Directory.CreateDirectory(output);
        using var data = JsonDocument.Parse(await File.ReadAllTextAsync(Path.Combine(root, "Fixtures/sales.json")));
        var orders = data.RootElement.GetProperty("orders").EnumerateArray().ToArray();
        if (orders.Length is < 1 or > 500) throw new InvalidDataException("Provide 1 to 500 sales records.");
        decimal expected = 0;
        foreach (var order in orders)
        {
            if (string.IsNullOrWhiteSpace(order.GetProperty("product").GetString()) || string.IsNullOrWhiteSpace(order.GetProperty("region").GetString())) throw new InvalidDataException("Products and regions are required.");
            decimal quantity = order.GetProperty("quantity").GetDecimal(), price = order.GetProperty("unitPrice").GetDecimal();
            if (quantity < 0 || price < 0) throw new InvalidDataException("Quantities and prices must be nonnegative.");
            expected += Math.Round(quantity * price, 2, MidpointRounding.AwayFromZero);
        }
        await using var control = await SampleRuntime.CreateAsync("Report");
        await control.LoadAsync(Path.Combine(root, "Fixtures/sales-template.txwb"), StreamType.InternalWorkbookFormat);
        var template = await control.Workbook.CreateMailMergeTemplateAsync();
        await using var merged = await template.MergeAsync(data.RootElement);
        await SampleRuntime.WriteJsonAsync(Path.Combine(output, "merge-diagnostics.json"), merged.Metadata);
        if (merged.Metadata.GetProperty("formulaErrors").GetArrayLength() > 0) throw new InvalidOperationException("The merged report contains formula errors.");
        var sheet = await merged.Workbook.Sheets.AtAsync(0);
        int totalRow = 9 + orders.Length;
        decimal total = (await sheet.Cell($"E{totalRow}").GetValueAsync()).GetDecimal();
        if (total != expected) throw new InvalidOperationException("The calculated report total differs from the JSON data.");
        await SampleRuntime.ConfigurePrintAsync(sheet, $"A1:E{13 + orders.Length}", false);
        await merged.Control.SaveAsync(Path.Combine(output, "sales-report.xlsx"), StreamType.SpreadsheetML);
        await merged.Control.SaveAsync(Path.Combine(output, "sales-report.txwb"), StreamType.InternalWorkbookFormat);
        await merged.Control.SaveAsync(Path.Combine(output, "sales-report.pdf"), StreamType.PDF, new SaveOptions { Pdf = new PdfOptions { Sheet = sheet, Locale = "en-US", TimeZone = "UTC", Title = "Regional sales report" } });
        var result = new RunResult(total, "sales-report.xlsx", "sales-report.pdf", orders.Length, 1);
        await SampleRuntime.WriteJsonAsync(Path.Combine(output, "result.json"), result);
        return result;
    }
}
