using System.Text.Json;
using TXTextControl.TXSheetControl.Server;

namespace Sample;

public static class SampleRuntime
{
    public static string FindRoot()
    {
        foreach (var start in new[] { Directory.GetCurrentDirectory(), AppContext.BaseDirectory })
            for (var directory = new DirectoryInfo(start); directory is not null; directory = directory.Parent)
                if (File.Exists(Path.Combine(directory.FullName, "sample.json"))) return directory.FullName;
        throw new DirectoryNotFoundException("Run this command inside the sample checkout.");
    }

    public static async Task<ServerSheetControl> CreateAsync(string sheetName = "Sales")
    {
        var licensePath = Environment.GetEnvironmentVariable("TX_SHEET_LICENSE_PATH");
        var license = string.IsNullOrWhiteSpace(licensePath)
            ? Environment.GetEnvironmentVariable("TX_SHEET_LICENSE")
            : await File.ReadAllTextAsync(licensePath);
        if (string.IsNullOrWhiteSpace(license))
            throw new InvalidOperationException("Set TX_SHEET_LICENSE_PATH to your license file, or set TX_SHEET_LICENSE to its contents.");
        return new ServerSheetControl(new ServerSheetControlOptions
        {
            License = license,
            SheetName = sheetName,
            Rows = 40,
            Columns = 10,
            Locale = "en-US",
            Currency = "USD",
            TimeZone = "UTC"
        });
    }

    public static async Task ConfigurePrintAsync(Worksheet sheet, string area, bool landscape = true)
    {
        await sheet.Print.ConfigureAsync(new
        {
            page = new { size = "A4", orientation = landscape ? "landscape" : "portrait" },
            margins = new { unit = "mm", left = 12, right = 12, top = 14, bottom = 14 },
            area,
            gridlines = false,
            fitToPage = true,
            fitToWidth = 1,
            fitToHeight = 0,
            footer = new { left = "Northwind Services", right = "Page &P of &N" }
        });
    }

    public static Task WriteJsonAsync(string path, object value) => File.WriteAllTextAsync(path,
        JsonSerializer.Serialize(value, new JsonSerializerOptions { WriteIndented = true }));
}

public sealed record RunResult(decimal Total, string Xlsx, string Pdf, int DetailRows, int Worksheets);
