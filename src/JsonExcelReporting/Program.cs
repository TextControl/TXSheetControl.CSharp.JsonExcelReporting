using System.Text.Json;
using Sample;

string root = SampleRuntime.FindRoot();
if (args.Contains("--create-input")) { await Workflow.CreateFixtureAsync(root); Console.WriteLine("Created the fixture with the public API."); return; }
string output = Path.GetFullPath(args.FirstOrDefault() ?? Path.Combine(root, "Output"));
var result = await Workflow.RunAsync(root, output);
Console.WriteLine(JsonSerializer.Serialize(result, new JsonSerializerOptions { WriteIndented = true }));
