# JsonExcelReporting

Loads a native TXWB mail merge template and Fixtures/sales.json. Fixed bindings resolve period and customer.name; the orders array repeats A8:E8 into A8:E12. The total moves from E10 to E14 and its formula expands to SUM(E8:E12), producing $2,995.00. Outputs sales-report.xlsx, sales-report.txwb, sales-report.pdf and merge-diagnostics.json.

## Requirements

- .NET 10 SDK.
- TXTextControl.TXSheetControl.Server 2.0.0 from your Text Control distribution or authorized NuGet feed.
- A valid TX Sheet Control license for evaluation or deployment as appropriate.

The project targets net10.0 and pins the package version. It processes workbooks without launching Microsoft Excel or a browser. It is a console sample; the blog's editor screenshots show generated files reopened in TX Sheet Control, not an editor embedded in this console project.

## Install and run

Place your licensed distribution's required NuGet archives in packages/; NuGet.Config uses that local directory plus nuget.org for public dependencies. Alternatively, configure the authorized package feed provided by Text Control. No product packages, feed credentials or license keys are included here.

Set the path to your license file, then run from the repository root:

```powershell
$env:TX_SHEET_LICENSE_PATH = 'C:/licenses/tx-sheet-control.license'
dotnet restore src/JsonExcelReporting
dotnet run --project src/JsonExcelReporting --no-restore
```

TX_SHEET_LICENSE can instead contain the license text. The application reads the path first when both variables are present. Output is written to Output/ by default. Pass an output directory after -- to choose another location. Examples/ contains the actual generated documents, diagnostics and recorded verification result.

## Verification

```powershell
dotnet restore tests/Verification
dotnet run --project tests/Verification --no-restore
```

The console verification runner exits nonzero on failure. 12 checks passed against the pinned package; they verify saved/reopened data and formulas, styles where relevant, standard XLSX contents and a PDF signature. The supplied PDF was independently parsed as one page and checked for the expected detail text and total 2995.00; see Examples/pdf-verification.json. Test artifacts go to the ignored TestResults/ directory.

## Formula values and XLSX caches

The engine calculates the formulas and GetValueAsync returns their numeric results. In the generated 2.0.0 XLSX documents, formulas are stored without cached numeric values. Reopening with TX Sheet Control recalculates the expected total; PDF rendering uses the calculated value. A consumer that reads only an XLSX cached value may see an empty result until it recalculates. This sample does not claim that XLSX numeric caches were populated.

## Template and data

Fixtures/sales-template.txwb was created through the public API by Workflow.CreateFixtureAsync, including SetMailMergeAsync bindings and a repeated row. It was never assembled from internal TXWB structures. Regenerate it with `dotnet run --project src/JsonExcelReporting -- --create-input`. The Reporting tab in the visual editor is another way to author templates. Fixtures/sales.json contains fictional records and a nested customer object. The application rejects missing required fields, negative values, and arrays outside 1–500 records before merging.

The template remains unchanged: merge results have their own control lifetime. Merge metadata is saved before export; formula errors stop the sample. Warnings are retained for review. The native output retains mail merge definitions; XLSX is the interchange deliverable and PDF is the paginated report.

## Deployment and licensing

The pinned server package documents Windows, Linux and macOS support with supported x64/Arm64 runtimes; this sample's recorded execution used Windows x64, .NET SDK 10.0.303 and runtime 10.0.14. Publish and deploy the complete output including the engine's native runtime assets and fonts. Test fonts and PDF output in your actual target environment.

A Developer license covers the documented server deployment allowance; distributing the browser spreadsheet editor requires the appropriate OEM deployment license. Consult the current [licensing documentation](https://docs.textcontrol.com/tx-sheet-control/deployment/licensing/) for your application.

## Documentation

- [Server-side .NET processing](https://docs.textcontrol.com/tx-sheet-control/getting-started/document-processing/dotnet/)
- [Load and save](https://docs.textcontrol.com/tx-sheet-control/document-processing/load-save/)
- [XLSX compatibility](https://docs.textcontrol.com/tx-sheet-control/document-processing/xlsx-compatibility/)
- [Mail merge](https://docs.textcontrol.com/tx-sheet-control/mail-merge/)

The sample source is MIT licensed; TX Sheet Control and any optional third-party packages retain their own licenses.
