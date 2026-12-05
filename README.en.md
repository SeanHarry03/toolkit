# Excel to JSON

[简体中文](README.md) · English

A Windows desktop tool that exports `.xlsx` workbooks to JSON in batches. It uses .NET 8, WPF, and ClosedXML. Configure rules per workbook and worksheet, and optionally copy generated JSON into a Cocos project.

## Run from source

Install the .NET 8 SDK on Windows, then run this command in PowerShell from the repository root.

```powershell
dotnet run --project .\WorkSpace\ExcelToJson.csproj
```

To publish a self-contained Windows x64 build, run the following command.

```powershell
dotnet publish .\WorkSpace\ExcelToJson.csproj -c Release -r win-x64 --self-contained true -o .\WorkSpace\publish
```

Run `WorkSpace/publish/ExcelToJson.exe` after publishing.

## Convert worksheets

1. In the settings, choose the **Excel directory (Excel 目录)** and **JSON output directory (JSON 输出目录)**. Select or add a workbook by filename on the left, then choose **Scan (扫描)**.
2. Check the worksheets to export and adjust their ranges, headers, and output filenames. Automatic row detection is enabled by default and reads from the start row to the first empty row in the selected region.
3. Choose **Convert (开始转换)** to generate JSON. **Save rules (保存规则)** stores the configuration in `rules.json` beside the application.

### Common rules

| Rule | Purpose |
| --- | --- |
| `ExcludeSheets` / `FileRules` | Exclude named worksheets globally or define workbook-specific rules. |
| `RowStart`, `RowEnd`, `ColStart`, `ColEnd`, `ExcludeCols` | Select a data region and skip specific columns. Turn off automatic row detection to use a fixed end row. |
| `CustomHeaders` / `ComputedColumns` | Map Excel columns to JSON field names or generate additional fields from expressions. |
| `KeyColumn` / `NoKeyOutputMode` | Build an object keyed by field values. Without a key column, output an array or an object indexed by row number. |
| `ArrayFields`, `RemoveEmpty`, `RoundFields` | Split comma-separated values into arrays, omit empty fields, or round numbers. |
| `SubTables` / `WrapWithSubKey` | Export multiple ranges from a worksheet and optionally wrap each result under its subtable key. Subtables can have their own output filenames. |
| `OutputName` | Set the generated JSON filename. |

See [RuleModels.cs](WorkSpace/RuleModels.cs) for all fields and [BuiltInRules.cs](WorkSpace/BuiltInRules.cs) for the built-in rules. The original C# conversion example is in [source/Program.cs](source/Program.cs).

## Sync with SVN and Cocos

Set the SVN working copy, JSON output directory, and Cocos target directory. **Update and sync (一键更新并同步)** updates the working copy, converts the selected worksheets, and copies the outputs for worksheets with **Copy JSON to Cocos (复制 JSON 到 Cocos)** enabled. Copying is off by default. If the application cannot find `svn.exe`, select a local SVN client in the sync settings. [Sync guide (Chinese)](WorkSpace/codex/SVN同步使用说明.md)

## License

The project code and documentation on this branch are licensed under the [Apache License 2.0](LICENSE). Third-party components are covered by their respective licenses. [SVN licenses and notices](WorkSpace/codex/tools/svn/Licenses)
