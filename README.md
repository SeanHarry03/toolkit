# Excel 转 JSON

简体中文 · [English](README.en.md)

将 `.xlsx` 工作簿批量导出为 JSON 的 Windows 桌面工具，基于 .NET 8、WPF 和 ClosedXML。可以按文件和工作表配置导出规则，并选择将生成的 JSON 同步到 Cocos 项目。

## 从源码运行

在 Windows 上安装 .NET 8 SDK，然后在仓库根目录的 PowerShell 中运行：

```powershell
dotnet run --project .\WorkSpace\ExcelToJson.csproj
```

如需生成可分发的 Windows x64 版本：

```powershell
dotnet publish .\WorkSpace\ExcelToJson.csproj -c Release -r win-x64 --self-contained true -o .\WorkSpace\publish
```

发布后，运行 `WorkSpace/publish/ExcelToJson.exe`。

## 转换工作表

1. 在设置中选择 **Excel 目录**和 **JSON 输出目录**。在左侧选择或添加工作簿的文件名，再点击 **扫描**。
2. 勾选要导出的工作表，按需编辑行列范围、表头和输出文件名。自动读取行数默认开启，会从起始行向下读取，遇到当前区域的首个空行时停止。
3. 点击 **开始转换**生成 JSON。点击 **保存规则**可把配置保存到程序目录的 `rules.json`。

### 常用规则

| 规则 | 用途 |
| --- | --- |
| `ExcludeSheets` / `FileRules` | 全局排除指定工作表，或按工作簿设置转换规则。 |
| `RowStart`、`RowEnd`、`ColStart`、`ColEnd`、`ExcludeCols` | 选定数据区域并跳过指定列。关闭自动读取后使用固定结束行。 |
| `CustomHeaders` / `ComputedColumns` | 将列对应到 JSON 字段名，或用表达式生成额外字段。 |
| `KeyColumn` / `NoKeyOutputMode` | 按字段值输出对象。没有键列时，可选数组或按行序号索引的对象。 |
| `ArrayFields`、`RemoveEmpty`、`RoundFields` | 将逗号分隔的值转为数组、移除空字段或对数字取整。 |
| `SubTables` / `WrapWithSubKey` | 将工作表中的多个区域分别转换，可用子表的键包裹输出。可给子表指定各自的文件名。 |
| `OutputName` | 自定义生成的 JSON 文件名。 |

完整配置字段见 [RuleModels.cs](WorkSpace/RuleModels.cs)，内置规则见 [BuiltInRules.cs](WorkSpace/BuiltInRules.cs)。早期的 C# 转换示例保留在 [source/Program.cs](source/Program.cs)。

## SVN 与 Cocos 同步

配置 SVN 工作副本、JSON 输出目录和 Cocos 目标目录后，可用 **一键更新并同步**先更新工作副本，再转换并复制文件。只有开启 **复制 JSON 到 Cocos** 的工作表才会复制，默认关闭。如果程序未找到 `svn.exe`，可在 **同步设置**中选取本机 SVN 客户端。 [同步说明](WorkSpace/codex/SVN同步使用说明.md)

## 许可证

本分支的项目代码和文档采用 [Apache License 2.0](LICENSE)。第三方组件适用各自的许可证。 [SVN 组件许可证与声明](WorkSpace/codex/tools/svn/Licenses)
