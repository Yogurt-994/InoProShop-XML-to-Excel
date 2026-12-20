# PLC XML 转 Excel

面向汇川中型 PLC（含 AC702）与 InoProShop 符号配置导出文件的 Windows 桌面转换工具。

版本更新内容参见 [CHANGELOG.md](CHANGELOG.md)。

## 功能

- 读取 InoProShop/CODESYS `Symbolconfiguration` XML。
- 显示项目、设备、应用、全局变量表与映射地址统计。
- 搜索变量，并按全局变量表或“仅映射变量”筛选。
- 将结构体、数组递归展开到叶子变量，保留字节/位偏移。
- “全部符号”按“全局变量表 → 顶层变量 → 子变量”生成两级大纲，数组和结构体可在顶层变量下折叠展开。
- “映射变量”“展开变量”按“全局变量表 → 顶层变量 → 叶子变量”生成两级大纲。
- 普通数组、结构体、结构体成员数组和多维数组均递归展开到单个索引项。
- 可折叠整个全局变量表，也可单独折叠某个顶层变量；20 行及以上的大组或变量可默认折叠。
- XML 变量注释在三个变量工作表中均保留为独立列。
- 导出 `.xlsx`，包含摘要、全部符号、分组汇总、映射变量、展开变量、类型定义和结构体成员。
- 可为每个全局变量表生成独立工作表。

## 开发运行

```powershell
dotnet run --project .\src\InoXmlExcel\InoXmlExcel.csproj
```

批量转换：

```powershell
dotnet run --project .\src\InoXmlExcel\InoXmlExcel.csproj -- --convert "input.xml" "output.xlsx"
```

构建和测试：

```powershell
dotnet build .\PlcSymbolExcel.slnx
dotnet test .\PlcSymbolExcel.slnx
```
