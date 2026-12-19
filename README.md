# PLC XML 转 Excel

面向汇川 AC702 与 InoProShop 符号配置导出文件的 Windows 桌面转换工具。

## 功能

- 读取 InoProShop/CODESYS `Symbolconfiguration` XML。
- 显示项目、设备、应用、变量分组与映射地址统计。
- 搜索变量，并按分组或“仅映射变量”筛选。
- 将结构体、数组递归展开到叶子变量，保留字节/位偏移。
- “全部符号”“映射变量”“展开变量”按 PLC 分组生成 Excel 行大纲，可用左侧 `+ / -` 折叠或展开。
- 20 行及以上的大组可默认折叠，也可在导出前关闭默认折叠。
- XML 变量注释在三个变量工作表中均保留为独立列。
- 导出 `.xlsx`，包含摘要、全部符号、分组汇总、映射变量、展开变量、类型定义和结构体成员。
- 可为每个 PLC 变量分组生成独立工作表。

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
