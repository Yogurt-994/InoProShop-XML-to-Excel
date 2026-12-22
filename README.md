# <img src="src/InoXmlExcel/Assets/InoXmlExcel.png" width="40" height="40" alt=""> PLC XML 转 Excel v1.3.6

在主窗口按 **F1** 或点击最小化按钮左侧的 **？** 即可打开离线帮助。选择“使用说明”按主题查阅，选择“版本记录”查看每次更新。按 **Esc** 返回主窗口。

将 InoProShop / CODESYS 导出的 Symbolconfiguration XML 转为可筛选、可折叠的 Excel 对接表。

从 [Releases](https://github.com/Yogurt-994/InoProShop-XML-to-Excel/releases/latest) 下载 Windows x64 单文件版（`.exe`），双击即可运行，无需另装 .NET。若下载的是原版 ZIP，请完整解压后运行 `InoXmlExcel.exe`。

选择或拖入 XML，可同时拖入多份 InoProShop 全局变量注释表（.xls 或 .xlsx），再点击“导出 Excel”。

## 导入变量注释

直接打开 XML 即可读取 InoProShop 分组注释（`GrpComment`）。程序优先提取简体中文，顶层只显示标题，成员和数组项按名称与下标显示各自的注释。省略的数组项保留空位，未导出的成员不会挤占其他变量的注释。

也可以在打开 XML 后点击“导入注释表（多选）”。使用导出表的“名称”和“注释”列，无需调整列顺序。匹配成功后自动预览有匹配的变量，可搜索注释，取消“仅预览匹配注释”可查看顶层符号。预览筛选不影响导出范围。

优先采用带全局变量表名的路径，也可使用唯一的相对路径。比如 `设备1.状态[0]` 可对应 `Application.GVL_Main.设备1.状态[0]`。同一相对路径出现在多个变量表中时，请加上变量表名。相同路径的冲突注释跳过并提示。

## 多文件导入

按住 Ctrl 或 Shift 多选文件，也可分批追加。每个列表显示文件数，悬停查看完整路径。点击文件旁的“移除”可单独移除，点击“清空”只清空该类文件。可将一个符号 XML、多个注释表和多个 DUT 一起拖入。更换符号 XML 后，旧配套文件会清空。

相同路径的文件自动去重。同一变量路径的相同注释只统计一次，不同注释会列出来源并留待核查。多份 DUT 可相互引用，成员定义冲突时不使用该成员进行核对。含类型声明但没有可识别结构体成员的文件会跳过并提示。某个文件读取失败时，保留上次成功导入的列表和结果。

## Excel 结构体注释

点击“导入 DUT（多选）”选择 InoProShop 导出的 XLS 或 XLSX 结构体表。每张工作表对应一个结构体，按 Name、DataType 和 Comment 列读取。拖入文件时会按表头区分结构体表和全局变量注释表。

程序先核对工作表名或文件名。名称未指明类型时，按成员名和数据类型核对，要求完整覆盖 XML 已导出的成员、至少匹配两个成员且匹配数唯一最高。无法唯一识别时，可将工作表名改成 XML 中的结构体名后重试。

全局变量表中按路径匹配的非空注释优先，其次是 DUT 的非空 Comment，最后使用 XML 原注释。DUT 只更新同一结构体的对应成员，忽略 DocuComment，空白不会清除原文。多个 DUT 对同一成员给出不同注释或类型时，跳过该成员并提示核查。

“DUT 注释核对”工作表按实例列出实际变量路径、地址、DUT 注释、XML 原注释和最终注释。XML 未导出的成员仅列在核对表，不会添加变量或推算地址。请在 InoProShop 的符号配置中勾选所需成员后重新导出 XML。

## 审阅未匹配注释

打开符号 XML 后，点击“未匹配注释”并筛选“待确认”。逐条核对原始路径、注释、候选变量、类型和地址。点击“确认匹配”后选择“保存并应用”，再导出 Excel。已确认的注释进入对应变量的注释列。可在“已确认”筛选下撤销，取消或关闭窗口会放弃本次修改。

只有同一父路径、下标相同、名称相近且唯一的空白目标才可确认。多条注释指向同一候选时需先核对源工程。确认记录保存在当前用户的 %LOCALAPPDATA%\InoXmlExcel\Aliases 目录，按工程与文件路径区分。源注释、目标路径、类型或地址变化后需再次确认。

“导入 DUT（多选）”还支持同一工程的 ST 文本（.st、.txt、.dut，包含 TYPE … STRUCT … END_STRUCT）或 PLCopen XML 结构体定义。支持以整数声明的数组边界。DUT 中存在而符号 XML 中缺失的成员会标为“DUT 已核对”，仅显示参考类型。请在 InoProShop 符号配置中勾选成员后重新导出 XML，以获取实际路径和地址。

有待处理记录时，两种导出格式均附带“未匹配注释”工作表。可按状态、来源或路径筛选。请在程序内确认别名，修改工作表不会更新本地确认记录。

## 上位机对接

默认工作表依次为变量名、数据类型、类型归属、注释、完整路径、地址。首行冻结并提供筛选，深蓝色行标出全局变量表，浅蓝色行标出顶层变量。可展开结构体、数组、功能块和联合体，枚举按单个变量显示。

- 路径省略开头的 `Application.`。数组保留上下界和实际下标，多维数组的最后一维先变化。
- D 列依次采用全局变量表、DUT 结构体表中的非空匹配注释，其余保留 XML 中的变量、类型、成员或指定下标注释。没有注释时保留空白，并在界面提示。
- 地址按成员偏移和数组实际步长累加。B、W、D、L 的地址单位分别按 1、2、4、8 字节换算。X 位地址按每字节 8 位进位，无法整除地址单位时改用字节地址。未映射变量留空。
- 顶层变量包含至少 20 行子项时默认折叠，可取消。Excel 大纲最多显示 7 级分组，深层路径完整保留。
- 超过单工作表容量时自动续表。可选择为每组附加独立表，或切换到旧版分析格式（最多 25 万个叶子变量）。

详细操作见 [使用说明](docs/使用说明.txt)，版本记录见 [CHANGELOG.md](CHANGELOG.md)。

## 开发运行

```powershell
dotnet run --project .\src\InoXmlExcel\InoXmlExcel.csproj
```

批量转换：

```powershell
dotnet run --project .\src\InoXmlExcel\InoXmlExcel.csproj -- --convert "input.xml" "output.xlsx"
dotnet run --project .\src\InoXmlExcel\InoXmlExcel.csproj -- --convert "input.xml" "output.xlsx" --comments "comments.xls" --comments "more.xlsx" --dut "structure.xls" --dut "types.st" --dut "extra.xml"
```

构建和测试：

```powershell
dotnet build .\PlcSymbolExcel.slnx
dotnet test .\PlcSymbolExcel.slnx
```

生成带图标的 Windows x64 单文件版：

```powershell
dotnet publish .\src\InoXmlExcel\InoXmlExcel.csproj -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true -p:EnableCompressionInSingleFile=true -p:DebugType=None -p:DebugSymbols=false -o .\outputs\single
```
