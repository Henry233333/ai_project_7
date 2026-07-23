# Excel 格式化工具 — 技术文档

## 1. 技术栈

| 层 | 技术 |
|---|---|
| 框架 | .NET 8.0, WPF |
| 架构 | MVVM (CommunityToolkit.Mvvm) |
| DI | Microsoft.Extensions.DependencyInjection |
| Excel | ClosedXML 0.102.3 |
| 日志 | Serilog + Serilog.Sinks.File |
| 安装包 | WiX Toolset v5 (MSI) |
| 发布 | 单文件/自包含/ReadyToRun |

## 2. 项目结构

```
ExcelFormatter.sln
├── ExcelFormatter.App/               # 主项目
│   ├── App.xaml / App.xaml.cs        # 应用入口 + DI 容器 + 全局异常
│   ├── Converters/                   # 值转换器
│   │   ├── BoolToVisibilityConverter.cs
│   │   ├── BoolToErrorColorConverter.cs
│   │   └── InverseBoolConverter.cs
│   ├── Helpers/
│   │   └── ServiceExtensions.cs      # DI 注册扩展
│   ├── Models/                       # 数据模型
│   │   ├── ColumnInfo.cs
│   │   ├── ExcelFileInfo.cs
│   │   ├── FormatResult.cs
│   │   ├── FormatRule.cs
│   │   ├── FormatType.cs             # 枚举
│   │   ├── SheetInfo.cs
│   │   └── SheetSection.cs
│   ├── Services/                     # 服务层
│   │   ├── IExcelParseService.cs / ExcelParseService.cs
│   │   ├── IFormatService.cs / FormatService.cs
│   │   └── IExportService.cs / ExportService.cs
│   ├── Styles/                       # XAML 样式资源
│   │   ├── Colors.xaml
│   │   ├── CommonStyles.xaml
│   │   └── Theme.xaml
│   ├── ViewModels/                   # ViewModel 层
│   │   ├── AppPage.cs                # 页面枚举
│   │   ├── MainViewModel.cs
│   │   ├── WelcomeViewModel.cs
│   │   ├── SheetColumnViewModel.cs
│   │   ├── FormatConfigViewModel.cs  # 含 FormatRuleViewModel
│   │   └── PreviewViewModel.cs
│   └── Views/                        # 视图层
│       ├── MainWindow.xaml / .cs
│       ├── WelcomePage.xaml / .cs
│       ├── SheetColumnPage.xaml / .cs
│       ├── FormatConfigPage.xaml / .cs
│       └── PreviewPage.xaml / .cs
├── ExcelFormatter.Setup/             # WiX 安装项目
│   ├── ExcelFormatter.Setup.wixproj
│   └── Product.wxs
├── publish/                          # 发布输出
│   ├── ExcelFormatter_Setup.msi
│   ├── ExcelFormatter_Setup.zip
│   └── setup.bat
└── docs/                             # 文档
    ├── REQUIREMENTS.md
    └── TECHNICAL.md                  # 本文件
```

## 3. 核心架构

### 3.1 MVVM 数据流

```
View (XAML) ⟷ Binding ⟷ ViewModel ⟷ Service ⟷ Model
```

- **View**: 纯 XAML + 最小 code-behind，通过 `DataTemplate` 自动匹配 ViewModel
- **ViewModel**: 使用 CommunityToolkit.Mvvm 的 source generator（`[ObservableProperty]`、`[RelayCommand]`）
- **Service**: 无状态业务逻辑，通过接口注入 ViewModel
- **Model**: 数据载体，部分使用 `ObservableObject` 支持属性变更通知

### 3.2 页面导航

```
┌─────────┐  FileLoaded     ┌─────────────┐  ColumnsConfirmed  ┌─────────────┐  FormatConfirmed  ┌─────────┐
│ Welcome  │ ───────────────→│ SheetColumn  │──────────────────→│ FormatConfig │──────────────────→│ Preview │
│  Step 1  │←────────────────│   Step 2     │←──────────────────│   Step 3     │←──────────────────│ Step 4  │
└─────────┘    GoBack()     └─────────────┘     GoBack()       └─────────────┘ BackToEdit event  └─────────┘
```

`MainViewModel` 持有所有子 ViewModel，通过 **事件订阅** 串联导航。`CurrentPage` 属性切换驱动 `ContentControl` 渲染对应 View。

### 3.3 依赖注入

```csharp
// App.xaml.cs → OnStartup
var services = new ServiceCollection();
services.AddAppServices();  // 注册所有服务和 ViewModel
Services = services.BuildServiceProvider();
```

所有注册均为 `AddSingleton`。

## 4. 关键模块设计

### 4.1 Excel 解析 (ExcelParseService)

```
Parse(filePath)
  ├── 遍历 WorkSheet
  │   ├── 第1步: 扫描空白行 → blankRows
  │   ├── 第2步: 按空白行分组 → List<SheetSection>
  │   │   └── BuildSection(起始行, 结束行)
  │   │       ├── 单行 → 标题区 / 备注区
  │   │       └── 多行 → 数据表格（解析列）
  │   └── 第3步: 汇总所有数据表格的列 → List<ColumnInfo>
  └── 返回 ExcelFileInfo
```

- **空白行判定**: `IsRowBlank()` — 该行所有列 `IsEmpty()` 或空白字符串
- **列类型推断**: 按样本中日期/数字占比 >60% 判定，`DISPIMG` 公式标记为"图片"
- **区域列数**: `GetSectionColumnCount()` — 从第1列开始扫描，遇到连续空列后停止

### 4.2 格式转换 (FormatService)

```
FormatColumn(columnData, rule)
  ├── 有 Example → FormatByExample(value, rule)
  │   ├── TryFormatMacAddress()   → MAC 地址重组
  │   ├── TryApplyPattern()       → 通用分隔符模式匹配
  │   └── throw → 标记失败
  └── 无 Example → FormatType switch
      ├── FormatDate()  → ParseDateAuto/ParseDateWithExample → ToString(TargetFormat)
      ├── FormatNumber()→ 清理千分位 → decimal.TryParse → ToString(TargetFormat)
      ├── FormatText()  → 大写/小写/去空格/前缀/后缀/替换
      └── FormatCustom()→ 正则替换
```

**关键设计原则**:
- 有 Example 时以示例为基准匹配，匹配失败直接报错，不降级到 TargetFormat
- 无 Example 时使用 TargetFormat 指定的格式化方法
- 异常被 `FormatColumn` 的 try-catch 捕获，设置 `IsSuccess = false`

### 4.3 导出 (ExportService)

```
Export(srcPath, dstPath, sheet, rules, allResults)
  ├── 打开源工作簿 (原地修改)
  ├── 遍历格式化规则 → 覆盖写入格式化值
  │   ├── ContainsImage → 跳过
  │   └── result.IsSuccess=false → 红底红字
  ├── WriteErrorSummary() → 顶部插入失败行汇总
  └── SaveAs(dstPath)
```

**为什么原地修改而非新建**：保留源文件的图片、样式、公式、合并单元格，格式化只覆盖目标列的值。

## 5. 关键防护措施

| 场景 | 防护 |
|------|------|
| 选中空工作表 | `HasColumns=false` → 显示空状态 + `if(s!=sheet)` 避免 RadioButton 递归 |
| 各列数据长度不一致 | `BuildPreviewTable` 中 `if(i >= colResults.Count)` 防护 |
| 公式 `#REF!` | DISIMG 公式跳过后写入，普通公式取 `GetString()` 值 |
| 文件被占用保存 | `SaveCopy` 捕获 `IOException` → MessageBox 友好提示 |
| 全局闪退 | `DispatcherUnhandledException` + `AppDomain.UnhandledException` + `TaskScheduler.UnobservedTaskException` 三重兜底 |
| XAML 绑定错误 | 分组模板 `{Binding Name, Mode=OneWay}` 显式指定单向 |

## 6. 发布与部署

### 6.1 自包含发布

```bash
dotnet publish -c Release -r win-x64 --self-contained -p:PublishSingleFile=true -o publish/output
```

生成约 200MB 的单文件 `ExcelFormatter.exe`（含 .NET Runtime + WPF 原生依赖）。

### 6.2 MSI 安装包

```bash
cd ExcelFormatter.Setup
wix build Product.wxs -o ../publish/ExcelFormatter_Setup.msi
```

- 安装到 `C:\Program Files\ExcelFormatter`
- 自动创建桌面快捷方式 + 开始菜单入口
- 控制面板可卸载

### 6.3 绿色版

`ExcelFormatter_Setup.zip` → 解压后运行 `setup.bat`（管理员权限）→ 复制文件 + 创建快捷方式 + 生成卸载脚本。
