# wordmcp

通过 COM 实时控制本机 Word 的 MCP 服务器（C# / .NET 8）。模型的每一步操作用户都能在 Word 窗口里实时看到，每次工具调用在 Word 里是一步撤销；`render_pages` 把页面渲染成图片返回给模型，形成"编辑 → 看图 → 修正"的闭环。

常用功能有专门的工具（45 个），其余的 Word 对象模型可以通过 `com_invoke` 直接访问。

## 环境要求

- Windows + 桌面版 Word（Office 2013 及以上 / Microsoft 365；瀑布图等新式图表要 Office 2016 及以上）。图表不需要 Excel
- .NET 8 SDK
- 编译时引用 GAC 中的 Office PIA（随 Office 安装）。路径不同可用 `-p:OfficePiaRoot=...` 覆盖；互操作类型已嵌入，运行时不需要这些 DLL。

## 构建与注册

```bash
dotnet publish src/WordMcp -c Release -o publish

# 注册到 Claude Code（用户级，任意目录可用）
claude mcp add wordmcp --scope user -- E:\wordcom\publish\WordMcp.exe
```

其他 MCP 客户端同理：stdio 传输，命令为 `WordMcp.exe`，无参数。

> 服务运行时 exe 被占用，重新 publish 前先在客户端里断开它（Claude Code 里是 `/mcp`）。

## 工具

| 分组 | 工具 |
|---|---|
| 文档 | `list_documents` `open_document` `create_document` `save_document`（docx / pdf / 其他格式） `close_document` `get_document_info` `set_document_properties` `undo`（撤销 / 重做） |
| 读取 | `get_outline`（标题、表格、对象、公式、脚注、目录概览） `read_document`（带 `[p12]` 段落号的 markdown） `find_text` `get_selection`（用户在 Word 里选中的内容） `render_pages`（返回 PNG） |
| 内容 | `insert_content`（markdown 写入，可插在任意位置或替换） `delete_content` `replace_text`（文字 / 通配符 / 正则，保留原格式） |
| 格式 | `format_text` `format_paragraph`（缩进、间距、行距、边框、底纹、分页控制） `set_style` `list_styles` `set_list` `set_heading_numbering`（1 / 1.1 / 第一章 / 一、 等多级编号） |
| 表格 | `add_table`（表头、样式、列宽、对齐、题注） `update_table`：增删行列、写单元格、合并 / 拆分、底纹、边框、对齐、字体、表格样式和样式选项、行高、列宽、自动调整、排序 |
| 图表 | `add_chart` `get_chart` `update_chart`：柱形 / 条形 / 折线 / 饼图 / 圆环 / 面积 / 散点 / 雷达 / 气泡（含堆积和百分比堆积），新式的瀑布图、漏斗图、树状图、旭日图、直方图、箱形图、排列图；组合图、次坐标轴、系列颜色和单点颜色、数据标签及其数字格式、网格线、坐标轴标题和范围、柱间距、图表样式 |
| 对象 | `update_object`（图片、图表、形状、文本框的大小、环绕、位置、旋转、边框、替代文字、删除） `add_shape`（文本框和自选图形） `add_smartart` `list_smartart_layouts` |
| 页面 | `page_setup`（纸张、方向、页边距、分栏、行号，可按节设置） `set_header_footer`（首页 / 奇偶页不同、页码格式和起始值、链接到前一节） `set_watermark` |
| 引用 | `add_caption` `insert_cross_reference`（题注、标题、书签、脚注） `manage_bookmarks` `update_fields`（刷新目录、题注编号和交叉引用） |
| 审阅 | `add_comment` `list_comments` `update_comment`（回复 / 解决 / 删除） `track_changes` `list_revisions` `review_revisions`（接受 / 拒绝） |
| 兜底 | `com_invoke`：按路径读写 / 调用任意对象模型成员，或列出某个对象的成员 |

约定：

- 单位是磅（pt，1 cm = 28.35 pt），多数长度参数也可以写 `2cm`、`10mm`、`0.5in`，缩进可以写 `2ch`（字符）。
- 段落从 1 开始编号，与 Word 的 `Paragraphs` 集合一致（表格单元格里的段落和每行的行尾标记都算）。表格、图片、图表、公式、批注、脚注按文档顺序从 1 编号，与 `read_document`、`get_outline` 显示的编号相同。
- 不传 `document` 时操作"当前文档"，即最近一次打开、新建或通过 `document` 参数指定的那个。
- 位置参数（`at` / `location`）：`start` `end` `all` `selection` `p:12` `p:12-15` `heading:标题文字` `under:标题文字`（标题及其下属内容） `table:2` `table:2/cell:3,1` `bookmark:名称` `text:"原文"`（`#2` 第 2 处，`#all` 全部） `chars:100-200` `image:1` `chart:1` `equation:1` `comment:1` `footnote:1` `header:1` `footer:1/first`，可以用 `/` 逐级收窄，如 `p:5/text:"foo"`。
- 样式名用 `read_document` / `list_styles` 显示的英文名（Heading 1、Title、Caption、Table Grid …），中文名也认。尽量用样式（`set_style` 新建或修改）而不是直接格式。
- 颜色写 `#RRGGBB`，也可以写主题色名 `dark1` `light1` `dark2` `light2` `accent1`–`accent6`。

### 文本格式

内容以 markdown 写入和读出，一行一段（空行忽略），`read_document` 读回的也是同一写法，可以原样改了再写回：

- `#` … `#########` 标题，`- ` / `1. ` 列表（每级缩进两个空格），`> ` 引用，```` ``` ```` 代码块
- `| 表格 |`：单元格写 `<` 与左边合并，`^` 与上面合并；表格后一行 `{style="Grid Table 4 Accent 1" widths=30%,70% header=1 autofit}`
- `$行内 LaTeX$` 和 `$$独立 LaTeX$$` 公式，`![替代文字](C:/path/pic.png){width=200}` 图片，`[文字](https://…)` 和 `[文字](#书签)` 链接
- `**粗体**` `*斜体*` `~~删除线~~` `` `代码` `` `<u>下划线</u>` `<sup>上标</sup>` `<sub>下标</sub>` `^[脚注]`
- `[文字]{color=#C00000 size=14 font="黑体" highlight=yellow bg=#EEEEEE u caps style="Strong"}` 文字格式
- 段尾属性 `{style="Title" align=center firstline=2ch before=6 after=6 line=1.5 keepnext pagebreak}`，`{#名称}` 书签
- `[[pagebreak]]` `[[section nextPage|continuous]]` `[[toc 1-3]]` `[[caption 图]] 题注文字` `[[field 域代码]]` `[[page]]` `[[pages]]` `[[ref 书签]]`
- 读回时另有 `[[image 1: …]]` `[[chart 1: …]]` `[[comment 1: …]]` 和修订标记 `{++插入++}` `{--删除--}`

## 实现要点

- 工具调用在单独的 STA 线程上执行，带 `OleMessageFilter` 处理 Word 忙时的重试；通过 ROT 连接已经运行的 Word，没有就启动一个。
- 读取：`Range.WordOpenXML`（Flat OPC）解析成段落模型再导出 markdown，不逐段调用 COM，大文档也快。
- 写入：markdown 转成 WordprocessingML，用 `Range.InsertXML` 一次插入，样式、列表、表格、公式、图表都在同一步完成。
- 图表：从内置模板（Word 生成的原生图表 XML，见 `tools/ChartTemplates`）生成 chart 部件，数据写在缓存里，不启动 Excel；用户在 Word 里"编辑数据"时 Word 按缓存重建工作簿。`update_chart` 改数据时同时修补嵌入的工作簿，格式保留。

## 开发

```bash
dotnet build WordMcp.sln

# 端到端冒烟测试：启动 WordMcp.exe，调用全部工具并检查输出，文档、PDF 和截图输出到 artifacts/smoke
dotnet run --project tests/WordMcp.SmokeTest

# 按脚本调用工具（调试用），脚本格式见 tools/McpCall/Program.cs 开头的注释
dotnet run --project tools/McpCall -- E:\wordcom\src\WordMcp\bin\Debug\net8.0-windows10.0.19041.0\WordMcp.exe script.txt out

# 重新生成图表模板（会为每种图表启动一个隐藏的 Word；运行前关掉 Excel）
dotnet run --project tools/ChartTemplates
```

冒烟测试会新建并关闭自己的测试文档，不碰已经打开的文档。
