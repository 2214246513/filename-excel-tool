# 文件名提取 · 文件对比工具

一个 Windows 桌面图形化工具（GUI），两大功能：

1. **文件名提取**：把文件/文件夹拖进窗口，按规则批量处理文件名，一键导出 Excel。
2. **文件对比**：对比两个 Excel / CSV / txt 文件的内容，智能过滤相同与不同，差异标红，支持拼音排序。

无需安装 Python，下载 Release 里的 `文件名提取Excel工具.exe` 双击即可使用。

---

## 功能一览

### Tab 1 — 文件名提取
- 拖拽文件或文件夹（文件夹递归收集），实时显示「已导入 N 个」
- 处理效果可任意组合：
  - 去掉扩展名
  - **只保留汉字** / **只保留数字**（可同时勾选，只留汉字和数字）
  - 全部小写 / 全部大写
  - 添加序号（可设起始值与位数，如 `001_`）
  - 前缀、后缀
  - 查找 → 替换
  - 正则提取（如 `(\d+)` 提取第一段数字）
- 导出 `.xlsx`：序号 / 原文件名 / 处理后文件名 / 来源路径 / 文件大小

### Tab 2 — 文件对比
- 支持 **Excel（.xlsx/.xlsm/.xls）、CSV、HTML 表格、txt**
- 拖拽：第 1 个文件 → 表A，第 2 个 → 表B（也可点「选择…」）
- **自动清洗**：去空行、去字符间空格、去不可见字符、全角转半角、繁体转简体
- 两种对比方式：
  - **整个表格**：跨行按内容集合对比
  - **按行对比**：按行号对齐，同一行内容相同→「相同」，内容不同→并排显示两边内容、状态「不相同」，只有一边有→「仅表A/仅表B」
- 过滤按钮：全部 / 只看相同 / 只看不同 / 仅表A不同 / 仅表B不同
- 排序：数字按数值、字母/中文按拼音逐位排序，可切升降序
- 差异项**整行标红**，可导出对比结果为 Excel

---

## 使用方法

1. 从 [Releases](../../releases) 下载 `文件名提取Excel工具.exe`。
2. 双击运行（单文件绿色版，无需安装依赖）。
3. **提取文件名**：在「文件名提取」页拖入文件，右侧设置规则，点「导出 Excel」。
4. **对比文件**：切到「Excel 对比」页，依次拖入两个文件，点「开始对比」，用过滤/排序按钮查看，点「导出结果」。

---

## 实现原理

### 技术栈
- **Python 3.12** + **tkinter**（界面）+ **tkinterdnd2**（拖拽）
- **openpyxl**（读写 xlsx）、**xlrd**（读老式 xls）
- **pypinyin**（中文拼音排序）、**opencc**（繁简转换）
- **Pillow**（生成应用图标 / 圆角控件辅助）
- **PyInstaller**（打包成单文件 exe）

### 关键设计

#### 1. 自绘圆角控件
tkinter/ttk 原生控件不支持小圆角。直接用 ttk 的 image element 自定义 layout 会导致下拉箭头错位溢出。因此项目用 `round_widgets.py` 自绘控件：

- `RoundEntry / RoundButton / RoundSpinbox / RoundCombobox / RoundCheck`
- 实现方式：`tk.Canvas` 画圆角多边形作为背景，把原生 `tk.Entry` 等控件用 `place` 叠加在上面
- 效果：圆角、无黑边、勾选框选中显示红色方块 + 白色对勾
- 数字框用 `tk.Entry` 而非 `tk.Spinbox`，去掉了增减箭头

#### 2. 文件读取：按文件头识别真实格式
不依赖扩展名（用户文件常见「扩展名是 .xlsx 但内容是 txt」的情况）。`read_rows()` 读取文件头判断：

- `PK` 开头 → xlsx（本质是 zip）→ openpyxl
- `D0 CF 11 E0 A1 B1 1A E1` → 老式 xls → xlrd
- `<html` / `<table` → HTML 表格 → 自定义 HTMLParser
- 其他 → 纯文本 / CSV（按行读取，逗号/制表符分列）

这样彻底避免了 `File is not a zip file` 这类错误。

#### 3. 文本清洗（解决"看起来一样却判为不同"）
`clean_value()` 依次处理：

1. 删除零宽空格、BOM、软连字符等不可见字符（`\u200b \ufeff \u00ad` 等）
2. Unicode 空白统一为普通空格（不间断空格、全角空格等）
3. NFKC 规范化（全角转半角）
4. 去掉汉字/数字之间、汉字与字母之间的空格（`张 三`→`张三`，`1 0`→`10`）
5. 繁体转简体（`彥`→`彦`）

`is_blank()` 判断空白行（含纯不可见字符），读取时统一跳过，保证表A、表B 各自清洗后再对比。

#### 4. 智能排序
`smart_sort_key()` 返回三元元组：

- 纯数字：`(0, float值, "")` → 按数值排序，且排在文字前
- 文本：`(1, 0.0, 拼音串)` → 用 pypinyin 转拼音后逐位比较

因此 `1, 2, 10` 不会排成 `1, 10, 2`，中文按拼音顺序（安徽→北京→苹果）。

#### 5. 对比算法
`compare_values()` 返回 `(行号, 值, 在表A, 在表B, 状态)`：

- **整个表格模式**：把两表所有单元格值各自转成集合，`并集` 决定显示项，`交集` 判为"相同"，差集判为"仅表A/仅表B"（跨行，不要求同一行）。
- **按行模式**：按行号对齐，只比较同一行的值集合。
- 行号在 UI 层按显示顺序编号 1、2、3…（升降序都顺序显示）。

#### 6. 打包
```bash
pyinstaller --onefile --windowed \
  --icon app.ico \
  --add-data "app.ico;." \
  filename_to_excel.py
```
`--onefile` 生成单文件 exe，`--windowed` 隐藏控制台，`--add-data` 内嵌图标。

---

## 从源码运行 / 构建

```bash
pip install tkinterdnd2 openpyxl xlrd pypinyin opencc-python-reimplemented pillow pyinstaller
python filename_to_excel.py

# 打包
pyinstaller --noconfirm --clean --onefile --windowed \
  --icon app.ico --add-data "app.ico;." filename_to_excel.py
```

---

## 文件结构

| 文件 | 说明 |
|---|---|
| `filename_to_excel.py` | 主程序：界面、读取清洗、对比、排序、导出 |
| `round_widgets.py` | 自绘圆角控件库 |
| `app.ico` | 应用图标 |
| `使用说明.md` | 中文使用说明 |
| `文件名提取Excel工具.spec` | PyInstaller 打包配置 |
| `dist/文件名提取Excel工具.exe` | 编译好的可执行文件 |

---

## License

MIT
