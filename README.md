# mailmerge-rs — 极速 Rust Word 邮件合并 CLI 引擎

面向大规模中文政务、不动产/房地一体、测绘调查与工程归档场景的原生 Rust Word（`.docx`）邮件合并命令行引擎。**零 Microsoft Office / WPS / Python 运行时依赖**，单文件原生可执行程序约 **4.4 MB**，支持原版 Word `MERGEFIELD` 与现场照片批量嵌图。

- **端到端实测吞吐（Ryzen 9 7950X 16C/32T + NVMe，含读 Excel 到落盘退出）**：
  - 单页真实业务模板 × 2,925 份（`--output-zip`）：**0.17–0.24 s**（端到端 **1.2–1.7 万份/秒**）
  - 重型 20 页模板（单份 440 字段）× 20,000 份（`--output-zip`，181 MiB）：**0.89–1.10 s**（端到端 **1.8–2.2 万份/秒**，886 万处 XML 占位全量核对 0 差错）
  - 对比同机 32 进程 Python `docx-mailmerge`（2,925 份 24.05 s）：**30×–150× 加速**

---

## 核心特性与中文办公场景深度适配

市面上大多数开源 Rust/Go/Node DOCX 模板库仅支持自定义 `{{var}}` 语法、偏向英文简单合同，直接用于国内实际办公与归档模板时极易踩坑。`mailmerge-rs` 针对**中文 Word / WPS 真实业务模板与 Windows 归档环境**做了系统性深度适配：

### 1. 中文 Word / WPS `MERGEFIELD` 零损解析
- **原生域指令兼容**：直接读取 Office / WPS 原生 `MERGEFIELD`（同时兼容复杂域 `<w:fldChar begin..separate..end>` 与简单域 `<w:fldSimple>`），**无需把历史模板改写成 `{{}}`**。
- **跨 Run 拆碎中文域指令自动拼接**：Word / WPS 编辑中文字段时经常把 `MERGEFIELD "权利人"` 拆散到 3–5 个 `<w:r><w:instrText>` 并混入 `&quot;` 实体；引擎按段落栈精确重组完整指令并保留目标 `<w:rPr>`（中文字体、字号、加粗、红字等样式 100% 原样继承）。
- **文本框与页眉页脚全覆盖**：支持正文、合并单元格表格（`gridSpan` / `vMerge`）、页眉（`word/header*.xml`）、页脚（`word/footer*.xml`）及 VML 文本框（`<w:txbxContent>`）内嵌套的 `MERGEFIELD`。
- **原生页码域与嵌套条件域保护**：页脚 `PAGE` / `NUMPAGES` 原样保留；严格区分 `depth == 1` 最外层域指令，遇到 `{ IF { MERGEFIELD ... } ... }` 等不支持求值的复合条件域时**绝不误替换破坏原域**，自动告警并支持 `--strict-fields` 直接阻断发布。
- **生僻字与多行换行**：完整支持四字节 UTF-8 中文扩展生僻字（如 `𠮷`、`𪚥`、`喆`）、自动将 `\r\n`/`\n` 转为 Word `<w:br/>`、严格转义 `& < >` 并剥离非法 XML 1.0 控制字符。

### 2. 中文照片字段、VML/DrawingML 兼容与防串户安全机制
- **三种真实图框同场支持**：
  1. 传统 Office / WPS 嵌套 `INCLUDEPICTURE` + VML 图框（`<v:shape>` / `<v:imagedata>`）；
  2. 现代 Office DrawingML 内联图框（`<w:drawing>` / `<a:blip r:embed>`）；
  3. 模板中未插字段的空白图框按序自动绑定（自动排除 `<v:textbox>` 防误绑文本框；亦提供 `--disable-auto-bind-images` 保护公章/固定 Logo）。
- **中文表头与主键自动识别**：基于 `calamine 0.41` 高速直读 `.xlsx` / `.xls` / `.xlsb` / `.ods`，支持中文 Sheet 名或序号；自动识别 `照片` / `图片` / `相片` / `影像` / `图像` 列，主键默认优先匹配 `房屋编号` / `KTBM` / `编号` / `档案号` / `档案编号`；**对模板/文件名/子目录引用的重复中文表头直接报错拦截**，绝不静默取左列。
- **防串户严格匹配（`lazy` / `strict` / `off`）**：
  - `lazy` 回退查图采用按 `_` / 空格**精确分段匹配完整编号**与**数字边界槽位匹配**（自动忽略已作为编号命中的分段），彻底杜绝短编号 `CASE12` 串 `CASE123`、数字编号 `1` 串 `照片1`、连字符编号 `A-01` 串 `A-01-02`、以及单张图污染多个槽位；多候选冲突显式记为 `歧义匹配` 而不瞎猜。
  - 生产必填照片支持 `--image-lookup-mode strict --fail-on-missing-image`，缺图即标失败退出码 `2`。
- **合法透明占位图（兼容 Word & Aspose.Words PDF）**：内置经 IEEE CRC-32 与解码双校验的 68 字节 1×1 RGBA 透明 PNG 占位图，缺图保版式且下游转 PDF 无红叉。

### 3. 中文路径清洗、UTF-8 BOM 报表与 Windows 安全交付
- **中文多级子目录与路径安全**：`--subfolders` 原生支持中文逗号 `，` 以及 `,` / `/` / `\` / `>` 分隔（如 `"镇名，村名"`）；自动清洗权利人含 `/`、`:`、`*` 等非法文件名字符（防止 `/` 被误当路径截断），防御 Windows 保留设备名（`CON`/`NUL`/`PRN` 等），并在 Windows 大小写不敏感规则下对同批次撞名自动追加 `_2` 防并行写冲突。
- **Excel 直开不乱码的中文审计报表**：`邮件合并失败详情.csv` 与 `邮件合并图片检查.csv` 统一写入 **UTF-8 BOM**，Windows Excel 双击直开零乱码；图片报表分离统计 `real_images`（真图数）、`placeholder_images`（占位图数）与实际扫描得到的 `mergefield_left`。
- **安全失败重跑与原子写盘**：`--retry-failures` 保留原始 `sequence`、原分片编号与原目标文件名（如 `同名_2.docx`），不会重排覆写已成功文档；覆盖旧文件或写归档 ZIP 采用同目录临时文件原子替换；`--output-zip` 遇到任意失败记录绝不覆盖已有完整 ZIP，并禁止用失败子集覆盖已有完整 ZIP。

### 4. 极致性能架构（为什么能跑 1–2 万份/秒）
1. **单次模板预编译**：启动时仅解析 1 次 XML，将字段编译为 `O(1)` 整数列索引的扁平字节段数组，批处理阶段**零 XML 解析、零 XPath、零 DOM、零 `HashMap` 查找**。
2. **ZIP 零重压缩直拷**：模板整包常驻内存，每个 Rayon 线程复用 `ZipArchive` 与输出缓冲，未改动的 `styles.xml`、`theme1.xml`、`fontTable.xml`、`numbering.xml` 通过 `ZipWriter::raw_copy_file` 直接按原压缩字节流拷贝。
3. **SIMD 轻度压缩**：修改后的 XML 使用纯 Rust `zlib-rs` SIMD Level 1 压缩（相比不压缩减少 ~75% 磁盘写入且实测更快）；JPG/PNG/GIF 照片走 `Stored` 零压缩直写，叠加 256 MB 重复图片有界缓存。
4. **绕过 Windows NTFS 万级小文件目录锁**：
   - **`--output-zip`（推荐）**：32 核并行内存合成 + 有界通道（128）流式直写 1 个归档 `.zip`（内部 `.docx` 走 `Stored` 零二次压缩），20,000 份文档只需 **1 次 NTFS `CreateFile`**。
   - **`--subfolders` / `--shard-size`**：散文件落盘时将文件打散到多目录，缓解 NTFS 单目录 B 树锁争用。

---

## 快速开始

### 构建与测试

需要 Rust 工具链（`rustc >= 1.85`，Rust Edition 2024）：

```powershell
# 1. 静态检查（零告警）与单元测试（9/9）
cargo clippy --all-targets -- -D warnings
cargo test

# 2. 编译 Release 单文件（target\release\mailmerge-rs.exe，约 4.4 MB）
cargo build --release

# 3. 可选：运行 16 项端到端对抗回归探针（需 Python 3 + openpyxl + Pillow + python-calamine）
python tests/regression_13_probes.py
```

### 常用命令

#### 1. 模板与台账预检（JSON 输出字段、图片槽位、重复表头、不支持嵌套域）

```powershell
.\target\release\mailmerge-rs.exe `
  --template "samples\complex\复杂兼容性测试模板.docx" `
  --xlsx "samples\complex\复杂测试台账.xlsx" `
  --inspect
```

#### 2. 单包 ZIP 极速归档（5,000+ 份首选，保留多级目录结构）

```powershell
.\target\release\mailmerge-rs.exe `
  --template "samples\complex\复杂兼容性测试模板.docx" `
  --xlsx "samples\complex\复杂测试台账.xlsx" `
  --output-zip ".\out\核查档案.zip" `
  --subfolders "镇名,村名" `
  --filename "{档案编号}_{权利人}.docx" `
  --id-field "档案编号" `
  --image-lookup-mode lazy `
  --overwrite
```

#### 3. 生产严格模式（散文件分目录 + 必填照片校验 + 嵌套 IF 拦截 + 保护固定 Logo）

```powershell
.\target\release\mailmerge-rs.exe `
  --template "模板.docx" `
  --xlsx "台账.xlsx" `
  --output ".\out\docx" `
  --subfolders "镇名,村名" `
  --filename "{档案编号}_{权利人}.docx" `
  --image-lookup-mode strict `
  --disable-auto-bind-images `
  --fail-on-missing-image `
  --strict-fields `
  --json-summary -
```

#### 4. 失败记录安全重跑与自动分片

```powershell
# 无业务分组列时自动按每 500 份分目录（batch_0001/ ...）
.\target\release\mailmerge-rs.exe `
  --template "模板.docx" --xlsx "台账.xlsx" --output ".\out\docx" `
  --shard-size 500 --filename "{档案编号}.docx" --image-lookup-mode off --overwrite

# 仅重跑失败记录（自动保留原序号、原分片与原目标文件名）
.\target\release\mailmerge-rs.exe `
  --template "模板.docx" --xlsx "台账.xlsx" --output ".\out\docx" `
  --retry-failures ".\out\docx\邮件合并失败详情.csv" --overwrite
```

---

## CLI 参数完整清单

| 参数 | 默认值 | 说明 |
| --- | --- | --- |
| `--template <PATH>` | *(必填)* | Word `.docx` 模板路径 |
| `--xlsx <PATH>` | *(必填)* | Excel 数据源（`.xlsx` / `.xls` / `.xlsb` / `.ods`），引用重复表头列时报错退出 |
| `--output <DIR>` | 无 | 散文件输出根目录（与 `--output-zip` 互斥） |
| `--output-zip <FILE.zip>` | 无 | 单包归档 `.zip` 输出路径（原子写入，与 `--output`、`--no-write` 互斥） |
| `--sheet <NAME\|IDX>` | 第 1 个 Sheet | 工作表名称或 0-based 序号 |
| `--filename <PATTERN>` | `{序号}.docx` | 文件名模板，支持任意 Excel 列名及 `{序号}`/`{index}`、`{行号}`/`{row}` |
| `--subfolders <COLS>` | 空 | 多级子目录字段，支持 `,` / `，` / `/` / `\` / `>` 分隔（散文件与单包 ZIP 均生效） |
| `--shard-size <N>` | `0`（关闭） | 未设 `--subfolders` 时按固定数量自动分入 `batch_0001/` |
| `--map <TPL=COL>` | 无 | 模板字段到 Excel 列名映射，可多次传入（同时作用于文本和图片字段） |
| `--filter-col <COL>` | 无 | 精确筛选列名 |
| `--filter-val <VAL>` | 空 | 精确筛选匹配值 |
| `--retry-failures <CSV>` | 无 | 只重跑失败日志中的 `excel_row`，保留原序号与原目标文件名 |
| `--id-field <COL>` | 自动选择 | 照片懒加载回退主键列（默认优先 `房屋编号`/`KTBM`/`编号`/`档案号`/`档案编号`） |
| `--photo-root <DIR>` | `<xlsx同目录>/照片` | 照片根目录 |
| `--image-lookup-mode` | `lazy` | `lazy`（缺图时按分段完整编号+槽位回退）、`strict`（只用 Excel 路径）、`off`（彻底跳过图片处理） |
| `--disable-auto-bind-images` | `false` | 禁用无标记空白图框自动按序绑定（保护固定 Logo / 公章） |
| `--fail-on-missing-image` | `false` | 图片缺失或歧义匹配时将对应记录标记为失败（退出码 `2`） |
| `--strict-fields` | `false` | 模板含不支持求值的嵌套复合域（如 `IF` 内含 `MERGEFIELD`）时中止（退出码 `1`） |
| `--workers <N>` | `0`（全核） | Rayon 并行线程数 |
| `--compression <0..9>` | `1` | 修改后 XML 压缩级别（`1` 为 `zlib-rs` SIMD 极速默认，`0` 不压缩） |
| `--image-cache-mb <MB>` | `256` | 重复图片有界内存缓存上限 |
| `--limit <N>` | 无 | 仅处理前 `N` 条记录（在筛选/失败重跑之后生效；`0` 表示输出 0 条） |
| `--overwrite` | `false` | 覆盖磁盘已有同名文件（覆盖旧文件走原子临时文件替换；同批次撞名自动 `_2` 去重） |
| `--inspect` | `false` | 输出模板字段、图片槽位、不支持嵌套域、重复表头与缺失字段 JSON |
| `--preview <N>` | 无 | 仅预览前 `N` 条输出路径 |
| `--json-summary <PATH\|->` | 无 | 输出结构化运行统计 JSON（含端到端吞吐 `end_to_end_docs_per_sec` 与内部合并吞吐 `docs_per_sec`） |
| `--no-write` | `false` | 纯内存压测模式（不落盘，与 `--output-zip` 互斥） |

### 退出码

- `0`：全部成功（或 `--inspect` / `--preview` 正常结束）
- `1`：启动参数、模板校验、重复表头、严格嵌套域拦截或致命 I/O 错误
- `2`：批量执行完毕但存在部分单条记录失败（详情见 `邮件合并失败详情.csv`）

---

## 性能实测摘要

测试环境：AMD Ryzen 9 7950X（16 核 32 线程）+ NVMe SSD，Windows x64，32 线程，`--compression 1`，纯文本关闭图片查找。完整独立复测、跨软件渲染（Word / Aspose / Rust PDF）与已知边界见 [AUDIT_AND_BENCHMARK_REPORT.md](AUDIT_AND_BENCHMARK_REPORT.md)。

| 数据集与模式 | 端到端墙钟耗时 | 端到端吞吐（份/秒） | 输出大小 |
| --- | ---: | ---: | ---: |
| 真实业务 1 页 × 2,925 份 · 单包 ZIP（`--output-zip`） | **0.17–0.24 s** | **12,000–17,000** | 46.7 MiB |
| 真实业务 1 页 × 2,925 份 · 自动分片（`--shard-size 200`） | **0.33–0.46 s** | **6,300–8,800** | 46.4 MiB |
| 重型 20 页（440 字段）× 20,000 份 · 单包 ZIP（`--output-zip`） | **0.89–1.10 s** | **18,200–22,400** | 181.3 MiB |
| 重型 20 页（440 字段）× 20,000 份 · 镇村分目录（100 目录） | **3.12–3.28 s** | **6,100–6,400** | 179.5 MiB |
| 重型 20 页（440 字段）× 20,000 份 · 单目录平铺 | **4.18–5.38 s** | **3,700–4,800** | 179.5 MiB |

---

## 源码仓库洁净说明

- 本仓库仅包含 Rust 源码（`src/`）、单元测试、16 项对抗回归脚本（`tests/`）、全合成脱敏演示样本（`samples/`）与文档；
- 编译缓存 `target/`、预编译二进制 `bin/`、临时归档 `*.zip` 与缓存目录已通过 `.gitignore` 排除，不纳入版本库；
- 随附演示脚本与样本均已彻底脱敏，不含任何真实个人姓名、身份证号、联系电话或历史业务台账数据。

## License

[MIT](LICENSE)
