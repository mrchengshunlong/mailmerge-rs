# mailmerge-rs v0.2.1 架构说明、独立评审整改验收与压测报告

- **项目路径**：`mailmerge-rs/`（发布二进制：`bin/mailmerge-rs.exe`，`4.42 MB`）
- **版本**：`v0.2.1`（Rust Edition 2024，`rustc 1.98.1`，源码 5 个模块共 ~3,200 行，无冗余依赖）
- **静态检查与测试**：`cargo clippy --all-targets -- -D warnings` **0 告警**；`cargo test` **9/9 通过（0.01s）**；16 项对抗回归探针（`tests/regression_13_probes.py`，含 v0.2.0 复测新发现的 3 个 P0：`suffix_retry` 同名重跑、`--output-zip` 失败/子集防覆、纯数字/连字符编号精确分段防串户）**全量通过**。

---

## 一、针对独立评审报告（2026-12-26）全部阻断项与 P1 项的逐条闭环

本版本针对 `mailmerge-rs_独立评估报告_20261226` 指出的 **4 个 P0 阻断项 + 1 个损坏内置 PNG + 6 个 P1 问题 + 23 条 Clippy 提示 + 演示模板 VML 路径缺陷** 进行了逐一修复与自动化回归验证：

| 原评审项 | 级别 | 修复位置与方案 | 回归验证结果 |
| --- | --- | --- | --- |
| 1. 失败重跑重排 `sequence` 覆盖已有档案 | **P0** | `src/engine.rs`：`--retry-failures` 解析失败 CSV 中的原始 `sequence` 并**保留原序号与原分片**，不再从 1 重排；重跑全成功后自动清理陈旧 `邮件合并失败详情.csv` | `P0-1`: 阻塞 `00002.docx` 重跑不碰 `00001.docx(甲)`；解除阻塞后准确写出 `00002.docx(乙)` 并清除旧失败 CSV |
| 2. 照片编号前缀串户 + 单图污染全部槽位 | **P0** | `src/images.rs`：改为**边界感知完整编号匹配**（前后不可紧邻 ASCII 字母/数字）与数字边界槽位匹配；多槽位时严禁把唯一候选借给不匹配槽位，多候选歧义标为 `Ambiguous` 并记入 `missing_images` | `P0-2`/`P0-2b`: `CASE12` 面对 `CASE123_照片1.jpg` 得 0 真图 3 缺失；放 `CASE12_照片1.jpg` 仅填 `照片1`（`real_images=1, placeholder_images=2`） |
| 3. 嵌套 `IF` 条件域被替换为首个字段值 | **P0** | `src/template.rs`：分离 `outer_instr`（仅 `depth == 1`）与 `full_instr`；仅最外层命令为 `MERGEFIELD` 且 `max_depth == 1` 才做文本替换；`IF` 等复合域**整段原样保留**并记录至 `unsupported_nested_fields`，新增 `--strict-fields` 直接拦截 | `P0-3`: 输出文档保留完整 `IF` 指令并写入 `unsupported_nested_fields`；加 `--strict-fields` 退出码 `1` 阻止发布 |
| 4. `--no-write` 与 `--output-zip` 同传仍写盘 + 非原子写盘 | **P0** | `src/main.rs` 声明 `conflicts_with` 互斥；`src/engine.rs` 将 `no_write` 置于分支首位；`--output-zip` 与 `--overwrite` 覆盖旧文件改为**同目录临时文件 + 原子替换** | `P0-4`: 同传立即非 0 退出且不产生任何 ZIP 文件 |
| 5. 内置 67 字节 `BLANK_PNG` IDAT CRC 损坏（Aspose 显示红叉） | **P0/资源** | `src/images.rs`：替换为经 `zlib` CRC-32 与 Pillow 解码双重校验的合法 **68 字节 1×1 RGBA 透明 PNG**，新增 Rust 单元测试逐块校验 IEEE CRC-32 | Aspose.Words .NET 导出 `DA2026003` 缺图槽位渲染为合法 `(1, 1)` 透明图，**红叉彻底消失** |
| 6. Excel 重复表头静默取左列 | **P1** | `src/excel.rs` 记录 `duplicate_headers`；`src/engine.rs` 凡模板/文件名/子目录/筛选/图片引用到重名表头直接报错（退出码 `1`） | `P1-duplicate_header_rejected`: 返回明确错误 `Excel 存在重复表头列` |
| 7. `--filter-col` + `--limit 0` 仍产出 1 条 | **P1** | `src/engine.rs` 与 `src/excel.rs` 在循环前显式处理 `limit == Some(0)` | `P1-filter_with_limit_0_and_1`: `--limit 0` 产出 0 份，`--limit 1` 产出 1 份 |
| 8. `--image-lookup-mode off` 仍报缺图 + 无标记图框可能误绑静态 Logo | **P1** | `src/template.rs` 传入 `TemplateCompileOptions { enable_images, auto_bind_unmarked_images }`；`off` 彻底跳过图片槽位与报表；新增 `--disable-auto-bind-images` 与 `--fail-on-missing-image` | `P1-image_lookup_mode_off_clean` / `P1-disable_auto_bind_protects_static_logos` / `P1-fail_on_missing_image_strict_exit2` 全部通过 |
| 9. 图片报表 `mergefield_left` 写死 0、占位图混入 `embedded_images` | **P1** | `src/engine.rs` 拆分为 `real_images` 与 `placeholder_images`，并从渲染后的 `xml_buf` 实测统计 `mergefield_left` | CSV 列精确区分 `real_images` / `placeholder_images` / `mergefield_left` |
| 10. 吞吐统计含失败行且缺端到端口径 | **P2** | `src/main.rs` 分子改用 `stats.ok`，同时输出**端到端吞吐 `end_to_end_docs_per_sec`** 与内部合并吞吐 `docs_per_sec` | CLI 与 `--json-summary` 均已双口径展示 |
| 11. 演示模板 `_x0000_t75` 缺 `<v:formulas>` 导致 Word PDF 丢图 | **演示模板** | `tests/create_complex_demo.py` 改为显式矩形路径 `m0,0l0,21600,21600,21600,21600,0xe` 并重新生成 `demo_complex/` | **Word PDF 导出 11/11**、**Aspose PDF 导出 11/11**（全部 `480×320` 源图完整呈现） |
| 12. 23 条 `cargo clippy` 风格与参数告警 | **代码质量** | 引入 `TemplateCompileOptions`、`CompileState`、`RenderContext`、`ImageCacheMap` 并合并嵌套 `if` | `cargo clippy --all-targets -- -D warnings` **0 告警通过** |

---

## 二、跨渲染器 PDF 实测对比（`v0.2.0` 修复后）

对 `demo_complex/输出结果/` 的 4 份复杂文档（共 12 个图片槽位，其中 11 张 480×320 真图 + 1 处故意缺图）分别使用本机 **Microsoft Word COM** 与 **Aspose.Words .NET** 导出 PDF 并用 `PyMuPDF` 逐页检查图像对象：

| 渲染引擎 | 480×320 真实照片渲染数 | `DA2026003` 缺图占位图尺寸 | 结论 |
| --- | ---: | --- | --- |
| **Microsoft Word COM (`ExportAsFixedFormat`)** | **11 / 11** | `(1, 1)` | 从 v0.1.0 的 4/11 恢复为 **11/11 全出图** |
| **Aspose.Words .NET** | **11 / 11** | `(1, 1)` | 透明占位图合法渲染，**无红叉** |

---

## 三、性能基准汇总（端到端墙钟口径 + 内部合并口径）

测试环境：AMD Ryzen 9 7950X（16 核 32 线程）+ NVMe SSD，Windows Defender 实时防护关闭，32 线程，`--compression 1`（`zlib-rs` SIMD）。

| 数据集与模式 | 端到端耗时 | 端到端吞吐（份/秒） | 内部合并吞吐（份/秒） | 备注 / 来源 |
| --- | ---: | ---: | ---: | --- |
| 真实业务 1 页 × 2,925 份 · 单包 ZIP（`v0.2.1` 复测） | **0.17–0.24 s** | **12,073–17,075** | 14,750–22,347 | 含读表 ~38 ms + 写 46.4 MB ZIP，无性能回退 |
| 真实业务 1 页 × 2,925 份 · 单包 ZIP（独立 3 轮中位数） | **0.1765–0.2362 s** | **12,386–16,569** | 14,644–26,891 | 14,625/14,625 字段全量核对通过 |
| 重型合成 20 页 × 20,000 份 · 单包 ZIP（独立 3 轮中位数） | **0.8929–1.0972 s** | **18,228–22,400** | 19,513–40,578 | 8,860,000/8,860,000 位置全量核对通过（181.32 MiB） |
| 重型合成 20 页 × 20,000 份 · 镇村分目录（独立 3 轮中位数） | **3.1218–3.2773 s** | **6,103–6,406** | 6,519–6,979 | 100 目录分目录实测 |
| 重型合成 20 页 × 20,000 份 · 单目录（独立 3 轮中位数） | **4.1771–5.3844 s** | **3,714–4,788** | 3,831–5,277 | 单目录平铺实测 |
| *对照：原 Python `mail_merge_core.py`（2,925 份单目录）* | *24.048 s* | *121.6* | — | 同机单轮基线（不同输出形态，仅供参考） |

> **容量规划建议**：大批量交付优先使用 `--output-zip`（稳定维持 **1.6–2.2 万份/秒端到端吞吐**）；散文件落盘在不同盘符与系统缓存状态下存在一定波动，规划容量时建议按端到端墙钟吞吐 **4,500–6,000 份/秒** 留足余量。

---

## 四、已知边界（保持透明）

1. **复合条件域不求值**：`IF` / `=SUM` / `SET` 等嵌套含 `MERGEFIELD` 的域已确保**绝不破坏原域**并明确告警（加 `--strict-fields` 直接拦截），但不内置 Word 脚本求值引擎。
2. **Excel 数值显示格式与无缓存公式**：`calamine` 读取的是单元格底层值与缓存结果——纯数值 `23` 带自定义格式 `000000` 会读成 `23`（编号类字段应在 Excel 中存为文本格式），未保存计算结果的公式单元格会读为空。
3. **仅一对一文档生成**：不支持表内动态增行（`merge_rows`）及页眉/页脚内嵌动态照片换图。
4. **单包 ZIP 写盘内存模型**：当前通道按 128 份限流，纯文本场景内存极低；若处理每份 15 MB 的海量高清原图且单包写出，建议后续按实测峰值内存决定是否引入按总字节数限流与缓冲区回收，以及可选的 SIMD 压图通道（`--resize-images`）。
