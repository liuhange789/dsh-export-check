# 交付体检（Export Check）— 发出去之前，看它会不会错版

在生成它的那台机器上完美无缺的 .docx，换一台机器打开可能就是断行位移、图片空白、目录页码还是旧的。交付体检直接读文件内部结构，在发送之前告诉你哪里会坏：缺字体、目录域未更新、媒体丢失、零字节图片、跨页断表、页边距超出纸张、公式错误。

## 安装

```bash
dsh plugin --profile web add dsh-export-check
```

装好之后直接用一句话问，或者敲斜杠命令：

- `/xcheck`  检查单个文件或目录
- 或者直接说需求，让模型调用工具

## 它给你什么

- 一条命令覆盖 .docx、.pptx、.xlsx、.pdf，也能批量扫一个目录。
- 结论精确到部件和字段：用了却没声明的字体、缓存成 #DIV/0! 的公式单元格、指向未打包文件的关系项。
- 只报告，不改文件：检查本身不会改变你即将发出去的东西。
- 损坏的压缩包直接拒收，不会半解析出假结论。

## 模型可调用的工具

| 工具 | 作用 | 风险 |
| --- | --- | --- |
| `export_check` | 检查单个文件，按严重度列出问题 | R0 read-only |
| `export_check_batch` | 批量检查目录下的办公文件 | R0 read-only |

## 你可以敲的命令

| 命令 | 作用 |
| --- | --- |
| `/xcheck` | 检查单个文件或目录 |

## 实际输出长这样

```text
1 critical · 2 high · 2 medium · 1 low

[CRITICAL] X005 — Margins are wider than the page
Left plus right margin exceeds the page width, so the text area is negative. Printers clip the body or refuse the job.
  - `page 210 mm wide`
  - `left 212 mm + right 212 mm`
  - `content -213 mm`
  fix: Reduce the margins to at least fit one character per line.

[HIGH] X002 — A relationship points at a file that is not in the package
  - `word/_rels/document.xml.rels → Target="media/image1.png"`
  fix: Re-insert the image or chart in the source document and export again.
```

## 兼容性

- `dsh` >= 0.2.2-rc.5 < 0.3.0，实测版本 0.2.2-rc.5；Node >= 20。
- 以 DSH bundle 形式发布（`dsh.bundle.patch` + `cordis.patch.yml`），`--dump-config` 里能看到 `# == dsh-export-check` 这一层。
- MIT。不要账号、不发遥测、没有后端、也不要求自己的 API key：用 DSH 已配好的模型。

## 安全与数据

只读你指定的文件，不写任何内容。不联网。

## 限制

它检查结构，不评判审美：排版好不好看仍然是你的事。字体是否可用只看包内声明，所以"我这台机器上有"的字体会照样被报成未声明。

---

[English README](./README.md) · 其他插件：[dsh-doctor](../dsh-doctor) 等本套十件
