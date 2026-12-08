# Changelog

## 0.6.8

### 文档：诚实声明测试覆盖范围

- `README.md`「已知限制」首条新增「未经大量真实测试文档验证」：说明验证
  主要靠合成/最小 docx 的自动化门禁加少量真实文档人工对照，没有在大规模、
  多来源真实文档语料上批量回归；提醒以「公式与文字内容 100% 正确」为第一
  目标、交付前人工抽查，校验器 PASS 不等于语义逐字正确。
- `skills/docx2md/SKILL.md`「八、交付前清单」补对应核对项，让 Agent 交付前
  明确记住这条边界。

## 0.6.7

### 文档：把 .doc 的边界与「不经 Office」的取舍讲清楚

纯文档/文案补丁：无功能改动、无 Python 逻辑改动。上一版把「只吃 .docx」
一句话带过，容易让人误以为绕开 Office 也能无损转换；本版把边界写实。

- `README.md`「已知限制」补充旧 `.doc` 预处理：
  保真路线必须经 Office 套件（Word / WPS 图形界面，或
  `soffice --headless --convert-to docx` 这一 LibreOffice 命令行）；
  不经 Office 只能用 antiword / catdoc / word-extractor 抽纯文本，
  公式 / 表格 / 图片会丢，这类文本可直接写成 `.md`，无需再过本工具。
- `skills/docx2md/SKILL.md`「第 0 步」同步上述两条路线，并要求 Agent
  在用户明确不走 Office 时先说明「没有不经 Office 且无损的 .doc 转换」。
- `lib/index.js` 的 `.doc` 报错文案从「请先用 Word/WPS 另存」扩成三条
  可执行指引（Office 另存 / LibreOffice 命令行 / 纯文本抽取），
  工具层冒烟已验证新文案含全部要点。
- 版本 0.6.7；README 安装示例同步到 0.6.7。

### 跨平台健壮性（核查整改）

- `py/canvas.py` 的 `_browsers()` 补原生 Windows 安装路径：从
  `ProgramFiles(x86)` / `ProgramFiles` / `LOCALAPPDATA` 派生 Edge / Chrome 位置；
  旧版只查 PATH 与 WSL / macOS 硬编码路径，原生 Windows 上 `where msedge` 无命中
  → 画布渲染恒「找不到无头浏览器」。同时补 Linux 标准位置、按
  `normcase(abspath)` 去重保序。
- `.github/workflows/ci.yml` 改 Ubuntu / Windows / macOS 三平台矩阵（`shell: bash`
  保证各平台脚本一致）；新增 `test/browser_probe.py` 用模拟 Program Files 路径
  回归浏览器探测，任何平台都能确定性复现该缺陷。Windows job 补
  `PYTHONUTF8=1` / `PYTHONIOENCODING=utf-8`，避免裸跑测试脚本打印中文标题时
  默认 cp1252 抛 `UnicodeEncodeError`（插件自身路径已由 `lib/index.js` 的
  `pyEnv()` 钉死 UTF-8，这里只是给 CI 补齐同样环境）。
- `test/pack.mjs` 的 tarball 解包不再依赖系统 `tar`：GNU tar 把 `C:\...tgz`
  当 `host:path`、bsdtar 不认 `--force-local`，两者无法兼顾；改用 Node 内置
  `zlib.gunzipSync` + 手写 tar header 解析，跨平台零依赖并拦截 `../` 路径穿越；
  探针模块路径改 `pathToFileURL`，避免 Windows 拼出非法 `file://` URL。

## 0.6.6

### 发布链路：首次由 GitHub Actions 产出 npm provenance 签名

纯文档/版本补丁，无代码改动。用途是端到端验证 `.github/workflows/publish.yml`：
把发布从本机移到 GitHub-hosted runner，由 npm 用 GitHub OIDC 生成 Sigstore
provenance 证明并写入透明日志（0.6.5 是本机发布、无 OIDC，故未签名）。

- 版本 0.6.6；README 安装示例同步到 0.6.6。
- `publish.yml` 在 Release published 时触发：先跑 `test/pack.mjs` 门禁，再
  `npm publish --provenance --access public`（`permissions: id-token: write`
  + `secrets.NPM_TOKEN` + `publishConfig.provenance: true`）。
- 本次 tarball 由 CI 发布，Release 附带的 `.tgz` 为本地 `npm pack` 的同一份
  （仅作固定下载链接，实际签名以 npm registry 的 attestation 为准）。

## 0.6.5

### 稳定性、正确性与发布自动化（代码审查整改）

把一轮完整代码审查的发现按严重度落地，涉及宿主层、Python 提取/构建链路、
测试与文档契约、发布基建。**无新增第三方依赖，无新增 `py/` 文件**（tarball
仍恰好 20 个文件）。

**宿主层（`lib/`）**

- Python 探测改为逐个候选实测：Windows 上先看 `python` 再看 `python3`，
  并用 `-c` 探针排除 WindowsApps 存根（以前命中存根就永远退化到 uvx）。
- 依赖集合对齐实际 import：`olefile` 是唯一硬依赖；`pypdf` 是 README/SKILL
  明示的「预留、当前未使用」，从探针与 `pip install` 提示里移除；`pillow`
  补进 uvx 注入列表，让无 LibreOffice 机器的 WMF/EMF 兜底渲染真正可用。
- 超时清理改为整棵进程树（POSIX `detached` + 进程组 SIGKILL / Windows
  `taskkill /T /F`），不再遗留 soffice、PowerShell、无头 Edge 孤儿进程。
- 子进程输出加上限（8 MiB）；非法 UTF-8 与输出截断改以 `warnings[]` 随结果
  回传，不再静默带着损坏的中文继续。`extractJson` 改为逐个配平候选括号，
  不再被 stdout 尾部告警里的 `]` / `}` 切错。
- 默认值收敛到单一 `DEFAULT_CONFIG`；文件扩展名改用 `extname(basename(src))`；
  `cleanup` 加归属校验（须同时有 `paras.json` + `eq_index.json`，且拒绝根目录
  与家目录）才允许删 `media/` / `png/`；工具参数校验补全递归校验与
  `additionalProperties: false`。

**Python 链路（`py/`）**

- `read_rels` 统一抽到 `docxfile.py`：按 XML 属性读取 Relationship，不再依赖
  `Id` 在 `Target` 之前的正则（OOXML 合法的属性反序会让整批关系静默丢失）。
  `rich.read_rels` 保留 `TargetMode="External"` 外链，超链接不丢。
- `pair_ole_previews` 统一抽到 `docxfile.py`：`inspect` 与 `extract` 共用同一把
  尺子（ShapeID 精确配对优先、下标回退标 `ordinal`）。以前 `inspect` 用纯下标，
  在 145 公式文档里把 10 个公式的预览图配成了程序截图/三维图且不报错；现在
  两工具口径必然一致，并新增 `formulas_preview_unverified` 计数。
- `open_docx` 加解压炸弹三闸（单文件 64 MiB / 压缩比 200:1 / 累计 256 MiB），
  所有早退分支补 `z.close()`；`eq_stream` 的 `OleFileIO` 构造失败也能安全收尾。
- OMML 转写：`\%` 不再被反转义（裸 `%` 是 LaTeX 注释符会吞行）、读
  `m:sepChr` 自定义分隔符、支持 `b`/`i` 数学样式。
- 图片占位去重提升到全流程级；`names` 改 `set`；`styles.xml` / `numbering.xml`
  按 `z` 缓存解析结果；`blocks.json` 补进 stale 清理表；降级事件写进
  `summary.warnings` 随 JSON 回传（宿主此前看不到）。

**测试与文档契约**

- `run-all.sh` 补 `set -o pipefail`，修掉「被测脚本 FAIL 被 `tail` 的 0 掩盖」
  （此前 CI 退出码近乎恒 0）；`python3` / `/tmp` 硬编码改环境变量与
  `mkdtemp`，Windows 可跑通；`expectFormulas` 三处统一为 `formulas_total`。
- 新增无条件的工具层端到端 `test/tool-e2e.mjs`（内嵌合成 docx，属性反序
  rels + External 超链接 + 图片），干净 clone 不再零覆盖。
- README 补齐 `docx2md_build` 全部 9 个参数、T1–T14 范围、包内绝对链接；
  SKILL.md 的 `expectFormulas` 口径修正。

**发布基建**

- `prepack`（`test/prepack.mjs`）：静态门禁，所有输出走 stderr（否则污染
  `npm pack --json`），且绝不调用 `npm pack` 自身（会无限递归）。
- `publishConfig.provenance: true` + `.github/workflows/publish.yml`
  （`id-token: write` + `npm publish --provenance`）与 `.github/workflows/ci.yml`
  （环境无关精选组，避开需渲染引擎的画布 e2e）。

## 0.6.4

### 文档：README 安装示例改用官方 npm 包

把 `## 安装` 的主路径从 `file:` / `github:` 本地开发示例改为官方 npm 包
`dsh-docx2md@0.6.4`（另附 `dsh plugin add` 与 GitHub Release tarball 两种备选）；
「声明的两处」的 dependencies 改为 npm 版本号；`file:` / `github:` 流程完整保留到
明确标注的「本地开发（从源码安装）」小节（约 700 行的更新 / sync-check 文档仍围绕
它展开，不能删）；补上 npm 版本的更新与卸载说明。

本版本**无代码改动**，仅同步包内 README —— 使 `npm install dsh-docx2md` 下载到的
README 与仓库 main 分支一致。

## 0.6.3

### 三类排版信号还原 + 两类公式转写缺陷探测器

用户肉眼扫转换稿连报五例：「一般位错密度演化方程」应居中蓝色却只剩加粗、
「推广到一般情况」下那条公式原文三行被并成一行、正文段首应有两字缩进、
蓝色标题渲染出来连边显示 `**`、文档大标题不居中。共性根因不是解析错误，
而是**读取阶段就没读**（docstyle 只取 style/marker/bold 三项）与
**输出阶段格式打架**（Markdown 的 `**` 在 HTML 标签里不再被解析）。

- **居中 / 颜色 / 首行缩进**：`docstyle.paragraph_marks` 增读 `w:jc`、
  `w:color`、`w:ind`；`jc` 沿样式链继承（大标题的居中写在 `Title` 样式
  里，段落自己根本没有 `<w:jc>`）。`build` 落成 `<p align>` / `<hN align>`
  / `<span style="color:…">` / U+3000×字数。`firstLineChars=50` 是 Word
  的编号悬挂（半个字），折成 0——否则每个 `i)` 标题都多两个空格。
- **字宽不再写死**：`firstLine`（twip）换算成字数必须除以**该文档自己的**
  全角字宽；`default_char_twip()` 从 docDefaults/Normal 的 `<w:sz>` 推得，
  随 docstruct 逐段带出。写死 210（10.5pt）在 16pt 文档上会把 2 字缩进
  算成 3 字。
- **T13 多行公式被并成一行**：预览图行高自标定（普通无大算符单行的中位
  高度），主证据是转写里残留的 `\quad`/`\qquad` 分行痕迹；build 端自动
  拆回 `aligned`。真机 145 公式命中 14 条，逐张渲染真值核对全对；
  `α=∑ρ_b b` 这类被大 ∑ 撑高的真单行由"必须有分行痕迹"排除。
- **T14 转写漏内容**：像素密度判据（图宽 ÷ 字形数 > 全体中位 6 倍）。
  抓出 oleObject139——一条 1109×43 的中文+公式混排说明带只转写了末尾
  `\sigma_{zz}`（连下标都错）。已按 8000px 渲染逐段读回全文。
- **EMF 破图**：standalone 插图此前不参与 EMF→PNG 渲染（只有画布媒体
  渲），md 引用 `media/image135.emf` 在浏览器里是破图标。extract 补
  第 3b 步：只渲正文真引用到的那几张。
- **居中+加粗=小节标签**成为一等标题规则；题注（Figure 1 / 表 2 / 式 3）
  由共用的 `_is_caption` 在两条规则里同时挡掉（英文论文题注恰好也是
  居中加粗）；一组相邻居的标签同级不递增（此前逐条 +1 会一路掉到 h6）。
- **收尾 `.strip()` 吃掉首段缩进**：Python 把 U+3000 也算空白，以缩进
  正文开头的文档会被削掉；改 `strip("\n")`。真机文档恰好以标题开头，
  合成语料探针才把它撞出来。
- MCP 层 `docx2md_build` 给 validate 补传 `--media`/`--latex`；缺 media
  时以 `result.rowCheck` 显式报告 T13/T14 被跳过，不再静默通过。

测试：`parafmt_e2e`（排版信号端到端 + 16pt 文档 + 题注/同级断言）、
`detector_portability`（预览图 0.5×–4× 等比缩放，命中集合不变；T14
合法/漏转余量 15 倍）、`corpus_probe`（英文论文/中文学位论文/无
styles.xml/混合强调/字符缩进五形态观察）。run-all 18 组全绿；真机重跑
PASS 0 错 0 警。

已知边界：不带句末标点的居中强调句（「注意：这句只是强调」）仍会被
当成标题——不加该规则则六条蓝标题退化，两害相权后的取舍。

## 0.6.2

### 图版排列错乱（"图排列不对"）

用户报告 ii)、v) 两节「后的图排列不对」。

根因不是图片丢了，而是**排列丢了**：这两节的图不是一张张独立插图，而是
一个图版——3 列 × 2 行，每个格子下面压着一个公式标签。docx 里有**两份**
表示：

- `mc:Choice` → DrawingML `wpc`（wordprocessingCanvas），每个 `pic` 带
  `a:off` / `a:ext` **绝对坐标**；
- `mc:Fallback` → VML `v:group`，只有 `v:imagedata` 的**顺序**。

旧实现只按顺序逐张抽取（读的是 Fallback），于是「3 列 2 行」被压成
「6 行竖排」，公式标签与格子脱钩——图都在，但读者看不出它们是网格。

#### 新增 DrawingML 画布支持（`py/canvas.py`）

- `is_drawing_canvas(el)`：`wpc` 且含 **2 张以上** `pic` 才算画布。
  只包一张图的 `wpc` 是普通插图容器，逐张抽取更灵活（可单独替换/删除）。
- `drawing_canvas_svg(wpc, rel_map, workdir, extent)`：按每个 `pic` 的
  `a:off`/`a:ext` 精确定位，画布尺寸取外层 `wp:extent`（EMU → pt 除以 12700）。
- `_media_data_uri(fname, workdir)`：从 `media/`（EMF/WMF 优先用 `png/` 里
  渲染好的 PNG）读成 data URI 内嵌进 SVG。
- `render_drawing_canvas()` 复用同一套 `rasterize()`。

#### 扩宽 VML 画布判据

`is_canvas` 现在也认**多图按坐标排布的图版**（`media >= 2`）。之前只认
「有连线 / 有填充几何形状」，于是 ii) 那个 VML 图版（12 张图，无框无箭头）
被当成普通插图容器逐张抽出来，网格同样被压平。

#### 接入 `extract.py`

- `_walk` 新增 `wpc` 分支：整块渲染后短路，`mc:Fallback` 那份不会被重复走到
  （`rich.py` 只挑 `Choice`），所以同一张图版只出 1 个占位。
- 画布预抽取媒体时同时扫 `a:blip`（wpc 的图不在 `v:imagedata` 上）。

#### 实测（真实文档）

画布从 2 块增至 **6 块**（2 流程图 + 4 图版），`canvases_rendered 6/6`，
`figures` 24 → 4（网格不再被拆成散图），`formulas_canvas` 14 → 20。
`validate --expect-formulas 145` → `错误 0 警告 0 PASS`。

`test/canvas_e2e.py` 增补 E 段 8 项断言（wpc 识别 / 单图不算画布 /
Choice 与 Fallback 不重复出图）。

## 0.6.1

### 修 0.6.0 里的四个画布 bug（都在真实文档上才暴露）

0.6.0 的 `test/canvas_e2e.py` 是合成文档，跑得过；但真实文档上画布还是坏的。
四个问题，每一个都**不报错**：

1. **画布 PNG 是 Edge 的「未找到文件」错误页。**
   `_to_windows_path()` 把 WSL 路径转成 `\\wsl.localhost\Ubuntu\...`，
   拼 `file:///` + 反斜杠换斜杠得到 `file://////wsl.localhost/...`（五个斜杠），
   Edge 认不出。修法：新增 `_file_url()`，UNC 走 `file://host/share/...`
   （两个斜杠，主机名在 authority 位置），盘符走 `file:///C:/...`，并做 URL 编码。

2. **「文件非空」被当成渲染成功。**
   错误页也是合法的 PNG——尺寸对、字节数非零、退出码 0。所以失败检测必须
   看**内容**：SVG 根加 `data-docx2md="canvas"`，截图时加 `--dump-dom`，
   DOM 里没有这个标记就判失败。实测把 URL 打坏后，新检测正确返回失败
   （旧检测会判成功）。

3. **超采样把画布画到了左上角四分之一。**
   `--window-size` 是 **CSS 像素**，2 倍超采样必须用
   `--force-device-scale-factor=2`，不能把 2 乘进 window-size。

4. **画布里的公式框是空的。**
   画布在第 1 步渲染，但媒体抽取和 EMF/WMF→PNG 在第 3、4 步——顺序反了，
   `_picture_data_uri()` 找不到文件，框里只剩白底。修法：渲染画布前先把
   画布**自己**引用的那十几张媒体抽出来并转成 PNG（不为此提前渲染全部 175 张）。

5. **相对 outDir 触发同一个 URL bug。**
   `docx2md_extract a.docx out` 传的是相对路径，`_to_windows_path` 原样返回，
   URL 又坏。修法：`scratch_dir` 一律 `abspath`。

6. **`is_canvas` 把「只装公式的文本框壳」当成画布。**
   判据从「有文字」改成「有连线 / 有填充几何形状 / 多图+标签」。
   纯文本框 `v:group` 不算画布，里面的公式照常占位（否则 `pict_ole_e2e`
   报「正文里少了 2 个公式占位符」——公式被画进图里，正文就没有占位符了）。

### 失败原因不再写死

`rasterize()` 改为返回 `(ok, reason)`，`render_canvas()` 原样透传。
此前不管什么原因失败，`summary.json` 都写「没有可用的无头浏览器」——
第 1 条那种 URL 错误因此被完全掩盖。

## 0.6.0

### 流程图（VML 画布）不再整块消失

用户报告：「"程序流程图"那部分图几乎全部没有了，只有图中的公式。」

流程图在 docx 里**不是一张图**，而是一个 `v:group` 画布，里面并排放着几十个
形状：圆角矩形（步骤框）、菱形（判断）、箭头（连线）、文本框（标签），以及
若干 OLE 公式（框里写的公式）。

旧实现只认 `v:imagedata`（真正的位图）和 OLE/OMML 公式，**所有非图片形状
一律不看**。后果是画布的骨架（框、菱形、箭头、标签）全部消失，只剩散落在
正文里的一串公式——读者看到一堆互不相干的公式，完全看不出那是一张流程图。
而且**不报错、不告警**：段落文字照常输出，校验器也查不出来。

这不是特例，是 OOXML 的标准结构之一。文字层无法表达「这些框怎么连」，
唯一忠实的表示是把整块画布画成一张图。

#### 新增 `py/canvas.py`

- `find_canvases(body)` 找出所有 `v:group`，并用 `_content_shapes()` 区分
  「真画布」（有框/菱形/箭头/文字标签）与「插图容器」（只有几张并排的位图，
  逐张抽取才是对的）。
- `canvas_svg()` 把 VML 几何翻译成 SVG：`coordsize`/`coordorigin` 坐标系、
  `spt` 形状语义（圆角矩形 / 菱形 / 箭头 / 文本框 / 连线）、填充与描边色、
  框内文字（多段落按行）、内嵌图片（转 data URI）。嵌套画布递归平移。
- `rasterize()` 用无头浏览器（Edge/Chrome）截图成 PNG。这是本机唯一能同时
  处理 SVG 文字、颜色和内嵌图片的栅格化路径。

#### 接入 `extract.py`

- 画布**整块**落成 `media/canvas*.png`，正文里是 `⟦EQ:fig:canvas1.png⟧`。
- 画布内的公式**不再单独占位**：它们已经画进那张图，再各自占位会让同一批
  公式出现两遍。`eq_index.json` 里这些行标 `in_canvas: true`。
  判据是 `OLEObject@ShapeID` 落在画布内的 `v:shape` 集合里——这是 Word 的
  真实结构：OLE 宿主对象在画布**外层**，预览 shape 在画布**内层**。
- `find_lost_placeholders` / `find_duplicated_placeholders` / `build.py` 的
  `known` 集合 / `validate.py` 的 T8 都排除 `in_canvas` 行。否则每次带流程图
  的文档都会报「缺 N 个公式」，而实际一个都不缺。
- 画布渲染**失败不静默**：`summary.json` 里 `canvases_rendered` 与
  `canvas_warning` 会明确指出哪一块、为什么失败。一块流程图消失比一张插图
  消失严重得多——它承载的是整章的逻辑关系。
- 画布登记进 `image_inventory.json`（`kind: "canvas"`），核对「图齐不齐」
  时能看到它，而不是只看到画布内部的零散图片。
- `build_report.json` 新增 `canvases` 与 `formulas_canvas` 两个计数。

#### 顺手修掉的三个问题

- **空 `v:imagedata` 吞掉文本框文字**：文本框和自选图形里有一个只写
  `o:title=""`、没有 `r:id` 的占位 `<v:imagedata/>`。把它当图片处理会整块
  `continue`，把框里的文字一并吞掉——实测流程图标题「VDDD3D程序结构图」和
  「t=t+dt」就是这样丢的。判据改成「有没有真正指向媒体文件的 rId」。
- **`media_dir` 定义晚于使用**：画布在第 1 步就要写 PNG，而 `media_dir` 到
  第 3 步才创建。提前到画布渲染之前。
- **画布渲染不用系统临时目录**：中间 SVG 写在 PNG 同目录、用完即删。本工具
  全程只在 `outDir` 内落文件，这样产物可追溯、可删除，也才过 hygiene 检查。

#### 测试

新增 `test/canvas_e2e.py`（合成 docx，手写 OOXML，不依赖 python-docx），
覆盖 20 项断言：画布识别、SVG 里确实有 polygon/rect/line/文字、extract 落成
图片占位、画布内公式不重复占位、`in_canvas` 标记（含读 MTEF 失败的异常分支）、
`media/canvas1.png` 存在、无临时文件残留、build 落成 `![图](...)` 引用。
接入 `test/run-all.sh` 第 7j 步。

真实文档（145 公式）实测：`canvases 2 / canvases_rendered 2`，
`formulas_canvas 14`，正文里两张流程图完整还原（框、菱形、箭头、标签、
框内公式都在），`validate --expect-formulas 145` PASS。

## 0.5.0

### 通用性：不再假设「正文 = 一串段落」（表格 / 列表 / 行内格式 / 超链接 / 脚注）

前几版的所有修复都建立在同一个隐含前提上：**正文就是 `body.iter(w:p)` 的
一串段落**。这个前提只在「没有表格、没有列表、没有行内格式」的文档上成立，
所以全部测试都是绿的；而它对任何一份真实 Word 文档都不成立。

实测一份只有 4 行 2 列的合成表格：转出的 Markdown 里没有表格，只有
「表头A / 表头B / 单元格1 / 单元格2」四行散段，行列关系彻底消失，**不报错、
不告警**。列表同理（`numPr` 的编号在 numbering.xml 里，正文干干净净），
行内加粗/斜体/删除线/上下标全部丢失，超链接只剩锚文本，脚注正文从未被读取。

这些都不是某份文档的特例，而是 OOXML 的**标准结构**。一个格式转换器必须
按实际结构遍历，而不是假设结构不存在。

#### 新增 `py/rich.py`：按 OOXML 块级结构读取

- `blocks(z, body, ctx)` 遍历 body 的**直接子元素**，按原始顺序产出
  `para` / `table` 块。段落与表格的交错顺序因此得以保住。
- `runs_of(p, ctx)` 逐 run 读行内格式：`w:b` 加粗、`w:i` 斜体、`w:u` 下划线、
  `w:strike`/`w:dstrike` 删除线、`w:vertAlign` 上下标、`w:hyperlink` 链接目标、
  `w:footnoteReference` 脚注正文。递归进 `w:ins` / `w:sdt` / `w:fldSimple`
  等内容控件外壳，不丢字。
- 修订删除 `w:del`：文字还在 XML 里，但不属于当前版本。保留成删除线 Run
  （可见、不冒充正文），而不是直接丢掉。
- `table_rows()` 读行列并处理 `gridSpan` / `vMerge` 合并。合并单元格在
  Markdown 里没有语法，降级方式是**留空**（GFM 语义即「沿用上一格」），
  **绝不复制内容**——复制会让同一段文字凭空出现两次。

#### `py/extract.py`：段落循环改为块循环

- 正文遍历从 `for p in body.iter(w:p)` 换成 `for b in rich.blocks(...)`。
  文本框里的段落仍按原逻辑排除（它们是流程图标签，不是正文段落），
  但**表格单元格的文字仍进 `paras`** 参与公式占位与计数，否则表里的公式
  会被判成「没出现过」。
- 新增 `blocks.json`：记录正文的真实结构（哪些是段落、哪些是表格、几行几列、
  每个格子归哪一行哪一列、行内格式、链接、脚注）。`paras.json` 保持原样，
  两者用 `para_from` / `para_to` 对齐。

#### `py/build.py`：渲染表格 / 列表 / 行内格式

- 按 `blocks.json` 的块顺序输出，段落与表格交替，顺序即原文顺序。
  没有 `blocks.json` 时退回纯段落模式（兼容旧产物）。
- `render_table()` 输出 GFM 表格：表头行 + 分隔行 + 数据行，单元格内的 `|`
  转义，合并列留空。
- `render_runs()` 还原行内语法：`**加粗**`、`*斜体*`、`<u>`、`~~删除~~`、
  `<sup>`/`<sub>`、`[文字](url)`、`[^fnN]` 脚注标记 + 文末集中列出。
- 列表按 `numPr` 输出 `1.` / `-`，有序无序分开。

#### 修复：`**应用公式   **` 这种强调标记根本不闭合（T12）

写 `render_runs` 时发现的一个**新**缺陷，与本次重构无关、一直存在：
docx 里整段加粗的 run 常带尾随空格（"由位错密度求塑性变形场，应用公式   "），
直接 `**%s**` 就生成 `**应用公式   **`。CommonMark 规定右定界符前面不能是
空白，这种写法**不能闭合**，渲染出来是字面星号——正文里凭空多出 `**`。
真实文档里有 5 处，校验器原来完全不查。

修法：`wrap()` 把首尾空白挪到标记外面（`**a**  ` 语义等价、渲染正确）。
校验器新增 **T12**：成对扫描 `**` / `*` 定界符，定界符内侧有空白就报错。
只做成对判断，避免把行首合法的 `**加粗**` 误报。

#### 新增 `test/generic_struct_e2e.py`（25 项断言）

用**合成 docx**（zipfile 直接拼 OOXML，不依赖 python-docx、不依赖任何真实
文档）钉死：表格行列对齐、表头识别、合并单元格不复制、列表有序/无序、
加粗/斜体/删除线/上下标/超链接/脚注全部落成对应 Markdown、段落与表格的
原始交错顺序不变。真实文档没有表格，拿它测不出这类回归——这正是为什么
之前的测试全绿而功能缺失。

已接入 `test/run-all.sh` 第 7i 步。

## 0.4.1

### 修复：测试步骤号跳号

`test/run-all.sh` 的步骤号从 13 跳到 15（缺 12、14），历史上删步骤时只改了
内容没重排编号。现在 1–18 连续：跨平台路径语义 12、临时目录 13、中文编码 14、
三处一致性 15、更新路径 16、发布前 17/18。编号会出现在测试失败信息里，
跳号会让人误以为有步骤被静默跳过。

## 0.4.0

### 修复：插图（示意图、流程图、结果图）在 Markdown 里完全消失（P0）

0.3.0 把「图片公式」这条路修通之后，剩下的一大类图片仍然被静默丢弃。
真实文档（145 个公式）里有 **29 张插图**：位错环示意图、程序流程图、
刃型位错应力场的三维曲面、位错湮灭与增殖的形变序列。转出的 Markdown 里
**一张都没有，连占位注释都没有**。这比缺公式更严重——公式至少还会被
校验器抓到，插图是无声蒸发。

三层根因，缺一层都修不好：

1. **提取阶段直接 `continue`**。`extract.py` 的正文循环认出插图后只往
   `image_inventory.json` 记一笔就跳过，从不往正文写占位符。
2. **判定用宽高比猜**。原来按「扁条状 = 公式图」分类，`v:group` 里的
   拼图子图（宽高比 1.11、高 2640px 的真结果图）会被判成公式图，而
   窄长的流程图块（宽高比 2.34、高 261px）反被判成插图。
3. **按容器整体判预览图**。同一个 `v:group` 里，公式预览 shape 与拼图
   子图共存，整棵跳过必然错杀。

修法：

- 分类改看结构不看形状：公式预览是带 `o:ole="t"` 且 `id` 命中
  `OLEObject@ShapeID` 的 `v:shape`，**逐张**判，不按容器整体判。
  `imgsize.py` 按 EMF/WMF/PNG/JPEG 文件头读真实像素尺寸（docx 里写的
  `style="width:..."` 在部分文档里是错的）。
- `extract.py` 给插图落 `⟦EQ:fig:image3.png⟧` 占位，`build.py` 落成
  `![图](media/image3.png)`（EMF/WMF 引用 `png/` 里渲染好的 PNG），
  独立成行、前后留空行。
- `validate.py` 新增 **T11：图片引用断链**——引用目标不存在即 FAIL。
  这是插图版的「不静默丢失」。

实测：29 张全部进正文，T11 通过，`![图](media/…)` 与 `media/` 一一对应。

### 修复：标题识别只认出 12/32（P1）

真实文档有 32 条标题，纯正则只认出 12 条。漏掉的 20 条全是「段落文字里
没有编号」的标题：

- **Word 自动编号**（`<w:numPr>`）：文档里写的是 `位错密度的演化方程`，
  屏幕显示 `iii) 位错密度的演化方程`——编号由 `numbering.xml` 现算，
  段落文字里一个字符都没有。
- **样式标题**（`pStyle=heading N` / `outlineLvl`）：文字跟正文一模一样。
- **只有加粗的小节标签**（`攀移力` / `线张力`）：无编号、无样式。

新增 `py/docstyle.py` 从 `styles.xml` / `numbering.xml` 读结构信号，
`extract` 落 `docstruct.json`，`build` 拿它补足：

- 样式级别优先取 `outlineLvl`（0 基，加 1 才是级别），其次看样式名。
- 自动编号按 `(numId, ilvl)` 在文档中的出现次序累加 `start`，**每份列表
  独立起算**（两份 `lowerRoman` 列表，第二份必须从 `i)` 开始而不是接成
  `v)`）。合成出的 `iii)` 会补回标题文字——这是保真，不是编造。
- 整段加粗的短标签（不超过 15 字）默认算标题，但要过一道判据：下一段
  必须是**正文**而不是公式。这条把 `位移场` / `应力场` 这类公式行标签
  挡住了（实测 11 个候选里剔掉 7 个假标题）。`--no-bold-headings` 可关。

实测：12 条 → 27 条（人工整理稿 32 条，差额是参考稿把摘要与附录也算作节）。

### 修复：公式块后无处安放的孤立标点（P2）

`$…$` 块级公式之后若紧跟着 `；` / `，`，原来会落成单独一行只含一个标点。
真实文档里出现 5 次。现在这类残句直接归零，并计入 `build` 返回值的
`orphan_punct_dropped`（不是静默丢，报告里有数）。

### 验证

- `./test/run-all.sh <145 公式文档>` 全绿（新增第 7h 步：标题结构信号）。
- 新增 `test/docstruct_e2e.py`：样式级别 / 自动编号合成 / 列表重起算 /
  加粗标签判别 / 结构信号失配时整体退回纯正则。
- 真实文档：929 行、公式 145/145、插图 29 张、标题 27 条、validate PASS
  （0 错 0 警）。

## 0.3.1

### 修复：画在流程图里的公式会静默消失（P0）

0.3.0 加入图片公式支持时，引入了一处回归：Word 画流程图时，公式可以嵌在
同一个 `w:pict` 的 `v:group` 里。那个 `pict` 既是「装着公式的画布」，又长得
像「公式的预览图」——里面同样有 `o:ole="t"` 的 `v:shape`。实现按「见
`o:ole="t"` 就算预览图」判断，于是整棵 `pict` 被跳过，里面的 `o:OLEObject`
一并被吞掉。

后果与 OMML、图片公式当初一样——**正文照常输出，不报错、不告警，只是公式
消失了**。实测在真实文档（145 个公式）里，3 个 `pict` 各装着 6–8 个公式，
共 **20 个公式无声消失**；校验器直到 build 阶段才对不上数（T8 FAIL），
那时原因已无从查证。

修法：

- `is_ole_preview` 先问一句「这个容器自己是不是公式的宿主」——装着
  `o:OLEObject` 的一律不算预览图。
- `extract.py` 不再整棵跳过容器：容器里既有公式又有图时，只把**图**那部分
  标记为已消费，公式节点留给自己生成占位符。
- 新增 `imgformula.holds_ole_formula()` 专门做这个区分。

### 修复：「像正文、其实不是」的三样东西被混为一谈（P0）

修完上面那处，又暴露出同一类问题的另外两面。Word 文档里有三样东西长得
像正文段落，其实不是：

| 东西 | 归属 | 去了哪 |
|---|---|---|
| 流程图文本框里的**标签文字** | 图的标注，不是正文 | `textbox_labels.json` |
| 流程图文本框里的**公式** | 图的**内容**，必须保留 | 归最外层段落，占位符留在正文 |
| 图片公式的**预览位图** | 公式的渲染图 | `media/` + `png/` |

原来的实现把它们当同一样东西，于是：

- **公式被数两遍**：公式住在文本框里时，外层段落与框内段落都能遍历到同一个
  `o:OLEObject`。`inspect` 报 4 个公式、`extract` 只产出 2 个占位符——
  调用方会以为丢了公式。
- **框里的公式被当成标签**：`textbox` 里的段落自己也是 `w:p`，逐个遍历会把它
  顶出来，于是框里的内容被记两遍。
- **标签污染正文**：「VDDD3D程序结构图」「结束」「输出应力、应变」这类流程图
  标签各自成了独立的正文段落，读者看到的是莫名其妙的碎片，段落数也与原文
  对不上。

修法（三条规则）：

1. **段落只数最外层的**——文本框里的段落另计在 `paragraphs_in_textbox`，
   口径与 `extract` 一致（两边以前差 15 段）。
2. **公式归最外层的段落**——按最近的 `w:p` 归属，公式会跟着嵌套段落一起被
   排除出正文，公式就这么丢了。
3. **文字与公式各归其位**——框里的文字进 `textbox_labels.json`（不丢，留痕
   供人核对），框里的公式留在正文占位符里。

### 修复：过期标题表会吞掉公式（P0）

`headings.json` 是**按段落序号**索引的人工确认表。段落序号随提取口径变化
（文本框段落被排除出正文：308 → 293），表就指错了段落——而指错的段落若
恰好是一个独占的公式段，**那条公式会被当成标题直接输出，公式凭空消失**。

实测踩过：旧表把「段落 271」标成 4 级标题，而那正是唯一一条
`oleObject139` 公式所在的段。build 不报错，validate 到 T8 才报 144 ≠ 145，
真正的错因（标题表过期）在报告里完全看不出来。

`build.py` 现在会检查：标题指向的段落里若含公式占位符，直接报错退出
（**退出码 3**），并提示重新 `--suggest` 生成。

### 修复：inspect 的段落上下文与 extract 对不上

`inspect` 的 `missing_preview_context` 报「这一段的文字是什么」，用于人工
判断缺图的公式该怎么处理。但它的 `para_texts` 直接遍历 `w:t`，把**文本框
里**的标签也捞了进来——于是 inspect 说「段落 257 的文字是『VDDD3D程序结构图
结束 t=t + dt输出应力、应变、位错密度等』」，而 extract 的 `paras.json` 里
同一段只有公式占位符。

同一个索引，两个工具各说各话。排查时很容易被当成「文档本来就这样」，
或者反过来以为 extract 漏了文字。

现在 `inspect` 用与 extract 同一把尺子取段落文字：只取**属于本段落**的
`w:t`，文本框里的文字不算本段的文字。

### 新增：提取阶段的自检——把「静默」变成「显式」

除修代码外，extract 多了一道闸：**`eq_index.json` 里每个公式，正文里都
必须有对应的 `⟦EQ:…⟧` 占位符**；对不上就报错退出，**退出码 4**，并打印少了
哪几个 stream。

| 退出码 | 含义 |
|---|---|
| 3 | 输入不是可读的 `.docx`（**用户的问题**） |
| 4 | 提取自检失败：索引里有公式、正文里没有占位符（**工具的问题**） |

3 和 4 分开是有意的：前者去查文档，后者去查「哪种容器把公式吞了」。

这条自检防的是整类问题，不只这一次。宁可当场停下并说清楚，也不要把缺口
一路带到 Markdown 里——那才是本插件最坏的一类失败。

### 测试

新增 `test/pict_ole_e2e.py`（7g）：合成「公式装在 `w:pict` 的 `v:group` 里」
与「公式装在文本框里」两种 docx，钉死八件事——占位符一个不少、示意图仍不进
正文、自检以退出码 4 拦下、端到端计数相符、**文本框内公式只占一次且标签不
进正文**、**inspect 与 extract 的段落口径一致**、**inspect 的上下文文字与
extract 一致（标签不混进去）**、**过期标题表被拒**。已验证该测试在修复前的
代码上**必然失败**（退出码 1），在修复后通过。

真实文档回归：145 公式全部恢复，Markdown 内公式集合与 LaTeX 表精确一一
对应（唯一值 136，重复 9 条，缺 0 多 0），`validate` PASS（0 错 0 警）。

## 0.3.0

### 新增：图片形式的公式——第三种载体，原则是「绝不静默丢」

截图粘贴、扫描页、从 PDF 拷贝进来的公式，在 docx 里就是一张位图
（`w:drawing` / `w:pict`），没有 MTEF、没有 XML 结构。此前行为与当年
OMML 的遭遇一样：**正文里静默消失**。实测构造的文档中，`由定义⟦图⟧可得结论`
提取后变成 `由定义可得结论`——不报错、不完整、看起来正常。

像素没有结构可解，工具无法「转换」它们。能做且必须做到的是：

- **inspect**：`formulas_image` 计数 + `image_formula_candidates` 清单
  （文件名、宽高比、所在段落文字）。形状启发式：行内、宽高比≥2.5、
  高≤120px（公式截图天然是扁条）。**候选不是结论**——行内小图标也会
  命中，证据全部给出，判断交人。
- **extract**：候选生成 `⟦EQ:img:文件名⟧` 占位（位置不丢），原件抽进
  `media/`；全部行内图片（含示意图）连形状证据写进 `image_inventory.json`。
- **build**：Agent 用 `"img:文件名"` 作键回填 LaTeX；**不回填也不丢**——
  落成可见的 `![图片公式 …](相对路径)` + 溯源注释。刻意不用纯 HTML 注释：
  注释渲染后看不见，等于公式换了种方式消失。stats 回报
  `image_placeholders` / `image_transcribed`。
- **validate**：T8 总数把图片引用计入（`image_formulas` 字段）；新增
  **T11**——图片引用断链判 FAIL（破图=公式又消失了）；图片公式不计 T9
  （它有合法出路：以图片形态存在）。

开发中实测修掉的两个漏：`a:blip` 在 drawingml/main 命名空间，按 `pic:`
找会让**所有 DrawingML 图片漏检**；OLE 预览图的排除只按 ShapeID 会漏
DrawingML 包裹的预览，只按容器嵌套会漏平级 run——两个检查并跑。

测试：`test/image_formula_e2e.py` 钉死「占位不静默丢 / 可见引用 /
转写替换 / T11 断链」四件事，接入 run-all（7f）。回归：OLE 真实文档
（145 公式，formulas_image=0 不误报）、OMML 套件、配对套件全过。

## 0.2.0

### 新增：支持 Word 原生公式（OMML）

docx 里的公式有两族，此前只支持一族：

| | OLE 公式 | OMML（Word 原生） |
|---|---|---|
| 谁在用 | Equation Editor / MathType、WPS 默认 | Word 2007+ 默认；2016 后手敲 LaTeX 存下来也是它 |
| 存储 | 私有二进制 MTEF（`oleObjectN.bin`） | 结构化 XML（`m:oMath`） |
| 此前行为 | 渲染 PNG → 读图转写 | **静默丢失** |

修复前的实测：一份含 3 个 OMML 公式的文档，`inspect` 报 `formulas: 0`，
`extract` 的正文变成「设比值，且平方项为」——公式连同结构一起无声消失。
这是本插件最坏的一类失败（不报错、不完整、还看起来正常）。

现在：
- **`py/omml.py`**：OMML → LaTeX 确定性转换器。分式（含 linear）、上下标、
  根式（含 n 次）、定界符、大运算符（∑∏∫…）、函数名、重音（hat/vec/…）、
  横线、矩阵、方程组、underset/overset、纯文本样式（`\text{}`）、希腊字母
  与常用符号的 Unicode→命令映射。未知结构降级为拼接子节点——宁可少一层
  装饰，绝不丢内容、绝不抛异常（`limLow` 的 `m:lim` 双重身份曾实测触发
  崩溃，已修）。
- **`extract.py`**：OMML 生成 `⟦EQ:ommlK⟧` 占位符，LaTeX 直接写进
  `eq_index.json` 的 `latex` 字段（`kind:"omml"`、`pairing:"xml"`）。
- **`build.py`**：自动预填 OMML 的 LaTeX；Agent 的 `latex.json` 给同名键时
  以 Agent 为准（留了纠正的余地）。纯 OMML 文档用**空的** latex 表即可
  产出完整 Markdown。
- **`docx_scan.py`**：`formulas`（OLE）/ `formulas_omml` / `formulas_total`
  分开报，附 `omml_note`；两族都为 0 时给 `no_formulas_note` 提示可能是
  图片式公式。
- **计数口径统一**：`inspect` 与 `extract` 的 `formulas` 都只数 OLE，
  OMML 一律走 `formulas_omml`。混排文档实测两边一致（1+1=2）。
  `expectFormulas` 传的是 `formulas_total`。

### 测试

- `test/omml_selftest.py`：22 类结构逐一断言（含 linear 分式加括号、
  命令后紧跟 `_` 不补空格这类边角）。
- `test/omml_e2e.py`：合成 OMML docx 走 inspect→extract→build→validate
  全链路，钉死「公式绝不静默消失」。
- `run-all.sh` 接入为 7d / 7e 两组。
- `pack.mjs` 清单加入 `py/omml.py`（14 个文件）。

### 文档

- README 开头改为「两族公式，两条路」对照表；技能文档同步——
  「以位图为准」明确限定为 OLE 族的军规，OMML 走确定性路径、
  第 3 步（读图）对它不适用。

## 0.1.5

### 修复

- **段落被超长公式劈开后，前半段的行内公式漏补中文边界**。`build.py` 在遇到
  需要独立成块的长公式时，会先把已攒的文字 flush 出去；这条 flush 路径没有
  经过 `_boundary_after_formula`，于是前半段里的公式全都留下 `$公式$中文` 的
  形态。阈值越小（劈开越多）暴露越多：同一份 145 公式文档在阈值 40 时冒出
  3 条 T10 警告，阈值 80/150 时恰好一条都没有——这也是它从一开始没被发现的
  原因，默认值刚好没触发。

  修好后阈值 40 / 80 / 150 / 300 全部 0 警告。

- **`display_selftest.py` 只测默认阈值，抓不到上面这个 bug**。现在扫
  40 / 80 / 150 / 300 四个阈值，并新增一段「前面有短式紧贴中文 + 后面跟超长式」
  的合成段落——把修复回退后实测该测试会报 D1 失败，确认它有淘汰力。

- **D5 的公式计数口径错了**。它拿 `eq_index.json` 的条数当分母，但同一公式可以
  在正文里被多次引用，build 会把每处引用都算一个公式，导致合成用例误报。
  改为数 `paras.json` 里的占位符个数。

### 文档

- README 与 SKILL.md 补充「参数到底写在哪」：**不在插件管理界面**（那个页面只有
  插件信息与开关），而在 profile 的 `cordis.patch.yml` 里按 `id: docx2md` 加
  config 覆盖。同时写明 `patchReload: live` 下这条配置会热加载、不必重启。

## 0.1.4

### 新增

- **排版阈值改为可配置**。0.1.3 把 `LONG_TEX_CHARS` 从 150 降到 80，那是一次
  有取舍的改动——调小让长公式独立成块、显示更稳，但句子会被切得更碎。这类
  取舍没有唯一正确值，取决于文档给谁看，所以不该由插件单方面决定。现在两个
  阈值都开放：

  | 参数 | 默认 | 作用 |
  |---|---|---|
  | `longTexChars` | 80 | 混排段里超过这个长度就独立成块 |
  | `t5MaxCellFormula` | 60 | 表格单元格内公式的字符上限 |

  两种传法，优先级 **单次调用 > 插件配置 > Python 默认**：
  `docx2md_build(longTexChars=150)` 只对这一篇生效；改 profile 的插件配置则是
  全局默认。`build` 的返回值回报实际生效的 `long_tex_chars`，用它确认参数真的
  传进去了——不要只看自己传了什么。

  同一篇 145 公式文档实测：`longTexChars` 40 → 行内 28 / 独立 117；80 → 43 / 102；
  150 → 57 / 88；300 → 68 / 77。**公式总数始终 145**，改编排不会丢公式。

### 修复

- **`test/display_selftest.py` 把阈值写死成 80**（0.1.3 引入的问题）。阈值一旦
  变成用户可配，这个测试在用户改配置后就会误报 D3 失败——那是测试的错，不是
  产物的错。现在从 `build` 回报的 `long_tex_chars` 读取实际值；已用阈值 150
  实测，不再误报。

### 测试

- `tool-contract.mjs` 增补四条：`docx2md_build` 的 parameters 里确实暴露了这两个
  整数参数、Config 填默认值、拒绝非法值（0 / 小数 / 负数）、接受合法覆盖。
  参数是用户的调节旋钮，它消失或行为变化必须有测试拦住。

## 0.1.3

### 修复

- **行内公式紧贴中文，导致部分渲染器不显示公式**。生成的 md 里出现过
  `粒子（如$\alpha$粒子）`、`应力场$\sigma_{xy}$` 这样的写法。不少渲染器
  （Pandoc 的 `tex_math_dollars`、部分 KaTeX 集成）只在 `$` 与前后字符有明确
  边界时才把它识别为公式；紧贴中文时按普通文本处理，用户看到的就是
  **LaTeX 源码原样出现**，或者公式整块空白。实测一份 145 公式的真实文档里
  有 21 处属于这种情况。

  `build.py` 现在在行内公式与 CJK 字符相邻时补一个空格；纯 ASCII 上下文
  保持原样，`$a$b` 这类正常写法不受影响。

- **校验器新增 T10**：逐处报出「公式紧贴中文」。这是警告级——它不该把文档
  判死，但必须在交付前被看见。修复前的产物会报出 48 条，修复后为 0。

- **行内长公式阈值 150 → 80**。实测这份文档里有 115–119 字符的公式留在行内，
  在中文字里几乎必然折行或溢出，窄栏与移动端更容易出问题——用户反馈的
  「只有长公式坏、短的正常」正落在这个区间。降到 80 后，这份文档的行内公式
  从 57 个减到 43 个、最长 80 字符，display 从 88 升到 102，公式总数不变
  （145）。`a+b`、`\alpha` 这类真正的短式仍留在句内，不破坏句子连贯性。

- **新增 `test/display_selftest.py`**：把这次的判据固化成五条（D1 边界 / D2 行内
  禁块级环境 / D3 长度阈值 / D4 `$$` 独占且块内无裸 `$` / D5 公式总数），
  合成段落与真实文档都跑。这是唯一能拦住「KaTeX 渲染得出来、但渲染器不认」
  这类回归的测试。

### 说明

- 这次排查还确认了一件事，值得写进文档：**`katex.renderToString` 能渲染，
  不等于 Markdown 解析器会把它识别成公式**。这是两层独立判定。本轮把两层
  分开测过：145 条公式在 KaTeX 严格模式下 0 失败，但仍有 21 处因为定界符
  边界问题而不显示。只测前者会给出虚假的信心。

## 0.1.2

### 修复

- **公式配错了预览图，而且是静默的**。旧实现按「同段落第 k 个 `OLEObject`
  ↔ 第 k 张 `v:imagedata`」配对。只要公式前面夹着一张插图，下标就整体右移，
  于是把插图的位图当成公式预览图交给模型去读——不报错、不告警。实测在一份
  145 个公式的真实文档里错了 10 个（配成了 VDDD3D 程序截图与位错环三维图），
  而 `summary` 只统计「没图」的公式，看不见「配错图」。

  现在按 `OLEObject` 的 `ShapeID` 精确配对到带 `o:ole="t"` 的 `v:shape`，
  再由该 shape 的 `imagedata` 取图。同一份文档实测 145/145 精确命中，
  `formulas_without_media` 从 8 降到 0。文档不写 `ShapeID` 时才退回下标配对，
  并在 `summary.formulas_paired_by_ordinal`、`pairing_warning` 与 `next` 里
  明确报出「这些图未经确认」。

- **校验器对铁律 2、5 的两个条款根本没查**。`validate.py` 的 docstring 写着
  T2 要查「行内公式不得含 `\\`」，铁律 2 原文也列了 `\\` 与 `&`，但正则只查了
  `\begin{`。于是 `$a \\ b$` 与 `$a & b$` 都拿到 PASS。现已补齐，并排除
  `\&`、`\{`、`\}` 这类转义，避免误报。

- **T5 的阈值与文档不符**。铁律 5 说「超过约 60 字符就移出表格」，实现查的是
  行长度 400，于是 100 字符的公式塞进单元格也通过。现在按单元格内公式自身的
  LaTeX 长度与 60 比较，并在告警里给出实际字符数。

- **复用 `outDir` 时 `headings.json` 不被清理**。它是上一份文档人工确认过的
  「段落索引 → 标题级别」，段落号对另一份文档毫无意义；而 `build.py` 只要看到
  它存在就直接采用（`heading_source="headings.json"`），于是新文档的标题会
  挂到错误的段落上，且无声。现已纳入清理清单。

- **`test/smoke.mjs` 依赖仓库外文件**。它写死 `--latex /tmp/latex_by_stream.json`，
  这个文件只在开发机上手工存在过，仓库里没有任何东西会创建它；别人 clone 后
  跑该测试必然在第 5 步失败。现在由测试自己从 `eq_index.json` 生成映射表。

- 清掉 `py/render.py` 末行的 `# drift-test` 与 `py/validate.py` 末行的 `# x`。

### 文档

- README 的 `formulas_without_preview` 更正为实际字段名
  `formulas_without_media`；「失败时不会留下空目录」限定为 Python 脚本层
  （工具层会先按 `outDir` 建目录再校验），并补充配对规则与清理 `headings.json`
  两条已知行为。

### 测试

- 新增 `test/pairing_selftest.py`：用合成 docx 钉死配对规则——有 `ShapeID` 时
  段落内夹插图也能配到真正的公式图；无 `ShapeID` 时退回下标配对且必然告警。
- `validate_selftest.py` 增补 T2（`\\`、`&`、转义放行）与 T5（警告级）反例。
- `run-all.sh` 接入配对自测，并把「T0–T8」更正为「T0–T9」。

## 0.1.1

### 修复

- **中文输出在某些环境下变成 `����`**。中文 Windows 上 Python 的
  `sys.stdout.encoding` 是 gbk，非 ASCII 字符被编成 GBK 字节，接收方按 UTF-8
  解码就得到乱码。这不只是显示问题：`missing_preview_context[].paragraph_text`
  是判断「缺图公式属于图注还是正文」的唯一依据，乱码等于这个判断失效。
  现在三层防御：进程层注入 `PYTHONUTF8`/`PYTHONIOENCODING`、脚本层每个入口调
  `force_utf8_stdio()`、接收层严格 UTF-8 解码（非法字节直接报错，不静默替换）。

- **WSL 里写 `/tmp/x` 会落到 `C:\tmp\x`**。`path.isAbsolute('/tmp/x')` 在
  Windows 上为 true，旧代码因此跳过归一化，把字符串原样交给 Python，Python
  按盘符根解析。现在一律由 Node 按会话工作目录的卷归一化；`/mnt/c` 自动映射成
  `C:\`，返回的路径也会折回调用方习惯的写法。

- **公式没解析出来时校验仍报 PASS**。`build.py` 把缺失的公式写成
  `<!-- 未解析公式: xxx -->`，这种文档六条铁律全过、注释渲染后也看不见，但正文
  里少了公式。新增 **T9**：残留 `⟦EQ:...⟧` 与上述注释形态都判 FAIL。

- **坏输入会在磁盘上留下空目录**。`extract.py` 原先先建 `outDir` 再校验文档，
  文档损坏时留下空目录。已改为先校验。

- **渲染报告 `_render_report.json` 残留在 `png/`**。读完即删。

### 新增

- `docx2md_build` 的 **`cleanup`** 参数：构建并校验通过后删除 `media/` 与
  `png/`，保留 `paras.json`、`eq_index.json` 供复现。校验失败时不删——那时
  `png/` 正是排查「哪张图读错了」的唯一依据。

- `test/sync-check.sh`：检查「源码 → 安装副本 → node_modules」三处是否一致、
  宿主是否需重启。退出码 0/1/2 分别表示可验证 / 代码不同步 / 需重启。
  这是**开发本插件专用**的工具，使用者不需要。

- `test/pack.mjs`：发布前检查 tarball 内容。修掉一个实测发现的问题——
  `files: ["py"]` 会把 `py/__pycache__/*.pyc` 打进包，而 `.npmignore` 在
  `files` 白名单模式下对已纳入的目录**不生效**。改用 `py/*.py` 后包体积
  从 121.9 kB 降到 107.1 kB。

- `test/github-install.mjs`：从 tarball 真实安装、加载、跑一份文档、卸载。
  GitHub 安装产出的就是 tarball，与 `file:` 本地目录安装是两条不同的路径。

- `.gitignore`：没有它时 `.pyc` 会被提交进版本历史。

### 测试可移植性

原先测试脚本里写死了 `C:/Users/<某用户>/...`。现在全部走
`test/lib/discover.sh`：一次性目录用 `mktemp -d`，Windows 路径由
`to_win_path` 换算，本机 DSH 位置按「环境变量 → 自动发现 → 明确跳过」处理。
别人 clone 后跑 `test/run-all.sh`，需要 Windows 的组会明确 skip 并返回 0，
不会误报失败。

## 0.1.0

首个版本。

- 三个工具：`docx2md_inspect` / `docx2md_extract` / `docx2md_build`
- 一个技能：`docx2md`
- 三种公式来源按可靠性排序：渲染 PNG 读数（★★★★★）> EMF 内嵌 PDF 文本
  （★★★★，变体 B 的唯一路径）> MTEF 解码（★★，仅作交叉校验）
