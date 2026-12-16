# aio-docs-standard

软件项目交付文档的格式规范，以及让规范落地的三样工具：Word 模板、生成脚本、校验脚本。可以直接读、直接用脚本，也可以装进 Claude Code 或 Codex 当技能用。

需求规格说明书、系统架构设计说明书、详细设计说明书、测试报告这类要交付或归档的文档，按这一套来写，封面、修订记录、目录、页眉页脚、标题编号、表格和图的样子就都一致。委托方与实施方可以共用同一套规范。

![示例文档的版式](preview/example-pages.png)

上图是 [示例源稿](skills/docs-standard/examples/需求规格说明书.md) 生成的 Word 的前几页，内容为虚构。

## 仓库里有什么

| 内容 | 位置 | 给谁用 |
|---|---|---|
| 规范正文 | [Markdown](skills/docs-standard/spec/交付文档格式规范.md)、[Word](skills/docs-standard/spec/AIO_格式规范_V1.2.docx)、[PDF](skills/docs-standard/spec/AIO_格式规范_V1.2.pdf) | 所有写文档、审文档的人 |
| Word 模板 | [交付文档模板.docx](skills/docs-standard/assets/交付文档模板.docx) | 在 Word 里手工写文档的人 |
| 样式参数 | [tokens.yml](skills/docs-standard/tokens.yml) | 版式数值的唯一来源，脚本与模板都读它 |
| 生成脚本 | [build_docx.py](skills/docs-standard/scripts/build_docx.py) | 把 Markdown 源稿排成规范版式的 Word 与 PDF |
| 校验脚本 | [check.py](skills/docs-standard/scripts/check.py) | 检查 Word 成品或 Markdown 源稿是否符合规范 |
| 文档类型档案 | [doctypes/](skills/docs-standard/doctypes) | 五类文档各自的出稿时间、读者、内容来源、写法与核对办法，是推荐做法 |
| 示例 | [examples/](skills/docs-standard/examples) | 一份完整的源稿、项目配置、配图与生成结果 |
| 技能说明 | [SKILL.md](skills/docs-standard/SKILL.md) | 让 Claude Code、Codex 等编码助手按规范写稿、生成与检查 |

规范的 Word 版就是用这套工具从 Markdown 生成的，可以直接当作成品样张看。

## 怎么用

### 只看规范，用 Word 模板

不用装任何东西。下载 [交付文档模板.docx](skills/docs-standard/assets/交付文档模板.docx)，照模板第 1 章的说明换成自己的内容。写法有疑问时查 [规范正文](skills/docs-standard/spec/交付文档格式规范.md) 第 2 章。

### 用脚本生成与校验

需要 [uv](https://docs.astral.sh/uv/)，依赖写在脚本头里，第一次运行时自动安装。目录页码回填与 PDF 输出另需 LibreOffice，没装时 Word 照常生成，目录页码在 Word 打开时更新。

```bash
git clone https://github.com/hanjl7/aio-docs-standard.git
cd aio-docs-standard/skills/docs-standard

# 检查源稿，再生成 Word 与 PDF
uv run scripts/check.py examples/需求规格说明书.md --word
uv run scripts/build_docx.py examples/需求规格说明书.md --out /tmp/out --pdf

# 检查任意一份 Word 是否符合规范
uv run scripts/check.py /tmp/out/DEMO_需求规格说明书_V0.2.docx
```

没有 uv 时先执行 `pip install python-docx pyyaml pymupdf`，再把上面的 `uv run` 换成 `python`。

源稿的写法见规范第 3 章，最快的办法是照着 [示例源稿](skills/docs-standard/examples/需求规格说明书.md) 改。

### 给 Claude Code、Codex 等编码助手用

本体是一个技能目录 [skills/docs-standard/](skills/docs-standard)（一份 `SKILL.md` 加规范、脚本、模板），不依赖哪一家工具。仓库另外带了 Claude Code 与 Codex 两套插件清单，三种装法任选其一。

**Claude Code 插件**

```bash
claude plugin marketplace add hanjl7/aio-docs-standard
claude plugin install aio-docs-standard@aio-docs-standard
```

在 Claude Code 会话里对应的是 `/plugin marketplace add hanjl7/aio-docs-standard` 与 `/plugin install aio-docs-standard@aio-docs-standard`。

**Codex 插件**

```bash
codex plugin marketplace add hanjl7/aio-docs-standard
codex plugin add aio-docs-standard@aio-docs-standard
```

装好后新开一个对话才会生效。Codex 默认在沙箱里执行命令，脚本第一次运行要联网下载依赖并写缓存，会被沙箱拦下，按提示批准后重试即可。

**直接当技能用**

把 `skills/docs-standard/` 整个目录复制到工具的技能目录下，适用于任何认 `SKILL.md` 的工具。装完新开一个对话。

```bash
git clone https://github.com/hanjl7/aio-docs-standard.git
# Claude Code，个人级；只给某个项目用就复制到项目里的 .claude/skills/docs-standard
cp -R aio-docs-standard/skills/docs-standard ~/.claude/skills/docs-standard
# Codex
cp -R aio-docs-standard/skills/docs-standard ~/.codex/skills/docs-standard
```

技能和插件装一种就够，两种都装会出现两个同名技能。

### 怎么调用

| 工具 | 点名调用 | 例子 |
|---|---|---|
| Claude Code，当技能装 | `/docs-standard` | `/docs-standard 把 docs/设计说明书.md 导出成 Word` |
| Claude Code，当插件装 | `/aio-docs-standard:docs-standard` | 同上，前面多一段插件名 |
| Codex | `$docs-standard` | `用 $docs-standard 检查这份 Word 的格式` |

Codex 里技能用 `$` 点名，斜杠命令 `/skills` 用来查看已装的技能。

不点名也行，直接说要做什么，助手会自己调用这个技能：

- 「按规范写一份 xx 系统的需求规格说明书，依据是这几份材料」
- 「把这份 Markdown 按规范导出成 Word 和 PDF」
- 「检查这份 Word 的格式合不合规范」
- 「给我一份 Word 模板」

每个项目第一次用时，助手会问系统名称、项目代号、委托方、实施方，存成项目配置，以后不再问。内容要改时改 Markdown 源稿再重新生成，生成出来的 Word 不手改。校验结果里的「错误」必须改，「提示」逐条确认。

## 项目配置

每个项目在文档根目录放一份 `docs-standard.yml`，写系统名称、项目代号、委托方、实施方这些各份文档共用的内容，脚本从文档所在目录逐级向上找它。照 [示例配置](skills/docs-standard/examples/docs-standard.yml) 改即可。项目不允许出现在交付文档里的词写进 `forbidden_words`，校验时会拦下。

## 改规范

版式数值只改 `tokens.yml`，然后重新生成模板与规范的 Word 版，并同步修订规范正文第 2 章与附录B：

```bash
cd skills/docs-standard
uv run scripts/build_template.py
uv run scripts/build_docx.py spec/交付文档格式规范.md --out spec --pdf
cd ../.. && uv run --with pytest --with python-docx --with pyyaml --with pymupdf pytest tests -q
```

测试会核对三件事：生成的文档能通过校验，校验脚本抓得出各类偏差，规范附录里的数值与 `tokens.yml` 一致。

每次发布改动都要把 `.claude-plugin/plugin.json` 与 `.codex-plugin/plugin.json` 里的 `version` 一起加一。已经装了插件的人停在缓存的旧版本上，版本号变了才会更新。

## 说明

- 仓库里的 PDF 与预览图是在 macOS 上用 LibreOffice 导出的，中文用的是同类的宋体字形。版式以 Word 文件在装有宋体的电脑上的显示为准。
- 校验脚本只查格式，不判断内容对错。
- 规范当前版本 V1.2。

## 许可

[MIT](LICENSE)
