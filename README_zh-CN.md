<div align="center">

# `docx-rebuttal`

**无损级 Word / WPS `.docx` 审稿批注嵌套回复注入、`已解决 (Resolved)` 状态标记、精准短语高亮重锚定与逐点审稿回复信（Response Letter）自动生成器**

[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)](https://www.python.org/)
[![零外部依赖](https://img.shields.io/badge/依赖-零外部依赖%20(纯标准库)-10B981)](#为什么需要-docx-rebuttal)
[![Word & WPS 双端兼容](https://img.shields.io/badge/OOXML-Word%202016--365%20%26%20WPS-2563EB)](#ooxml-底层工程深潜)
[![AI Agent Skill](https://img.shields.io/badge/Agent%20Skill-Claude%20Code%20%7C%20Codex%20%7C%20Cursor%20%7C%20Antigravity-8B5CF6)](#ai-编程智能体技能集成-claude-code--codex--cursor--antigravity)
[![License: MIT](https://img.shields.io/badge/License-MIT-F59E0B)](./LICENSE)

[English](./README.md) | **简体中文**

<br/>

<img src="./assets/hero.svg" alt="docx-rebuttal 与传统 python-docx 修改对比" width="900"/>

</div>

---

## 为什么需要 `docx-rebuttal`？

每一位研究生、科研人员、法务工作者以及 **Claude Code / Codex / Cursor / Antigravity** 用户，在处理导师或审稿人批注过的 `.docx` 稿件时都踩过同样的深坑：

- **`python-docx` 等高层库会破坏性重建 XML** —— 导致导师/审稿人的原生头像（`word/people.xml`）被清空、Word/WPS 嵌套回复层级（`word/commentsExtended.xml`）被打平、`已解决 (Resolved)` 绿勾状态（`w15:done="1"`）丢失，甚至把原本框选整句的高亮范围（`w:commentRangeStart` .. `w:commentRangeEnd`）坍缩成零宽度的空光标 `|`。
- **现有的批注脚本大多只能“只读导出表格”** —— 无法把嵌套回复、`已解决` 状态与修订后的精准高亮短语**无损写回 `.docx` 原件**。
- **论文返修不得不手工维护两套文档** —— 在 Word 批注框和期刊提交用的《逐点审稿回复信（Point-by-Point Response Letter）》之间反复复制粘贴，极易出现版本不一致。

**`docx-rebuttal` 仅用 Python 3.10+ 纯标准库（`zipfile` + `xml.etree.ElementTree`，零外部运行时依赖）彻底打通了单文件学术返修闭环**，并随仓附带通用于 **Claude Code、OpenAI Codex、Cursor 与 Antigravity** 的 [`SKILL.md`](./skills/docx-rebuttal/SKILL.md) 技能包！

### 方案能力对比

| 核心能力 | `python-docx` / 粗暴改 XML | 传统批注提取脚本 (`docx-reply` 等) | Pandoc / Markdown 互转 | **`docx-rebuttal`** |
| :--- | :---: | :---: | :---: | :---: |
| 未修改组件字节级无损保留（图片 `media/*`、样式 `styles.xml`、公式） | ❌ | ➖ *(仅只读)* | ❌ | ✅ |
| 完美保留审稿人/导师原生头像（`word/people.xml`） | ❌ | ➖ *(仅只读)* | ❌ | ✅ |
| 原生 **嵌套子回复（Threaded Replies）**（`commentsExtended.xml`） | ❌ | ❌ | ❌ | ✅ |
| 原生 **`已解决 (Resolved)` (`w15:done="1"`)** / **`未解决`** 状态切换 | ❌ | ❌ | ❌ | ✅ |
| 跨 `<w:r>` 节点安全替换正文并保留 `<w:rPr>` 加粗/字体/字号格式 | ⚠️ 极易丢格式 | ❌ | ❌ | ✅ |
| 精准切分 `<w:r>` 边界，将批注高亮重锚定至修订后的完整短语 | ❌ | ❌ | ❌ | ✅ |
| Word `REF` 交叉引用域（如 `图2` / `Figure 2`）按 `F9` 刷新零损坏 | ❌ | ➖ | ❌ | ✅ |
| **AI 幂等重跑**（默认原地更新同作者回复，绝不产生重复回复气泡） | ❌ | ❌ | ❌ | ✅ |
| 一键从 `.docx` 导出投稿级 **Response Letter**（Markdown & LaTeX） | ❌ | ⚠️ 仅原始表格 | ❌ | ✅ |
| 外部第三方依赖数量 | `lxml` | 视工具而定 | Pandoc 二进制 | **0（纯 Python 标准库）** |

---

## 3 秒钟极速体验

无需安装任何第三方依赖，直接生成包含中英文学术段落、`REF` 交叉引用域、导师头像与多轮批注的完整演示工程：

```bash
# 方式一：使用 uvx 直接从 GitHub 免安装运行
uvx --from git+https://github.com/Pinsolution/docx-rebuttal docx-rebuttal demo -d ./demo_output

# 方式二：通过 uv / pipx / pip 安装
uv tool install git+https://github.com/Pinsolution/docx-rebuttal
# 或者: pip install git+https://github.com/Pinsolution/docx-rebuttal.git
docx-rebuttal demo -d ./demo_output
```

想不装环境直接在本地 Microsoft Word 或 WPS Office 里打开看效果？可直接下载本仓库预生成的 [`examples/quick_demo/sample_paper_revised.docx`](./examples/quick_demo/sample_paper_revised.docx) 与 [`examples/quick_demo/response_letter.md`](./examples/quick_demo/response_letter.md)！

---

## 四步无损学术返修工作流

### 第一步：`inspect` —— 扫描批注、`paraId`、高亮锚点并生成 JSON 返修清单

```bash
docx-rebuttal inspect manuscript.docx -o rebuttal.json --author "Dr. Sarah Chen" --initials "SC"
```

终端将清晰展示每条批注的 `para_id`、高亮锚点短语 `Anchor`、所在自然段上下文、修订痕迹（`<w:ins>` / `<w:del>`）与 `people.xml` 头像状态，并输出结构化 `rebuttal.json` 模板。

### 第二步：填写 `rebuttal.json`（支持人工填写或由 AI 智能体自动撰写）

```json
{
  "meta": {
    "source_file": "manuscript.docx",
    "author": "Dr. Sarah Chen",
    "initials": "SC"
  },
  "rebuttals": [
    {
      "para_id": "21B00001",
      "comment_id": "0",
      "reply": "感谢审稿人指正！我们已在第 1 节明确给出 O(N log N) 块稀疏注意力复杂度上界，并在附录 A 补充完整证明。",
      "resolved": true,
      "replace_text": {
        "old": "sparse attention",
        "new": "O(N log N) block-sparse attention"
      },
      "highlight_phrase": "O(N log N) block-sparse attention"
    },
    {
      "para_id": "21B00003",
      "comment_id": "2",
      "reply": "已按导师建议补充 128K context window 定量指标，并将批注高亮范围精确对齐至修订后的完整术语短语。",
      "resolved": true,
      "replace_text": {
        "old": "上下文窗口",
        "new": "128K 上下文窗口 (128K context window)"
      },
      "highlight_phrase": "128K 上下文窗口 (128K context window)"
    }
  ]
}
```

> **实用技巧 —— 分批回复与“仅调高亮”模式：**
> - 模板中未填写的条目（`"reply": ""` 且无正文改动）会被自动安全跳过，不会误标为“已解决”，方便分阶段推进返修。
> - 当你在 WPS/Word 中手动微调过回复文字、只想修正正文高亮范围时，将 `"reply"` 设为 `null` 并指定 `"highlight_phrase"`，工具将**只修改 `word/document.xml`**，100% 字节级保留 `word/comments.xml`！

### 第三步：`apply` —— 原子级无损注入并自动校验每一处 `HIGHLIGHT`

```bash
docx-rebuttal apply manuscript.docx rebuttal.json -o manuscript_revised.docx
```

- **默认幂等更新（Idempotent）**：AI 智能体在多轮迭代中重复对 `manuscript_revised.docx` 执行 `apply` 时，会自动原地更新同一作者的已有回复，绝不刷出重复回复框（如需追加第二条跟进回复，传入 `--append` 即可；传入 `--dry-run` 可预演检查）。

### 第四步：`letter` & `verify` —— 一键导出期刊投稿回复信与深度完整性校验

只需在 `.docx` 中完成一次批注回复，即可自动导出按审稿人分组、带修订段落高亮摘录的 **Markdown** 或可独立编译的 **LaTeX** 审稿回复信：

```bash
# 导出 Markdown 版逐点审稿回复信（按审稿人自动归组）
docx-rebuttal letter manuscript_revised.docx -o response_letter.md --manuscript-id "ICML-2026-4812"

# 导出 LaTeX 版逐点审稿回复信（自动使用 \hl{...} 高亮修订短语并转义特殊符号）
docx-rebuttal letter manuscript_revised.docx -o response_letter.tex --format latex --manuscript-id "ICML-2026-4812"

# 深度校验 OOXML 结构完整性与交叉引用安全性（Windows 下可加 --word-com 调用后台 Word/WPS 实测域刷新）
docx-rebuttal verify manuscript_revised.docx
docx-rebuttal verify manuscript_revised.docx --word-com
```

---

## AI 编程智能体技能集成（Claude Code / Codex / Cursor / Antigravity）

本仓库内置标准化技能文件 [`skills/docx-rebuttal/SKILL.md`](./skills/docx-rebuttal/SKILL.md)，让 AI 编程助手自动掌握“先 `inspect` 提取上下文 -> 生成 JSON 修改方案 -> 无损 `apply` -> `verify` 校验并导出 `response_letter.md`”的专业工作流：

```bash
# Claude Code
mkdir -p .claude/skills/docx-rebuttal && curl -fsSL https://raw.githubusercontent.com/Pinsolution/docx-rebuttal/main/skills/docx-rebuttal/SKILL.md -o .claude/skills/docx-rebuttal/SKILL.md

# OpenAI Codex CLI
mkdir -p .agents/skills/docx-rebuttal && curl -fsSL https://raw.githubusercontent.com/Pinsolution/docx-rebuttal/main/skills/docx-rebuttal/SKILL.md -o .agents/skills/docx-rebuttal/SKILL.md

# Cursor
mkdir -p .cursor/skills/docx-rebuttal && curl -fsSL https://raw.githubusercontent.com/Pinsolution/docx-rebuttal/main/skills/docx-rebuttal/SKILL.md -o .cursor/skills/docx-rebuttal/SKILL.md

# Google Antigravity
mkdir -p .agent/skills/docx-rebuttal && curl -fsSL https://raw.githubusercontent.com/Pinsolution/docx-rebuttal/main/skills/docx-rebuttal/SKILL.md -o .agent/skills/docx-rebuttal/SKILL.md
```

**直接对 AI 智能体说：**
> *“请用 `docx-rebuttal` 读取 `导师批注稿.docx` 中的所有批注，逐条修改对应正文段落并精确高亮修订短语，在原批注下注入礼貌严谨的嵌套回复，已改完的标为‘已解决’，保存为 `返修稿_v2.docx`，并同步生成投稿用的 `response_letter.md`。”*

---

## OOXML 底层工程深潜

为什么市面上绝大多数处理 `.docx` 的脚本会在 Word 或 WPS 里引发“文件损坏修复弹窗”或“回复错位”？`docx-rebuttal` 在底层攻克了 5 个关键 OOXML 规范陷阱：

1. **`ElementTree` 序列化丢失 `mc:Ignorable` 命名空间导致 Word 报错弹窗**：
   Word 与 WPS 文档根节点通常声明 `mc:Ignorable="w14 w15 w16se wp14 wpsCustomData"`。Python 标准库 `ElementTree.tostring()` 会静默丢弃当前树中未直接出现标签的 `xmlns:*` 声明，导致 Word 打开时立即报错 *“无法读取的内容 — /word/document.xml, Line: 2”*。`docx-rebuttal` 完整捕获并回填根节点全部厂商命名空间绑定，并在 `verify` 中内置专项静态检查。
2. **遵循 `[MS-DOCX] §2.5.3.1` 的 31 位不可变 `w14:paraId` 尾段关联规范**：
   一旦删除任意批注，Word 保存时会重排整数 `w:id`。真正的嵌套父子关系（`w15:paraIdParent`）与已解决状态（`w15:done="1"`）绑定在 `<w:comment>` **最后一个 `<w:p>` 段落**的 `w14:paraId` 上（且必须严格满足 `0 < id < 0x80000000`）。对于缺少 `commentsExtended.xml` 或 `w14:paraId` 的旧版/第三方导出 `.docx`，`docx-rebuttal` 会自动合规回填并注册 `[Content_Types].xml` 与 `document.xml.rels`。
3. **规避 WPS Office 段首堆叠批注导致的“回复串行（Off-by-One）” Bug**：
   若把多条 `<w:commentReference>` 堆在段落开头，WPS 会将子回复错误挂载到相邻批注上。`docx-rebuttal` 严格克隆原文档的 `CommentReference` 样式结构，并将子回复引用紧贴在父批注 `<w:commentReference>` 之后。
4. **`copy.deepcopy` 精准 `<w:r>` 边界切分**：
   仅在目标高亮短语的起止字符边界处使用 `copy.deepcopy(run)` 切分 `<w:r><w:t>`，100% 保留中英文字体、加粗、颜色等 `<w:rPr>` 属性与 `xml:space="preserve"`。
5. **Word `w:fldChar` 复杂交叉引用域（`REF`）自动避让**：
   当高亮短语横跨自动编号交叉引用（如 `如图2所示` / `illustrated in Figure 2`）时，若批注标记落入 `fldCharType="begin..end"` 内部，在 Word 中按 `F9` 更新域会直接把批注吞掉。`docx-rebuttal` 会自动识别复杂域边界并将起止锚点安全吸附在复杂域外侧。

---

## 本地开发与测试

```bash
git clone https://github.com/Pinsolution/docx-rebuttal.git
cd docx-rebuttal
pip install -e .
python -m unittest discover -s tests -v
```

## 开源协议

基于 [MIT License](./LICENSE) 开源发布。
