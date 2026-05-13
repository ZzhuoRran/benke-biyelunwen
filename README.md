# Benke Biyelunwen — 本科毕业论文智能辅助 Skill

> 🤖 基于 Claude Code 的本科毕业论文全流程辅助工具
>
> AIGC 降重 → MD 转 DOCX → 格式检查 → 自动修复 → 目录生成

## 适用人群

正在写本科毕业论文的大学生，尤其是：
- 需要降低 AIGC 检测率的同学
- 被论文格式规范折磨的同学
- 想用 AI 辅助但不知道从哪下手的同学

## 安装

### 前提

- 已安装 [Claude Code](https://docs.anthropic.com/en/docs/claude-code/overview)
- 已安装 Python 3.8+

### 方式一：直接复制（推荐学弟学妹）

把 `benke-biyelunwen/` 整个文件夹复制到你的 Claude Code skills 目录：

```
cp -r benke-biyelunwen/ ~/.claude/skills/
```

### 方式二：GitHub 克隆

```bash
git clone https://github.com/你的用户名/benke-biyelunwen.git ~/.claude/skills/benke-biyelunwen
```

## 使用

在 Claude Code 中输入：

```
/毕设 我是天津理工大学，论文题目是XXX
```

或者直接说需求触发自动匹配：

```
帮我检查一下论文格式
毕设需要降重
论文的格式不对，帮我修一下
```

## 支持的学校

目前内置配置：

| 学校 | 配置 |
|------|------|
| 天津理工大学 | `configs/天津理工大学.json` |

### 添加你的学校

1. 复制 `configs/template.json` 为 `configs/你的学校.json`
2. 根据学校撰写规范修改参数（字体、字号、行距、边距等）
3. 或者在 Claude Code 中使用本技能时上传规范文件，自动生成

## 目录结构

```
benke-biyelunwen/
├── SKILL.md              # 技能主体（自动触发 + 流水线指令）
├── configs/              # 各校格式配置
│   ├── 天津理工大学.json
│   └── template.json     # 新建配置的模板
├── scripts/              # Python 工具集
│   ├── requirements.txt
│   ├── docx_converter.py # MD 转规范 DOCX
│   ├── format_pipeline.py# 格式检查 + 修复 + 验证
│   └── toc_generator.py  # 自动目录生成
└── README.md
```

## 依赖

```bash
pip install python-docx Pillow lxml
```

## 工作流

```
Step 1: 初始化 — 选择学校配置 / 上传规范
Step 2: AIGC 降重 — 降至目标检测率
Step 3: MD → DOCX 转换 — 按规范格式生成
Step 4: 格式检查 → 修复 → 验证（循环至全部通过）
Step 5: 目录生成 → 终版输出
```

## 开源协议

MIT
