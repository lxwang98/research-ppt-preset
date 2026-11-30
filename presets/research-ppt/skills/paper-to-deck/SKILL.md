---
name: paper-to-deck
description: 论文 PDF → 汇报 PPT 的五步流水线：抽取要点、抽图取图、搭结构、生成页面、精修打磨，每步一份可复用提示词与检查点。手上只有一篇论文、要从零做汇报时读它。
version: 1.0.0
user-invocable: true
argument-hint: 论文PDF路径 [--uni 校名] [--logo logo路径] [--lang zh|en] [--theme blue|green|red]
  [--slides 25]
allowed-tools: Read, Write, Edit, Bash, Glob, Agent, TaskCreate, TaskUpdate, TaskList,
  AskUserQuestion
---
# Paper PPT Skill — 论文PDF → 学术汇报PPT生成器

> **本预设适配**：本技能整合自上游开源技能，正文保留原文；中文场合的版式尺度、配色、字体与交付验收以本预设的 `ppt-design-system`、`deck-copywriting-zh`、`slide-visual-qa` 为准，冲突时以后者为准。完整出处见同目录 `SOURCE.md`。

