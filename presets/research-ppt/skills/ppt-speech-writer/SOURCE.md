# 来源与许可

- **上游仓库**：https://github.com/AI272/speaker
- **上游技能名**：`ppt-speech-writer`
- **许可**：上游未声明许可证（保留完整出处与作者，见 SOURCE.md）
- **在本预设中的适配**：`LOGIC.md` 是讲稿方法论，`scripts/` 里的 read_slides / render_slides / visual_inventory / inject_notes 是可直接跑的 python 脚本（依赖 python-pptx、Pillow，本机已装）。注意 `inject_notes.py` 会写回 PPTX，动手前先备份原文件。

本目录下的技能正文、参考文件与脚本均来自上述仓库（按原目录结构保留），
本预设只改写了 `SKILL.md` 的 front matter（`name` / `description`）并插入这段说明。
上游作者保留全部著作权；若上游作者要求下架，删除本目录即可，不影响预设其余部分。
