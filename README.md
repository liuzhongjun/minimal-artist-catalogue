# 极简艺术家画册（minimal-artist-catalogue）

在中法艺术交流中，笔者经常需要迅速整理两国艺术家的简历和画册。我把这些工作的经验整理成了一套 AI 可以迅速操作的程序。只需要将艺术家的一张照片，中文简历和代表作品（最好有名称、材质、尺寸、创作年份等信息）交给技能，那么 AI 就可以很快给您准备一个法国人看得懂，格式上讲得通的文档。您可以在产出的 docx 文档进行微调之后进行打印或者转成 pdf 文档进行分发。欢迎优化本技能并跟大家分享。

## 文件

| 路径 | 说明 |
| --- | --- |
| `SKILL.md` | 技能说明、版式铁律、执行流程、环境与降级 |
| `references/format-spec.md` | 纸张、版心、字号、图注、页脚与缩放公式 |
| `references/translation-rules.md` | 译名／术语确认清单与中法对照译法通则 |
| `assets/config.example.json` | 配置样例 |
| `scripts/build_catalogue.py` | 可编辑 DOCX 构建脚本与静态校验报告 |

## 用法

1. 将本目录作为用户级技能安装到 `~/.workbuddy/skills/minimal-artist-catalogue/`（或直接在 WorkBuddy 中安装）。
2. 按 `assets/config.example.json` 准备配置：一张肖像、中文简历、代表作品原始高清图与法语译文。
3. 按 `references/translation-rules.md` 先确认译名与术语，再运行：

   ```bash
   python scripts/build_catalogue.py --config <配置.json> --output <输出.docx>
   ```

4. 静态校验报告全 `pass` 后，用 Word 只读打开复核实际分页。

## 版式要点

一页一作、满版心等比放大、横画横页、EXIF 朝向校正、页底罗马数字作品编码、扉页中法对照与年份、作品三行图注、正文斜体与人名规范。

仅交付可编辑 `.docx`，不导出 PDF；不改动原始图片；不做认证／宣誓翻译。
