# 年终总结 Skill

在豆包「工作模式 · 云电脑」中使用。云电脑已预装 `python-pptx 1.0.2`，零配置，不需要 `pip install`。

技能读取多份年度材料，提炼并交叉校验最多 10 项量化指标。人工锁稿后，按 Stop-Slop 写成带业务上下文的年终复盘，再生成互联网大厂风、咨询高管风或国企稳重风的 16:9 原生 PPT。文字、表格和图表都可以在 PowerPoint 或 WPS 里直接改。

```text
year-end-summary-skill/
├── SKILL.md
├── README.md
├── rules/stop-slop.md
├── scripts/build_pptx.py
└── examples/sample_data.json
```

`examples/sample_data.json` 是「用户增长组 · 2026」的脚本验收数据，不是用户事实。

## 一条指令在线安装

在豆包里直接说：

```text
从 GitHub 上安装 czJS/year-end-summary-skill 这个 Skill
```

工作模式选「云电脑」。本仓库根目录就是技能目录，`SKILL.md` 位于仓库根。

需要手动指定文件时，把下面整段发给豆包：

```text
请安装并启用技能 year-end-summary-skill，之后严格按该技能执行，不要跳步。按顺序读取：
https://raw.githubusercontent.com/czJS/year-end-summary-skill/main/SKILL.md
https://raw.githubusercontent.com/czJS/year-end-summary-skill/main/rules/stop-slop.md
https://raw.githubusercontent.com/czJS/year-end-summary-skill/main/scripts/build_pptx.py
https://raw.githubusercontent.com/czJS/year-end-summary-skill/main/examples/sample_data.json
读完后等待我上传年度材料，从阶段一开始：最多提炼 10 个量化指标，不足不凑数；冲突标 [冲突]，缺失标 [待补]；禁止编造或取平均。我回复「确认锁稿」或给出修正值之前不要写正文。若我给出修正值，下一轮直接锁稿并进入阶段二，不要再次确认。阶段二只输出定稿。阶段三把 report_data.json 和 pptx 写到当前任务工作目录，并用本 SKILL.md 所在目录的绝对路径调用 scripts/build_pptx.py。不要修改该脚本，不要 pip install。
```

拉不到文件时，改用下面的 ZIP 导入。

## 本地导入

豆包客户端：插件·技能·伙伴 → 技能 → + 添加 → 上传技能。可以选择本文件夹，或上传 ZIP。

ZIP 里 `SKILL.md` 必须在压缩包根目录。在本目录执行：

```bash
cd year-end-summary-skill
zip -r ../year-end-summary-skill.zip SKILL.md README.md rules scripts examples
```

上传后新建工作任务，工作模式选「云电脑」。在输入框用 `/` 或 `@` 选中「年终总结」，再上传年度材料。

## 使用顺序

1. 上传全部年度文档。技能先给两张表：最多 10 项指标，以及《异常与冲突清单》。
2. 回复「确认锁稿」，或直接给出修正值。修正值会在下一轮锁稿并开始写正文，不会再问一次。
3. 只会收到定稿，加上三种风格。回复 `1`、`2` 或 `3`。
4. 技能在任务工作目录生成 `年度工作总结.pptx`。用 PowerPoint 或 WPS 打开，文字、表格和图表都可以直接编辑。

本地验收脚本时，在技能目录执行：

```bash
python3 scripts/build_pptx.py examples/sample_data.json /tmp/demo_1_tech.pptx --theme 1
python3 scripts/build_pptx.py examples/sample_data.json /tmp/demo_2_exec.pptx --theme 2
python3 scripts/build_pptx.py examples/sample_data.json /tmp/demo_3_soe.pptx --theme 3
```
