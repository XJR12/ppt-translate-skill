# PPT 原位翻译 · v2.1.0

把英文或中英混排的 PPT、PPTX 译成可编辑的中文 PPTX。正文写回原文本框，原生表格保留单元格，重点图注可原位覆盖或在附近加注。可以翻一份，也可以指定整个目录，按任务包保存进度，跨会话续做。

[下载独立 ZIP](https://github.com/XJR12/ppt-translate-skill/releases/download/v2.1.0/ppt-translate.zip) · [测试报告](TESTING.md) · [接力说明](ppt-translate/references/handoff.md) · [翻译与自检](ppt-translate/references/workers.md) · [审核与复校](ppt-translate/references/acceptance.md)

## 新用户三步上手

1. 下载并解压独立 ZIP。将整个 `ppt-translate` 文件夹放进 Codex 的技能目录，核对层级为 `skills/ppt-translate/SKILL.md`。设置过 `CODEX_HOME` 时用其下的 `skills`，否则 Windows 用 `%USERPROFILE%\.codex\skills`，macOS 和 Linux 用 `~/.codex/skills`。若下载的是 GitHub 仓库源码，只复制其中同名子目录。
2. 新开会话，附文件或指定能访问的路径。例如 **“$ppt-translate 请你翻译这个课件目录，检查后交付。工作区用课程旁的‘翻译工作’，输出到‘中文课件’，路径仅本次使用。”**
3. 助手只会追问缺少的输入、位置、分工、执行者和停止点。默认递归处理指定目录的全部原课件和全部章节，想限定章节或先看样稿时直接说明。可提供样稿、术语表和字体。路径默认只在本工程使用，经同意可把工作区与输出的父目录、字体保存到指定 Markdown，下次给出配置文件和新项目名即可。

无需自己逐包操作。可直接告诉助手“先检查环境，缺什么请说明”。执行脚本需要 Python 3.11+、lxml 和 Pillow，见 [依赖清单](ppt-translate/scripts/engine/requirements.txt)。Windows PowerPoint 桌面版可只读打开原件，转换旧 PPT 并导出校样。其他环境需提供实际渲染的逐页 PNG，旧 PPT 另需转换后的 PPTX 副本。转换可能影响旧对象或动画，须另行核对。

## 本轮做到哪里

| 例句 | 停止点 |
|---|---|
| 请你只准备这个目录，之后我找人翻译 | 交回工作区、编号与两段提示词，任务保持可领取 |
| 你只翻第 3 章正文和图注，提交后停 | 保存、自检并提交，交回疑点和剩余任务 |
| 请你只审核外部译稿 | 报告核对过的页码和返工项，不补翻或发布 |
| 请你做完全流程，核对后交付 | 准备、翻译、复核、修订、校样和交付 |
| 请你先做第 2、5 页样稿 | 只交指定页样稿，不扩展到全稿 |

译文和术语忠于原文，保留已有中文、数字、公式、位置、页序与强调。不总结、不补充知识、不擅自修正科学内容。无法可靠翻译的部分保留并说明。交付分别报告程序检查、实际渲染、目视页码与放映测试。

## 换人或换电脑

- 主管把全部原件映射到课件编号和章节，指定互不重叠的包号。T 包做正文和表格，I 包做图注。只有被明确指派的包可以领取。每份由一人合并，主管统一回收、核验和交付。
- 当前 Agent、Codex 子代理、其他本地 Agent 或已配置的外部多会话执行器均可参加。豆包可多路并发，完全可选。不限模型或并发数，无需翻译 API 密钥。工具不自动登录、发文件或调用模型。
- 同一工作区用领包锁。不同电脑的锁互不相通，主管只交接获准共享的必要文件，核对原件摘要、包号、输入摘要和答卷版本后导入。禁止用整个副本覆盖主工作区。无脚本环境也能填写答卷，由主管检查后提交。
- 续做时提供工作区、分工和停止点即可。已保存的答卷可继续，未写入文件的内容不能恢复。单人自检与独立审核分开记录。角色、授权和停止点由执行者遵守，工具不能鉴别实际身份。

## 从旧版升级

保留 [v2.0.0](https://github.com/XJR12/ppt-translate-skill/releases/tag/v2.0.0) 和 [v1.0.0](https://github.com/XJR12/ppt-translate-skill/releases/tag/v1.0.0)。先备份并移出旧技能文件夹，再安装新版。**已有工作区继续用原工程随附脚本和标记协议，无需迁移或重建。** 新工作区的 claim 需要同时给出课件编号和包号，取消省略编号的全局领取。

<details>
<summary>维护者安装、自测与导出</summary>

在仓库根目录执行。请使用本机实际 Python 命令。安装会跳过相同版本，拒绝覆盖不同版本。

```shell
python -X utf8 ppt-translate/scripts/prepare.py --doctor
python -X utf8 ppt-translate/scripts/engine/selftest.py
python -X utf8 test_share.py
python -X utf8 manage.py install
python -X utf8 manage.py export
```

导出默认写入 `dist/v2.1.0/ppt-translate.zip`。可用 `--output` 指定新文件，或用 `--installed` 选择本机安装版。仅打包清单内的技能文件，不覆盖同名 ZIP。工作区和个人设置放在安装目录外。

</details>
