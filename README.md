# PPT 原位翻译 · Codex Skill v2.0

把英文或中英混排课件译成可编辑的中文 PPTX。正文写回原文本框，表格保留单元格，重点图示可以加中文覆盖或旁注。

**可以中途停，换个 AI 接着做。** 你只要决定这轮做到哪一步。已保存的译文、任务和校样留在项目目录，接手者不需要上一段聊天记录。

[下载 v2.0 安装包](https://github.com/XJR12/ppt-translate-skill/releases/download/v2.0.0/ppt-translate.zip) · [接力说明](ppt-translate/references/handoff.md) · [翻译分工](ppt-translate/references/workers.md) · [审核与复校](ppt-translate/references/acceptance.md) · [保留的 v1.0](https://github.com/XJR12/ppt-translate-skill/releases/tag/v1.0.0)

## 第一次用，只要说一句话

> $ppt-translate 帮我翻译这些课件。

如果你还没有指定何时停，助手会先说明断点，然后问你：

> 你希望我直接翻译、检查并交付，还是只准备好任务包，停下来等你调度？

等你选好才开始。已经明确说了“只准备”“只翻译”“只审核”或“直接完成”，就按你说的做。你不必操作命令行，也不需要逐包分配任务。

## 四种分工

| 这轮想做什么 | 可以直接发给助手 | 何时停 |
|---|---|---|
| 准备 | `$ppt-translate 准备第 3、4 章，稍后我交给另一个 AI 翻译。` | 给出工作区和两段交接提示词，任务保持可领取 |
| 翻译 | `$ppt-translate 只翻第 3 章正文和图注，并行处理，提交后停。` | 保存译文、自检并提交，报告疑点，等人安排审核 |
| 审核 | `$ppt-translate 只抽查第 3 章，列明检查页码和需要返工的包号。` | 给出本轮报告，不自行补翻或发布 |
| 全流程 | `$ppt-translate 直接完成全部课件，检查排版后交付可编辑 PPTX。` | 翻译、复核、修订并交付，注明哪些内容未验证 |

只需要一套工具时也可以说“只准备工具，暂时不建任务”。如果想看风格，直接指定几页作为样稿。

## 怎样把工作交给另一个 AI

1. **准备。** 把原件和需要处理的章节交给第一个助手。它建立独立工作区，自测并准备原页和任务，返回可转发的翻译、审核提示词。
2. **翻译。** 把第一段提示词交给能访问工作区的助手。它按章节和正文、图注分工，每次只读必要的包和原页。接手者不需要安装这个 Skill。分处不同机器时，要同时提供获准共享的文件并提前划分包号。
3. **审核。** 将第二段提示词和工作区交给未参与该章翻译的会话。审核者核对原文、实物和校样，给出定位明确的返工项。只要求审核时停在报告。
4. **续做。** 换会话后给出工作区路径、范围和本轮终点即可。比如“继续第 4 章，只做剩余图注，交回后停”。已保存的部分可以保留，尚未写入文件的内容无法恢复。

角色分工由助手按说明执行。工具能协调共享目录的领包、检查答卷和校样版本，不能鉴别背后是哪一个模型。单会话自检与独立审核分别记录。并发能力取决于所用环境，工具不会自动登录或调用外部模型。

## 安装与更新

1. 下载上方的独立 ZIP 并解压。找到包含 `SKILL.md` 的 `ppt-translate` 文件夹。
2. 将整个文件夹放进 Codex 的 `skills` 目录。Windows 默认位置为 `%USERPROFILE%\.codex\skills`，macOS 和 Linux 为 `~/.codex/skills`。已设置 `CODEX_HOME` 时使用其中的 `skills` 目录。
3. 确认层级为 `skills/ppt-translate/SKILL.md`。新开会话，输入 `$ppt-translate` 并附上文件或路径。

使用 GitHub 的 **Code → Download ZIP** 会拿到整个仓库，只复制其中的 `ppt-translate` 子目录即可。升级前备份原技能目录和自行添加的文件。v2.0 调整了对话入口、分工说明和交接规则，沿用 v1.0 的任务引擎。已经创建的旧工作区继续按原工程的工具和协议续做，无需重新建包。

## 运行条件

- 用户在对话里安排工作。执行者需要能读写项目文件的环境。离线脚本需要 Python 3.11+、lxml 和 Pillow，依赖见 [requirements.txt](ppt-translate/scripts/engine/requirements.txt)。翻译由助手完成，无需另外提供翻译 API 密钥。
- Windows PowerPoint 桌面版支持原页和译稿校样导出。其他环境可导入实际渲染的逐页 PNG。只能读写文件的助手可填写已分配的答卷，由具备运行权限的助手导入和检查。
- 校样导出成功不代表逐页人工检查过。验收时分别报告程序检查、渲染数量、实际目视页码、动画与外链等未验证事项。原题疑点单列，不擅改数据。

<details>
<summary>维护者可选的安装、自测和导出方式</summary>

在仓库根目录使用已有的管理脚本。安装会跳过相同版本，不覆盖不同版本。更新时先备份，移出旧技能目录后再安装。

```shell
python manage.py install
python ppt-translate/scripts/engine/selftest.py
python manage.py export
python manage.py export --installed --output dist/my-ppt-translate.zip
```

两种导出方式分别使用仓库版和本机安装版。按清单打包，已有同名文件会停止。不要把课件、工作区或个人笔记加入分发包。

</details>
