# PPT 原位翻译 · Codex Skill

将英文或中英混排的 PowerPoint 课件译成可编辑的中文 PPTX。正文写回原文本框，表格保留单元格，重点图示可以加中文覆盖或旁注。支持多会话分包、断点续做和外部译稿抽验。

[下载独立 Skill 压缩包](https://github.com/XJR12/ppt-translate-skill/releases/latest/download/ppt-translate.zip) · [并行翻译说明](ppt-translate/references/workers.md) · [验收说明](ppt-translate/references/acceptance.md)

## 第一次使用

### 方法一 · 解压安装

1. 从上方链接下载 `ppt-translate.zip`，解压后找到包含 `SKILL.md` 的 `ppt-translate` 文件夹。
2. 把整个文件夹复制到 Codex 的 `skills` 目录。Windows 默认在文件资源管理器地址栏输入 `%USERPROFILE%\.codex\skills` 即可到达。macOS 和 Linux 的默认目录是 `~/.codex/skills`。如已设置 `CODEX_HOME`，使用该目录下的 `skills`。
3. 确认层级是 `skills/ppt-translate/SKILL.md`，再新开 Codex 会话，输入 `$ppt-translate` 并附上课件或路径。

从 GitHub 的 **Code → Download ZIP** 下载的是整个仓库。解压后只需复制里面的 `ppt-translate` 子目录。私有仓库的下载链接需先登录有权限的账号。

### 方法二 · 从源码安装

使用 Python 3.11 或更新版本，在终端执行以下命令。Windows 上也可用 `py -3` 代替 `python`。

```shell
git clone https://github.com/XJR12/ppt-translate-skill.git
cd ppt-translate-skill
python manage.py install
```

安装脚本只复制 Skill 所需的文件。相同版本会自动跳过，已有不同版本时会停止。更新时先导出备份，再将旧技能目录移到 skills 目录之外，然后安装新版。

## 怎样调用

在 Codex 对话中输入下面任意一条，并提供对应文件或路径。美元符号开头的是 Skill 名称，以下内容不用在 PowerShell 执行。

**完整翻译**

> $ppt-translate 翻译这个文件夹中的英文课件。中文用微软雅黑，英文用 Arial。保留专业缩写、公式、原表格和文字位置。能并行就按正文与图注分工，最终检查并交付可编辑 PPTX。

**交给其他会话或工具翻译**

> $ppt-translate 生成正文任务包、插图任务包和交接说明。停在可以领取任务的位置，先不要翻译。

**接收外部译稿**

> $ppt-translate 对照英文原件、中文 PPTX 和校对报告，抽查例题、关键图示和小结。发现问题另存修订版，并报告实际检查页码。

脚本负责提取、分包、回写和校验。翻译、看图与审核由当前助手或授权的执行者完成。脚本无需翻译 API 密钥，也不会自行调用外部模型。会话能否并行取决于运行环境；多会话共享同一工作区时可以独占领取任务。分属不同机器时，事先划分互不重叠的包号。

## 如何导出到另一台电脑

以下命令在**仓库根目录**运行。第一条导出仓库版本，第二条导出本机已安装的版本。选择所需的一条即可。

```shell
python manage.py export
python manage.py export --installed --output dist/my-ppt-translate.zip
```

默认输出 `dist/ppt-translate.zip`。把 ZIP 转移到另一台电脑，按“解压安装”操作。文件已存在时使用新的 `--output` 路径。导出按文件清单打包，不包含课件、任务、校样或项目词库；如果自己编辑过脚本和说明，分享前请检查这些内容。

## 运行要求与检查

- 管理脚本仅使用 Python 标准库。翻译工具还需要 lxml 和 Pillow，使用满足依赖的 Python 环境即可。若缺少依赖，建议在项目虚拟环境中安装。
- Windows 的 PowerPoint 桌面版可自动导出原页和译稿校样。其他环境可用 `--images` 提供实际导出的逐页 PNG。外部渲染和静态图不能确认 PowerPoint 的实际动画播放效果。
- 默认采用独立工作区，建议将其放在课件目录下的 `.整理/PPT翻译`。旧工程继续使用原工程程序，避免混用版本。新版用 `保留：具体原因` 显式表示原样保留，等号开头的公式仍可回写。

```shell
python -m pip install -r ppt-translate/scripts/engine/requirements.txt
python ppt-translate/scripts/engine/selftest.py
```

自测使用合成数据，检查并行领包、样式保护、等号、图注、签收版本和拒绝覆盖，不启动 Office。实际交付还应对照校样，重点看独立箭头与反应式、上下标、图中文字、标题横线和页脚。原题疑点请单独记录。
