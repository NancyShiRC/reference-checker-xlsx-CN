# reference-checker-xlsx-CN

这是我个人自用的 Reference Checker Skill 定制版，用来在不同电脑之间同步同一个 Codex skill。

## 原始出处

本 skill 的原始想法和主要框架来自：

https://github.com/Liuxiangjian-ai/reference-checker-skill

我尊重原作者的工作。这个仓库不是原项目的正式发布版，也不声称替代原项目或拥有原始项目作者身份。

我上传到自己的 GitHub 账户，只是为了跨设备同步我个人调整过的版本，方便在不同电脑上使用同一个 skill，而不是每台电脑都重新安装、重新修改。

如果需要查看原始 skill 的完整说明、摘要和最新更新，请回到原作者仓库查看。

## 我自己改动的重点

这个个人版本主要按我自己的使用习惯增加了：

- 参考文献核查完成后，要求同时输出 Markdown 报告和 Excel 表格。
- Excel 最右侧增加一列：`Main Issue / Suggested Fix 中文翻译`。
- 中文翻译列用于把问题和修改建议转成中文，方便我自己复核和给合作者查看。

## 我的同步工作流

### 1. 在一台电脑上调整 skill

在本机 Codex skills 目录里修改 skill，例如：

```text
<你的用户目录>\.codex\skills\reference-checker-skill
```

修改完成后，把定稿版本复制到本仓库目录。

### 2. 上传到 GitHub

进入本仓库目录：

```powershell
cd <你的本地仓库路径>\reference-checker-xlsx-CN
```

提交并上传：

```powershell
git add .
git commit -m "Update personal reference checker skill"
git push
```

### 3. 新电脑第一次使用

在新电脑上先 clone 我的个人仓库：

```powershell
git clone git@github.com:NancyShiRC/reference-checker-xlsx-CN.git
```

然后把仓库文件夹复制到 Codex skills 目录，例如：

```text
<你的用户目录>\.codex\skills\reference-checker-skill
```

复制完成后，重启 Codex。

### 4. 旧电脑以后更新

在已经 clone 过的电脑上进入仓库目录：

```powershell
cd <你的本地仓库路径>\reference-checker-xlsx-CN
git pull
```

然后再把更新后的仓库内容复制到 Codex skills 目录：

```text
<你的用户目录>\.codex\skills\reference-checker-skill
```

最后重启 Codex。

## 提醒

这个仓库只是我的个人同步用版本。原作者如果更新了原始 skill，我可以之后按需要手动对照原仓库再合并到自己的版本里。
