# 第 7 期 · 让 Agent 自动化操作浏览器

用 Playwright MCP 连接 Chrome 或 Edge，从一次搜索开始，演示如何让 Agent 在浏览器里执行任务。四个练习涵盖 LeetCode 刷题、网页小游戏、B 站关注列表整理和书籍信息采集。

[下载 PowerPoint](./07-让Agent自动化操作浏览器.pptx) · [观看动画预览](./full07/完整版预览.mp4) · [查看全页大图](./full07/全页预览.jpg)

用桌面版 PowerPoint 打开演示文稿。每页的动画自动播放，单击切换到下一页。讲者备注中包含演示步骤、提示词和参考链接。

![12 页演示文稿概览](./full07/全页预览.jpg)

## 重新制作

制作环境为 Windows、桌面版 PowerPoint、Node.js 和 Python。正文和讲者备注保存在 `full07/build.cjs`，动画设置保存在 `full07/animate.ps1`。以下命令在仓库根目录运行，生成的演示文稿会覆盖同名文件。

```powershell
npm install --no-save pptxgenjs@4.0.1
python -m pip install defusedxml
node full07/build.cjs
python full07/layout.py
powershell.exe -NoProfile -File .\full07\animate.ps1
python full07/finish.py
```

如需另行导出视频，先将已有预览移到其他位置，再运行 `powershell.exe -NoProfile -File .\full07\video.ps1`。

演示时请在本机配置自己的扩展令牌。请勿将令牌写入演示文稿或提交到仓库。

主题辅助脚本来自 [Anthropic 的 pptx 技能](https://github.com/anthropics/skills/tree/719bc4d770751e89b8937629f83a2f87bcdef070/skills/pptx)，随附[原始许可](./.agents/skills/pptx/LICENSE.txt)。
