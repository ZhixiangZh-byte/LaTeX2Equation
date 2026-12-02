# Windows Office 版

本版将 Word 正文或 PowerPoint 文本框中的 LaTeX 替换为可编辑的 Office 数学公式。解析在本机进行。

## 使用

- 输入 $E=mc^2$ 后让光标留在右侧，按 **Ctrl+Alt+Shift+M**。与公式右边只隔空格也可以。
- 支持 $…$、$$…$$、\(…\) 和 \[…\]。也可以选中一个不带定界符的 LaTeX 公式再按快捷键。
- 功能区的 **LaTeX2Equation → 转换 LaTeX** 执行同一操作。PowerPoint 中请先把焦点放在正在编辑的文本框里。
- 用 Office 的撤销功能可以恢复转换前的 LaTeX。解析失败时会提示出错原因并保留原文。
- 支持在公式内定义并使用宏。宏的作用域限于当前公式。
- 快捷键和按钮每次处理一个公式。已安装原版时，PowerPoint 的旧“ LaTeX公式 ”选项卡仍可用于原版批处理。

## 构建和安装

需求是桌面 Windows、已安装的 Microsoft 365 Word 和 PowerPoint、系统自带的 .NET Framework 4.x C# 编译器、tar.exe、PowerShell 和 Node.js 22 或以上。本机使用 Windows 11、Microsoft 365 x64 16.0.20527.20194、Node.js v24.22.0 验证。建议 Windows Microsoft 365 版本 2606 / 20131.20000 或更新。旧版本、32 位 Office、Mac 和网页版未验证。

在仓库根目录运行：

    ./scripts/build.ps1
    ./scripts/install.ps1

首次构建下载并验证固定版本 Temml 0.14.0。运行时只需要本机 Node.js，不调用网络。安装目标为当前用户的 LocalAppData\LatexOffice\bin，两个 Office 应用各注册一个同名 COM 加载项。若启动前已打开 Office，正常保存并重开应用即可加载。也可在“文件 → 选项 → 加载项 → COM 加载项”中连接。Node 不在 PATH 时，可以给安装脚本传入 -NodePath。

注销加载项：

    ./scripts/install.ps1 -Uninstall

关闭两个应用后，可在该目录中删除不再使用的安装版本。

## 测试和开发

- src/FormulaLocator.cs 识别定界符并计算要替换的文字范围。
- src/renderer.cjs 调用 Temml 输出 MathML。src/Renderer.cs 维护当前 Office 进程的解析子进程，并把浏览器样式翻译成 Office 能读的 MathML。
- src/OfficeInsertion.cs 调用两个 Office 的原生粘贴，附带撤销和剪贴板恢复。快速重试只发生在 Office 的第一次粘贴被拒绝且原文还在时。
- src/AddIn.cs 负责功能区和加载状态。键盘挂钩仅装在 Word 或 PowerPoint 的 Office 界面线程，且只处理指定组合键。
- tests/cases.json 是可分享的对抗样例。tests/office-roundtrip.ps1 在空白文档和演示文稿中测试转换，再检查 .docx 和 .pptx 的 OMML。
- tests/corpus.cjs 从指定的本地 Markdown 目录提取公式。样本和验证输出请写到已被 Git 忽略的 work/。
- tests/installed-shortcut.ps1 会短暂使用前台的测试窗口。它验证实际按键，可在安装后单独运行。后台套件只打开临时文件，但也会短暂使用系统剪贴板，建议与该脚本分开运行。

    ./tests/locator.ps1
    ./tests/office-roundtrip.ps1 -Output work/synthetic
    node tests/corpus.cjs 'D:\your\markdown\directory' work/local-corpus.json
    ./tests/office-roundtrip.ps1 -Corpus work/local-corpus.json -Output work/full
    ./tests/installed-shortcut.ps1

测试文档包含输入公式，生成后留在 work/，适合本地检查。如果报告中出现 review，查阅对抗测试记录确认它属于预期的 Office 表现差异还是回归。

参考：[Microsoft 365 的 MathML 支持](https://learn.microsoft.com/en-us/office/math/mathml) · [Temml](https://temml.org/docs/)
