# LaTeX2Equation

LaTeX2Equation 是适用于 Windows 版 Microsoft 365 Word 和 PowerPoint 的加载项。它将文档或文本框中的 LaTeX 转成可编辑的 Office 公式，转换在本机完成。

## 快速上手

1. 在 Word 正文或 PowerPoint 文本框中输入 `$E=mc^2$`。
2. 将光标留在公式末尾，按 **Ctrl+Alt+Shift+M**。也可以点击功能区的 **LaTeX2Equation → 转换 LaTeX**。

支持 `$…$`、`$$…$$`、`\(…\)` 和 `\[…\]` 四种定界符。也可以选中一个不带定界符的 LaTeX 表达式再转换。每次处理一个公式。转换失败会提示原因并保留原文，成功后可用 Office 的撤销功能恢复 LaTeX。

## 构建与安装

需要 Windows 桌面版 Microsoft 365、Node.js 22 或以上、PowerShell、`tar.exe` 和 Windows .NET Framework 4.x C# 编译器。已在 Windows 11 和 Microsoft 365 x64 16.0.20527.20194 上验证。更早的 Office 版本、32 位 Office、Mac 和网页版未验证。

在仓库根目录运行以下命令。

```powershell
./scripts/build.ps1
./scripts/install.ps1
```

首次构建会下载并校验 Temml 0.14.0。安装脚本为当前 Windows 用户注册两个 Office 加载项。安装后，如 Word 或 PowerPoint 已打开，请保存文档并重新打开应用。若 Node.js 不在 `PATH` 中，可为安装脚本指定 `-NodePath`。

卸载时运行 `./scripts/install.ps1 -Uninstall`。

## 验证与兼容性

- 已在 Word 和 PowerPoint 中实测快捷键，并从保存的文件中确认生成原生分式。
- 从五份 Markdown 提取的 432 处公式在两个应用中全部通过原生公式检查。额外核对了字母数字内容，以及分式、根式和矩阵的数量。
- 本机批量测试中，解析加插入的中位耗时为 Word **84 毫秒**、PowerPoint **65 毫秒**。该测量不含首次启动解析器和界面响应。
- Word 的 MathML 导入未保留测试中的局部颜色。两款应用均未保留精确空白宽度。TikZ 和未定义命令会提示失败。

[构建细节与复测命令](docs/USAGE.md) · [对抗测试与失败归因](docs/VALIDATION.md)
