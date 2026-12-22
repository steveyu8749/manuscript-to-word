# manuscript-to-word

把 Markdown 手稿的指定章节誊写到已有 Word 论文。沿用原文档的样式和编号，行内变量保留斜体和上下标，独立公式使用 10 pt 的可编辑 MathType 对象。PNG 按各自的导出尺寸插入，表格可直接编辑。

## 安装

在 PowerShell 中运行一次，安装到当前用户的 [Codex 技能目录](https://learn.chatgpt.com/docs/build-skills)。

```powershell
git clone https://github.com/steveyu8749/manuscript-to-word.git "$HOME/.agents/skills/manuscript-to-word"
```

打开目标 Word 文件，在本机 Codex 对话中提供手稿和图片路径。可以这样说

> $manuscript-to-word 把 manuscript.md 的第 3 节更新到当前打开的论文，图片在 figures 文件夹。其他章节保持不变。

## MathType 公式

公式脚本需要 Windows 桌面版 Word、已启用的 MathType 7 Word 加载项和 [uv](https://docs.astral.sh/uv/)。在仓库根目录可单独试用。

```powershell
'y=\frac{a}{b}' | Set-Content equations.txt -Encoding utf8
uv run scripts/mathtype.py equations.txt equations.docx
```

每行一条 LaTeX，不带定界符或编号。脚本在独立 Word 实例里生成新文件，校验对象类型和主字号，拒绝覆盖已有文件。若无法自动定位字号预置，可用 `--prefs` 指定本机 `Times+Symbol 10.eqp` 的路径。
