# doc2markdown

把 `.doc` 和 `.docx` 文件转成 Markdown 的小工具，同时提供 CLI 和 Python API。

## 功能特性

- 支持 **.docx**（Word 2007+）和 **.doc**（Word 97-2003，二进制格式）
- 自动选择最优转换引擎，按优先级：
  1. **pandoc**（如已安装）— 对两种格式效果都最好
  2. **mammoth** + **html2text** — 处理 .docx（保留标题、列表、表格、链接、图片）
  3. **LibreOffice**（`soffice`）— 把 .doc 转成 .docx 后再用 mammoth
  4. **antiword / catdoc** — 纯文本回退（.doc）
- 可选：抽取内嵌图片到独立目录
- 既可作为命令行工具，也可作为 Python 库使用

## 安装

需要 Python 3.8+。推荐用 [uv](https://github.com/astral-sh/uv) 或 venv：

```bash
# 推荐：使用 uv
uv venv
uv pip install -r requirements.txt

# 或者使用 pip
python -m venv .venv
.venv\Scripts\activate          # Windows
source .venv/bin/activate       # macOS / Linux
pip install -r requirements.txt
```

### 可选外部工具（自动检测，无需配置）

为了获得最好的转换质量，建议安装其中一个：

| 工具             | 覆盖         | 安装                                            |
| ---------------- | ------------ | ----------------------------------------------- |
| **pandoc**       | .doc / .docx | https://pandoc.org/installing.html              |
| **LibreOffice**  | .doc / .docx | https://www.libreoffice.org/download/           |
| **antiword**     | .doc         | `choco install antiword` / `brew install antiword` |

## 用法

### 命令行

```bash
# 基本用法：输出到文件
python doc2md.py report.docx report.md

# 省略输出文件名：自动生成 input.md
python doc2md.py report.docx

# 输出到标准输出
python doc2md.py report.docx -

# 显示帮助
python doc2md.py --help
```

### Python API

```python
from doc2md import convert

# 转换并保存
convert("report.docx", "report.md")

# 只返回字符串
md_text = convert("report.docx")

# 自定义选项
md_text = convert(
    "report.docx",
    engine="pandoc",             # 强制使用某个引擎
    extract_images="./images",   # 抽取图片到目录
)
```

## 转换引擎选择

工具按以下顺序尝试可用引擎：

1. **`pandoc`**（如果已安装）— 对 .doc 和 .docx 都支持，输出质量最高
2. **`mammoth`**（Python 库）— 处理 .docx，对样式、标题、列表、表格支持很好
3. **`libreoffice`**（外部工具）— 把 .doc 转成 .docx 后再用 mammoth
4. **`antiword` / `catdoc`**（外部工具）— .doc 的纯文本回退

可以通过 `--engine` 或 `engine=` 强制指定某个引擎。

## 项目结构

```
doc2markdown/
├── doc2md.py            # 主程序（CLI + 库）
├── publish_to_github.ps1  # 一键发布到 GitHub（可选）
├── requirements.txt
├── LICENSE
├── tests/
│   └── test_doc2md.py
└── examples/            # 放测试用的 .doc / .docx
```

## 发布到 GitHub

仓库里附带了 `publish_to_github.ps1`，可以一键把整个项目推到一个新的 GitHub 仓库，**不需要安装 git 或 gh CLI**。

```powershell
# 1. 准备一个 GitHub Personal Access Token
#    https://github.com/settings/tokens  -> "Generate new token (classic)"
#    勾选 repo 权限。复制 token（形如 ghp_...）。

# 2. 在本 shell 里设置 token（不会写入磁盘历史）
$env:GITHUB_TOKEN = "ghp_xxxxxxxxxxxxxxxxxxxx"

# 3. 运行脚本（默认会创建公开仓库 doc2markdown）
.\publish_to_github.ps1

# 自定义仓库名 / 可见性：
.\publish_to_github.ps1 -RepoName "doc2md" -Visibility private
```

脚本会用 GitHub REST API：

- 解析 token 对应的用户名
- 创建仓库（已存在则直接复用）
- 把所有项目文件作为 blob 上传
- 创建 tree、单个 initial commit、以及 `main` 分支的 ref

完成后会输出仓库 URL，例如 `https://github.com/<your-username>/doc2markdown`。

### 手动方式（用 git）

如果想用 git 走常规流程：

```bash
git init
git add .
git commit -m "Initial commit: doc2markdown tool"
git branch -M main
git remote add origin https://github.com/<your-username>/doc2markdown.git
git push -u origin main
```

## 许可

MIT — 见 [LICENSE](LICENSE)。
