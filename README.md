# 文档知识库提取工具

一个使用 Python 开发的桌面工具，可以自动读取文件夹中的 Word (.docx) 和 PDF 文件，利用 LLM 多模态能力分析图片，输出结构化的 Markdown 知识库。

## 功能特性

- 支持读取 Word (.docx) 文件
- 支持读取旧版 Word (.doc) 文件
- 支持读取 PDF 文件
- 自动提取文字内容
- 自动提取表格并转换为 Markdown 格式
- 自动提取图片并使用 LLM 多模态能力分析图片内容
- 输出结构化的 Markdown 知识库
- 可配置的 LLM API（支持 OpenAI 和 Anthropic 兼容 API）

## 安装依赖

```bash
pip install -r requirements.txt
```

## 配置 LLM

LLM 配置支持两种方式：**环境变量（.env 文件）** 和 **配置文件（config.json）**。

### 方式一：使用 .env 文件（推荐）

在项目根目录创建 `.env` 文件：

```bash
cp .env.example .env
```

编辑 `.env` 文件：

```env
LLM_URL=https://api.openai.com/v1/chat/completions
LLM_API_KEY=your-api-key-here
LLM_MODEL_NAME=gpt-4o
LLM_PROVIDER=openai
```

**Provider 选项：**
- `openai` - OpenAI 兼容 API（默认）
- `anthropic` - Anthropic API

使用 Anthropic 时，可以只配置 `LLM_API_KEY` 和 `LLM_MODEL_NAME`（如 `claude-3-5-sonnet-20241022`），URL 会自动使用默认地址。

### 方式二：使用 config.json

首次运行时会弹出配置对话框，你需要填写：

- **LLM URL**: LLM API 的地址，例如 `https://api.openai.com/v1/chat/completions`
- **API Key**: 你的 API 密钥
- **模型名称**: 例如 `gpt-4o`、`gpt-4-vision-preview` 等

配置会保存到 `config.json` 文件中。

### 优先级

`.env` 文件的优先级高于 `config.json`，这意味着如果同时存在两者，将使用 `.env` 中的值。

## 使用方法

1. 运行程序：
   ```bash
   python doc_reader.py
   ```

2. 在弹出的配置窗口中填写 LLM 信息（或选择"跳过"不使用图片分析）

3. 选择包含 Word/PDF 文件的文件夹

4. 程序会自动处理所有文档并生成知识库

5. 输出文件位于 `output/` 目录下：
   - `knowledge_base.md` - 知识库主文件
   - `images/` - 提取的图片文件

## 输出格式

生成的 Markdown 文件结构如下：

```markdown
# 知识库

## 文件名.docx / 文件名.pdf

**文件类型**: WORD / PDF

## 文本内容

[提取的文字内容]

## 表格

[表格的 Markdown 格式]

## 图片

**图片**: image1.png
**描述**: [LLM 对图片的描述]

---

[下一个文件...]
```

## 注意事项

- PDF 图片提取依赖 pdfplumber 库
- 使用 LLM 分析图片需要有效的 API Key 和配额
- 处理大量文件时可能需要较长时间（尤其是需要分析图片时）
- 确保 LLM API 可访问且网络连接正常
