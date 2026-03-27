"""文档知识库提取工具
支持 Word (.docx) 和 PDF 文件，提取文字、表格、图片，
并利用 LLM 多模态能力分析图片，输出结构化 Markdown 知识库。
"""

import os
import base64
import json
import tkinter as tk
from tkinter import filedialog, messagebox
from pathlib import Path
from typing import Optional
import requests

try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass


try:
    import docx
    from docx.document import Document as DocxDocument
except ImportError:
    docx = None

try:
    import pdfplumber
except ImportError:
    pdfplumber = None

try:
    from PIL import Image
except ImportError:
    Image = None


class Config:
    """LLM 配置"""
    def __init__(self, config_path: str = "config.json"):
        self.config_path = config_path
        self.llm_url = ""
        self.api_key = ""
        self.model_name = ""
        self.provider = "openai"
        self.load()

    def load(self):
        env_provider = os.getenv("LLM_PROVIDER", "")
        self.llm_url = os.getenv("LLM_URL", "")
        self.api_key = os.getenv("LLM_API_KEY", "")
        self.model_name = os.getenv("LLM_MODEL_NAME", "")
        self.provider = env_provider.lower() if env_provider else "openai"

        if os.path.exists(self.config_path):
            with open(self.config_path, "r", encoding="utf-8") as f:
                data = json.load(f)
                if not self.llm_url:
                    self.llm_url = data.get("llm_url", "")
                if not self.api_key:
                    self.api_key = data.get("api_key", "")
                if not self.model_name:
                    self.model_name = data.get("model_name", "")
                if not env_provider:
                    self.provider = data.get("provider", "openai")

        if not self.llm_url and "anthropic" in self.model_name.lower():
            self.provider = "anthropic"

    def save(self):
        with open(self.config_path, "w", encoding="utf-8") as f:
            json.dump({
                "llm_url": self.llm_url,
                "api_key": self.api_key,
                "model_name": self.model_name,
                "provider": self.provider
            }, f, ensure_ascii=False, indent=2)


class LLMVisionClient:
    """LLM 多模态客户端"""
    def __init__(self, config: Config):
        self.config = config

    def encode_image(self, image_path: str) -> str:
        with open(image_path, "rb") as f:
            return base64.b64encode(f.read()).decode("utf-8")

    def analyze_image_openai(self, image_base64: str, prompt: str) -> str:
        payload = {
            "model": self.config.model_name or "gpt-4o",
            "messages": [
                {
                    "role": "user",
                    "content": [
                        {"type": "text", "text": prompt},
                        {"type": "image_url", "image_url": {"url": f"data:image/jpeg;base64,{image_base64}"}}
                    ]
                }
            ],
            "max_tokens": 2048
        }

        headers = {
            "Authorization": f"Bearer {self.config.api_key}",
            "Content-Type": "application/json"
        }

        response = requests.post(
            self.config.llm_url,
            json=payload,
            headers=headers,
            timeout=120
        )
        response.raise_for_status()
        result = response.json()
        return result.get("choices", [{}])[0].get("message", {}).get("content", "[无法解析响应]")

    def analyze_image_anthropic(self, image_base64: str, prompt: str) -> str:
        if not self.config.llm_url:
            self.config.llm_url = "https://api.anthropic.com/v1/messages"

        payload = {
            "model": self.config.model_name or "claude-3-5-sonnet-20241022",
            "max_tokens": 1024,
            "messages": [
                {
                    "role": "user",
                    "content": [
                        {"type": "text", "text": prompt},
                        {
                            "type": "image",
                            "source": {
                                "type": "base64",
                                "media_type": "image/jpeg",
                                "data": image_base64
                            }
                        }
                    ]
                }
            ]
        }

        headers = {
            "x-api-key": self.config.api_key,
            "anthropic-version": "2023-06-01",
            "Content-Type": "application/json"
        }

        response = requests.post(
            self.config.llm_url,
            json=payload,
            headers=headers,
            timeout=120
        )
        response.raise_for_status()
        result = response.json()
        return result.get("content", [{}])[0].get("text", "[无法解析响应]")

    def analyze_image(self, image_path: str, prompt: str = "请描述这张图片的内容，包括其中的文字、图表、布局等信息。") -> str:
        if not self.config.api_key:
            return "[LLM未配置，无法分析图片]"

        image_base64 = self.encode_image(image_path)

        try:
            if self.config.provider == "anthropic":
                return self.analyze_image_anthropic(image_base64, prompt)
            else:
                return self.analyze_image_openai(image_base64, prompt)
        except requests.exceptions.Timeout:
            return "[图片分析超时]"
        except requests.exceptions.RequestException as e:
            return f"[图片分析失败: {str(e)}]"


class DocProcessor:
    """文档处理器"""
    def __init__(self, vision_client: LLMVisionClient, output_dir: str = "output"):
        self.vision_client = vision_client
        self.output_dir = output_dir
        os.makedirs(output_dir, exist_ok=True)

    def extract_images_from_docx(self, doc_path: str) -> list:
        """从 docx 文件中提取图片"""
        images = []
        if docx is None:
            return images

        doc: DocxDocument = docx.Document(doc_path)
        for rel in doc.part.rels.values():
            if "image" in rel.reltype:
                image_part = rel.target_part
                image_bytes = image_part.blob
                partname = str(image_part.partname)
                image_name = partname.split("/")[-1]
                image_path = os.path.join(self.output_dir, "images", os.path.basename(doc_path).replace(".docx", ""))
                os.makedirs(image_path, exist_ok=True)
                full_path = os.path.join(image_path, image_name)
                with open(full_path, "wb") as f:
                    f.write(image_bytes)
                images.append(full_path)
        return images

    def extract_tables_from_docx(self, doc: DocxDocument) -> list:
        """从 docx 文件中提取表格"""
        tables = []
        for table in doc.tables:
            table_data = []
            for row in table.rows:
                row_data = [cell.text.strip() for cell in row.cells]
                table_data.append(row_data)
            if table_data:
                tables.append(table_data)
        return tables

    def process_docx(self, file_path: str) -> dict:
        """处理单个 docx 文件"""
        if docx is None:
            return {"error": "python-docx 未安装"}

        doc = docx.Document(file_path)
        content = {
            "file_name": os.path.basename(file_path),
            "file_type": "word",
            "text": [],
            "tables": self.extract_tables_from_docx(doc),
            "images": []
        }

        for para in doc.paragraphs:
            if para.text.strip():
                content["text"].append(para.text.strip())

        images = self.extract_images_from_docx(file_path)
        for img_path in images:
            description = self.vision_client.analyze_image(img_path)
            content["images"].append({
                "path": img_path,
                "description": description
            })

        return content

    def process_doc(self, file_path: str) -> dict:
        """处理单个 doc 文件"""
        content = {
            "file_name": os.path.basename(file_path),
            "file_type": "word",
            "text": [],
            "tables": [],
            "images": []
        }

        text = self._extract_doc_with_textract(file_path)
        if text:
            lines = [line.strip() for line in text.split('\n') if line.strip()]
            content["text"] = lines
            content["tables"] = self._extract_tables_from_text(text)
        else:
            text = self._extract_doc_with_com(file_path)
            if text:
                lines = [line.strip() for line in text.split('\n') if line.strip()]
                content["text"] = lines
                content["tables"] = self._extract_tables_from_text(text)
            else:
                content["text"] = ["[无法提取 .doc 文件内容，请尝试保存为 .docx 格式]"]

        return content

    def _extract_doc_with_textract(self, file_path: str) -> str:
        """使用 textract 提取 doc 文件"""
        try:
            import textract
            try:
                text = textract.process(file_path, encoding='utf-8', tesseract_layout='3').decode('utf-8')
            except Exception:
                text = textract.process(file_path, encoding='utf-8').decode('utf-8')
            return text
        except ImportError:
            return ""
        except Exception:
            return ""

    def _extract_doc_with_com(self, file_path: str) -> str:
        """使用 Windows COM 提取 doc 文件（仅 Windows）"""
        if os.name != 'nt':
            return ""

        try:
            import win32com.client
            word = win32com.client.Dispatch("Word.Application")
            word.Visible = False
            doc = word.Documents.Open(os.path.abspath(file_path))
            text = doc.Content.Text
            doc.Close(False)
            word.Quit()
            return text
        except Exception:
            return ""

    def _extract_tables_from_text(self, text: str) -> list:
        """从文本中提取表格（识别制表符分隔的数据）"""
        tables = []
        lines = text.split('\n')
        table_data = []

        for line in lines:
            if '\t' in line:
                cells = [cell.strip() for cell in line.split('\t')]
                if len(cells) > 1:
                    table_data.append(cells)
                elif table_data:
                    tables.append(table_data)
                    table_data = []
            elif table_data:
                tables.append(table_data)
                table_data = []

        if table_data:
            tables.append(table_data)

        return tables

    def extract_images_from_pdf(self, pdf_path: str) -> list:
        """从 PDF 中提取图片"""
        images = []
        if pdfplumber is None or Image is None:
            return images

        with pdfplumber.open(pdf_path) as pdf:
            for page_num, page in enumerate(pdf.pages):
                page_images = page.images
                for img_idx, img in enumerate(page_images):
                    try:
                        x0 = img.get("x0", 0)
                        y0 = img.get("top", 0)
                        x1 = img.get("x1", 100)
                        y1 = img.get("bottom", 100)
                        width = int(x1 - x0)
                        height = int(y1 - y0)

                        if width > 10 and height > 10:
                            pil_image = page.to_image(resolution=200)
                            cropped = pil_image.original.crop((x0, y0, x1, y1))

                            image_dir = os.path.join(self.output_dir, "images", os.path.basename(pdf_path).replace(".pdf", ""))
                            os.makedirs(image_dir, exist_ok=True)
                            image_path = os.path.join(image_dir, f"page{page_num+1}_img{img_idx+1}.png")
                            cropped.save(image_path)
                            images.append(image_path)
                    except Exception:
                        continue
        return images

    def extract_tables_from_pdf(self, pdf_path: str) -> list:
        """从 PDF 中提取表格"""
        tables = []
        if pdfplumber is None:
            return tables

        with pdfplumber.open(pdf_path) as pdf:
            for page in pdf.pages:
                page_tables = page.extract_tables()
                if page_tables:
                    for table in page_tables:
                        if table:
                            cleaned = []
                            for row in table:
                                if any(cell for cell in row):
                                    cleaned.append([str(cell).strip() if cell else "" for cell in row])
                            if cleaned:
                                tables.append(cleaned)
        return tables

    def process_pdf(self, file_path: str) -> dict:
        """处理单个 PDF 文件"""
        if pdfplumber is None:
            return {"error": "pdfplumber 未安装"}

        content = {
            "file_name": os.path.basename(file_path),
            "file_type": "pdf",
            "text": [],
            "tables": self.extract_tables_from_pdf(file_path),
            "images": []
        }

        with pdfplumber.open(file_path) as pdf:
            for page_num, page in enumerate(pdf.pages):
                text = page.extract_text()
                if text:
                    lines = [line.strip() for line in text.split("\n") if line.strip()]
                    content["text"].append(f"--- 第 {page_num + 1} 页 ---")
                    content["text"].extend(lines)

        images = self.extract_images_from_pdf(file_path)
        for img_path in images:
            description = self.vision_client.analyze_image(img_path)
            content["images"].append({
                "path": img_path,
                "description": description
            })

        return content


class KnowledgeBaseGenerator:
    """知识库生成器"""
    def __init__(self, processor: DocProcessor):
        self.processor = processor

    def table_to_markdown(self, table: list) -> str:
        if not table:
            return ""
        header = table[0]
        markdown = "| " + " | ".join(header) + " |\n"
        markdown += "| " + " | ".join(["---"] * len(header)) + " |\n"
        for row in table[1:]:
            markdown += "| " + " | ".join(row) + " |\n"
        return markdown

    def content_to_markdown(self, content: dict) -> str:
        lines = []
        lines.append(f"# {content['file_name']}\n")
        lines.append(f"**文件类型**: {content['file_type'].upper()}\n")

        if content.get('text'):
            lines.append("\n## 文本内容\n")
            for para in content['text']:
                lines.append(f"{para}\n")

        if content.get('tables'):
            lines.append("\n## 表格\n")
            for idx, table in enumerate(content['tables'], 1):
                lines.append(f"\n### 表格 {idx}\n")
                lines.append(self.table_to_markdown(table))

        if content.get('images'):
            lines.append("\n## 图片\n")
            for img in content['images']:
                lines.append(f"**图片**: {os.path.basename(img['path'])}\n")
                lines.append(f"**描述**: {img['description']}\n")

        return "\n".join(lines)

    def generate(self, contents: list):
        generated_files = []
        for content in contents:
            if "error" in content:
                continue

            base_name = os.path.splitext(content['file_name'])[0]
            md_file = os.path.join(self.processor.output_dir, f"{base_name}.md")

            with open(md_file, "w", encoding="utf-8") as f:
                f.write(self.content_to_markdown(content))

            generated_files.append(md_file)

        return generated_files
        return output_path


class ConfigDialog:
    """配置对话框"""
    def __init__(self, config: Config, parent=None):
        self.config = config
        self.result = None

        self.dialog = tk.Toplevel(parent)
        self.dialog.title("LLM 配置")
        self.dialog.geometry("500x280")
        self.dialog.resizable(False, False)
        if parent:
            self.dialog.transient(parent)

        tk.Label(self.dialog, text="LLM URL:", font=("Arial", 12)).pack(pady=5)
        self.url_entry = tk.Entry(self.dialog, width=60)
        self.url_entry.insert(0, config.llm_url)
        self.url_entry.pack()

        tk.Label(self.dialog, text="API Key:", font=("Arial", 12)).pack(pady=5)
        self.key_entry = tk.Entry(self.dialog, width=60, show="*")
        self.key_entry.insert(0, config.api_key)
        self.key_entry.pack()

        tk.Label(self.dialog, text="模型名称:", font=("Arial", 12)).pack(pady=5)
        self.model_entry = tk.Entry(self.dialog, width=60)
        self.model_entry.insert(0, config.model_name)
        self.model_entry.pack()

        tk.Label(self.dialog, text="Provider:", font=("Arial", 12)).pack(pady=5)
        self.provider_var = tk.StringVar(value=config.provider)
        provider_frame = tk.Frame(self.dialog)
        provider_frame.pack()
        tk.Radiobutton(provider_frame, text="OpenAI", variable=self.provider_var, value="openai").pack(side=tk.LEFT, padx=10)
        tk.Radiobutton(provider_frame, text="Anthropic", variable=self.provider_var, value="anthropic").pack(side=tk.LEFT, padx=10)

        btn_frame = tk.Frame(self.dialog)
        btn_frame.pack(pady=20)

        tk.Button(btn_frame, text="保存", command=self.save, width=15, height=2).pack(side=tk.LEFT, padx=10)
        tk.Button(btn_frame, text="跳过(不使用LLM)", command=self.skip, width=15, height=2).pack(side=tk.LEFT, padx=10)
        tk.Button(btn_frame, text="取消", command=self.cancel, width=15, height=2).pack(side=tk.LEFT, padx=10)

        self.dialog.protocol("WM_DELETE_WINDOW", self.cancel)
        self.config.result = None
        self.dialog.wait_window()

    def save(self):
        self.config.llm_url = self.url_entry.get().strip()
        self.config.api_key = self.key_entry.get().strip()
        self.config.model_name = self.model_entry.get().strip()
        self.config.provider = self.provider_var.get()
        self.config.save()
        self.result = "save"
        self.config.result = "save"
        self.dialog.destroy()

    def skip(self):
        self.result = "skip"
        self.config.result = "skip"
        self.dialog.destroy()

    def cancel(self):
        self.result = "cancel"
        self.config.result = "cancel"
        self.dialog.destroy()


class FolderSelector:
    """文件夹选择器"""
    @staticmethod
    def select(parent=None) -> Optional[str]:
        if parent:
            folder = filedialog.askdirectory(title="选择包含文档的文件夹", parent=parent)
            return folder
        else:
            root = tk.Tk()
            root.withdraw()
            folder = filedialog.askdirectory(title="选择包含文档的文件夹")
            root.destroy()
            return folder


class DocReaderApp:
    """主应用程序"""
    def __init__(self):
        self.config = Config()
        self.output_dir = "output"
        os.makedirs(self.output_dir, exist_ok=True)

    def run(self):
        print("[DEBUG] 程序启动")
        print(f"[DEBUG] LLM配置: provider={self.config.provider}, url={self.config.llm_url}, model={self.config.model_name}")

        root = tk.Tk()
        root.withdraw()

        folder = FolderSelector.select(parent=root)
        print(f"[DEBUG] 文件夹选择完成: {folder}")

        if not folder:
            print("[DEBUG] 未选择文件夹")
            root.destroy()
            return

        vision_client = LLMVisionClient(self.config)
        processor = DocProcessor(vision_client, self.output_dir)
        generator = KnowledgeBaseGenerator(processor)

        docx_files = list(Path(folder).rglob("*.docx"))
        doc_files = list(Path(folder).rglob("*.doc"))
        pdf_files = list(Path(folder).rglob("*.pdf"))
        all_files = docx_files + doc_files + pdf_files
        print(f"[DEBUG] 找到文件: docx={len(docx_files)}, doc={len(doc_files)}, pdf={len(pdf_files)}")

        if not all_files:
            print("[DEBUG] 未找到 .doc/.docx 或 .pdf 文件")
            root.destroy()
            return

        contents = []
        processed = 0

        for file_path in all_files:
            print(f"[DEBUG] 开始处理: {file_path.name}")
            file_str = str(file_path)
            if file_str.endswith(".docx"):
                content = processor.process_docx(file_str)
            elif file_str.endswith(".doc"):
                content = processor.process_doc(file_str)
            elif file_str.endswith(".pdf"):
                content = processor.process_pdf(file_str)
            else:
                continue

            contents.append(content)
            processed += 1
            print(f"[DEBUG] 已处理: {file_path.name} ({processed}/{len(all_files)})")

        print("[DEBUG] 开始生成 md 文件...")
        generated_files = generator.generate(contents)
        print(f"[DEBUG] 已生成 {len(generated_files)} 个 md 文件")

        files_list = "\n".join([os.path.basename(f) for f in generated_files])
        messagebox.showinfo("完成", f"已生成 {len(generated_files)} 个 md 文件\n\n{files_list}\n\n保存位置: {self.output_dir}")

        root.destroy()

        print(f"\n处理完成！")
        print(f"输出目录: {self.output_dir}")
        print(f"生成的文件:")
        for f in generated_files:
            print(f"  - {os.path.basename(f)}")


if __name__ == "__main__":
    app = DocReaderApp()
    app.run()
