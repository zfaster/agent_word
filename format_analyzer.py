import os
from typing import Optional
import pypdf
from docx import Document
from langchain_openai import ChatOpenAI
from langchain_core.prompts import ChatPromptTemplate
from langchain_core.output_parsers import StrOutputParser

class FormatAnalyzer:
    def __init__(self, api_key: str, base_url: str, model: str):
        self.llm = ChatOpenAI(
            api_key=api_key,
            base_url=base_url,
            model=model,
            temperature=0.2
        )

    def _extract_text_from_pdf(self, file_path: str) -> str:
        text = ""
        try:
            with open(file_path, 'rb') as file:
                reader = pypdf.PdfReader(file)
                for page in reader.pages:
                    text += page.extract_text() + "\n"
        except Exception as e:
            return f"Error reading PDF: {str(e)}"
        return text

    def _extract_text_from_docx(self, file_path: str) -> str:
        text = ""
        try:
            doc = Document(file_path)
            for para in doc.paragraphs:
                text += para.text + "\n"
            for table in doc.tables:
                for row in table.rows:
                    for cell in row.cells:
                        text += cell.text + " "
                    text += "\n"
        except Exception as e:
            return f"Error reading DOCX: {str(e)}"
        return text

    def analyze_file(self, file_path: str) -> str:
        """
        Analyzes the uploaded file (PDF or DOCX) and extracts formatting requirements.
        """
        ext = os.path.splitext(file_path)[1].lower()
        if ext == '.pdf':
            content = self._extract_text_from_pdf(file_path)
        elif ext in ['.docx', '.doc']:
            content = self._extract_text_from_docx(file_path)
        else:
            return "Unsupported file format. Please upload PDF or DOCX."

        if not content.strip():
            return "Could not extract text from the file."

        # Prompt for analysis
        prompt = ChatPromptTemplate.from_template(
            """
            你是一位专业的文档格式分析专家。
            你的任务是分析以下文本，该文本代表“课程报告格式要求”或模板描述。
            
            请将格式规则提取并总结为一个清晰、结构化的列表。
            重点关注：
            1. 字体（类型、大小、颜色），针对标题、正文、图注等。
            2. 段落设置（缩进、行距、对齐方式）。
            3. 页边距和页面布局。
            4. 标题样式和编号。
            5. 图表格式。
            6. 任何其他特定的布局说明。

            请以清晰的中文文本描述输出结果，以便后续作为指令供另一个AI用于格式化文档。
            
            文档内容：
            {content}
            """
        )

        chain = prompt | self.llm | StrOutputParser()
        
        try:
            # If content is too long, we might need to truncate or chunk. 
            # For now, let's assume the requirements doc is reasonable in size (< 10k tokens).
            # If it's huge, we'd need a map-reduce chain, but requirements docs are usually short.
            return chain.invoke({"content": content[:20000]}) 
        except Exception as e:
            return f"Error during analysis: {str(e)}"
