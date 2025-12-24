import json
import time
import os
import inspect
from typing import List, Dict, Any, Callable, Tuple
from docx import Document
from docx.table import Table, _Cell
from docx.text.paragraph import Paragraph
from langchain_openai import ChatOpenAI
from langchain_core.prompts import ChatPromptTemplate
from langchain_core.output_parsers import JsonOutputParser

import docx_utils as du

class DocumentProcessor:
    def __init__(self, api_key: str, base_url: str, model: str):
        self.llm = ChatOpenAI(
            api_key=api_key,
            base_url=base_url,
            model=model,
            temperature=0.2,
            model_kwargs={"response_format": {"type": "json_object"}}
        )
        self.tools_meta = self._scan_tools()
        self.utils_doc = self._build_tools_doc()
        self.runtime_ctx = {"last_table": None}

    def _scan_tools(self) -> Dict[str, tuple]:
        tools = {}
        # Tools to exclude from LLM visibility to prevent misuse
        excluded_tools = {"set_run_style", "set_cell_text"}
        
        for name, fn in vars(du).items():
            if name.startswith("_") or not inspect.isfunction(fn):
                continue
            if name in excluded_tools:
                continue
                
            sig = inspect.signature(fn)
            doc_str = (fn.__doc__ or "").strip()
            intro = doc_str.splitlines()[0] if doc_str else ""
            tools[name] = (fn, sig, intro)
        return tools

    def _build_tools_doc(self) -> str:
        lines = ["【Available Tools】"]
        for name, (_, sig, intro) in self.tools_meta.items():
            lines.append(f"{name}{sig}  –  {intro}")
        return "\n".join(lines)

    def process_document(self, input_path: str, output_path: str, format_requirements: str, progress_callback: Callable[[str, float], None] = None):
        """
        Main method to process the document.
        """
        if progress_callback:
            progress_callback("正在加载文档...", 0.05)
        
        doc = du.open_docx(input_path)
        structure = du.export_docx_structure(doc)
        blocks = structure["blocks"]
        total_blocks = len(blocks)
        
        if total_blocks == 0:
            if progress_callback:
                progress_callback("文档为空。", 1.0)
            return

        # Chunking configuration
        CHUNK_SIZE = 20  # Number of blocks per chunk
        chunks = [blocks[i:i + CHUNK_SIZE] for i in range(0, total_blocks, CHUNK_SIZE)]
        total_chunks = len(chunks)

        if progress_callback:
            progress_callback(f"文档已分割为 {total_chunks} 个块。开始处理...", 0.1)

        for i, chunk in enumerate(chunks):
            chunk_index = i + 1
            
            # Construct prompt for this chunk
            prompt = self._build_prompt(chunk, format_requirements)
            
            if progress_callback:
                current_progress = 0.1 + (0.8 * (i / total_chunks))
                progress_callback(f"正在处理第 {chunk_index}/{total_chunks} 块...", current_progress)
            else:
                current_progress = 0.0

            try:
                # Call LLM
                commands = self._call_llm(prompt)
                
                # Execute commands
                executed_count = self._execute_commands(doc, commands, progress_callback, current_progress)
                if progress_callback:
                    progress_callback(f"块 {chunk_index} 处理完毕，共执行 {executed_count} 项修改。", current_progress)
                
            except Exception as e:
                print(f"Error processing chunk {chunk_index}: {e}")
                if progress_callback:
                    progress_callback(f"处理块 {chunk_index} 时出错: {e}", current_progress)
                # Continue to next chunk even if one fails
        
        if progress_callback:
            progress_callback("正在保存文档...", 0.95)
        
        saved_path = du.save_docx(doc, output_path)
        
        if progress_callback:
            if os.path.abspath(saved_path) != os.path.abspath(output_path):
                progress_callback(f"文件被占用，已另存为: {os.path.basename(saved_path)}", 1.0)
            else:
                progress_callback("保存完成。", 1.0)
            progress_callback("处理完成！", 1.0)

    def _build_prompt(self, chunk_structure: List[Dict[str, Any]], requirements: str) -> str:
        return f"""
        You are a professional document formatter.
        Your goal is to modify the following document section to meet the specific Format Requirements.

        【Format Requirements】
        {requirements}

        【Available Tools】
        {self.utils_doc}

        【Current Document Section Structure】
        {json.dumps(chunk_structure, ensure_ascii=False, indent=2)}

        【Instructions】
        1. Analyze the current structure against the requirements.
        2. Generate a list of `docx_utils` commands to fix any formatting issues (font, size, alignment, spacing, etc.).
        3. The "index" in the structure corresponds to the paragraph/table index in the document. USE THIS EXACT INDEX in your commands.
        4. To change font, size, bold, etc., use `change_paragraph_font` or `change_table_font`. DO NOT use `set_run_style`.
        5. To change alignment or spacing, use `set_paragraph_style`. Note: alignment should be a string like "CENTER", "LEFT", "JUSTIFY".
        6. If text needs to be replaced (e.g. to fix headers), use `replace_text_preserve_format`.
        7. Return ONLY a JSON object with a "commands" key containing the list of operations.
        8. CRITICAL: Distinguish clearly between TITLES (e.g., "Abstract", "Chapter 1") and CONTENT. 
           - Titles are usually short (few words).
           - Content paragraphs are usually longer.
           - Do NOT apply title formatting (e.g., Centered, Heiti, Large font) to the body text/content paragraphs.
           - For "Abstract" (摘要), only the word "Abstract" (or "摘要") is the title. The paragraph immediately following it is CONTENT.
        
        Example Output:
        {{
            "commands": [
                {{"action": "set_paragraph_style", "paragraph": {{"index": 5}}, "alignment": "CENTER"}},
                {{"action": "change_paragraph_font", "paragraph_indices": [5], "font_name": "Arial", "font_size": 12, "bold": true}}
            ]
        }}
        """

    def _call_llm(self, prompt: str) -> List[Dict[str, Any]]:
        messages = [
            ("system", "You are a Word document formatting assistant. Output JSON only."),
            ("user", prompt)
        ]
        response = self.llm.invoke(messages)
        content = response.content
        
        # Clean up markdown code blocks if present
        if "```" in content:
            content = content.split("```json")[-1].split("```")[0].strip()
        elif "```" in content: # generic block
             content = content.split("```")[-1].split("```")[0].strip()

        try:
            data = json.loads(content)
            return data.get("commands", [])
        except json.JSONDecodeError:
            print(f"Failed to parse JSON: {content}")
            return []

    def _execute_commands(self, doc: Document, commands: List[Dict[str, Any]], progress_callback=None, current_progress=0.0) -> int:
        count = 0
        for cmd in commands:
            try:
                action = cmd.get("action")
                # Log execution
                if progress_callback:
                    target = ""
                    if "paragraph" in cmd:
                        p = cmd["paragraph"]
                        idx = p.get("index") if isinstance(p, dict) else p
                        target = f"段落[{idx}]"
                    elif "paragraph_indices" in cmd:
                        target = f"段落{cmd['paragraph_indices']}"
                    elif "table" in cmd:
                        t = cmd["table"]
                        idx = t.get("index") if isinstance(t, dict) else t
                        target = f"表格[{idx}]"
                    
                    msg = f"执行: {action} {target}"
                    progress_callback(msg, current_progress)

                self._validate_and_execute(doc, cmd)
                count += 1
            except Exception as e:
                print(f"Error executing command {cmd}: {e}")
                if progress_callback:
                    progress_callback(f"指令执行失败: {action} - {e}", current_progress)
        return count

    def _validate_and_execute(self, doc: Document, cmd: Dict[str, Any]):
        action = cmd.get("action")
        if action not in self.tools_meta:
            print(f"Unknown action: {action}")
            return

        fn, sig, _ = self.tools_meta[action]
        kwargs = {k: v for k, v in cmd.items() if k != "action"}

        # Inject doc
        for p in sig.parameters.values():
            if p.annotation is Document or p.name == "doc":
                kwargs[p.name] = doc

        # Helper to resolve objects
        def resolve_arg(name, val):
            # Paragraph resolution
            if "paragraph" in name or name == "para":
                if isinstance(val, dict) and "index" in val:
                    return doc.paragraphs[val["index"]]
                if isinstance(val, int):
                    return doc.paragraphs[val]
            
            # Table resolution
            if "table" in name:
                if isinstance(val, dict) and "index" in val:
                    return doc.tables[val["index"]]
                if isinstance(val, int):
                    return doc.tables[val]
            
            # Cell resolution
            if "cell" in name:
                if isinstance(val, dict) and "row" in val and "col" in val:
                    # Need table context. If not provided in val, check if 'table' arg exists in kwargs
                    # This is tricky if the command structure doesn't nest cell under table.
                    # Assuming 'table' is passed as another arg or we use a default.
                    # But set_cell_text(cell, ...) takes a cell object.
                    # The LLM should probably provide: {"action": "set_cell_text", "cell": {"table_index": 0, "row": 0, "col": 0}, "text": "..."}
                    table_idx = val.get("table_index", 0) # Default to 0 if missing, risky but needed
                    return doc.tables[table_idx].cell(val["row"], val["col"])
            
            return val

        # Resolve arguments
        new_kwargs = {}
        for k, v in kwargs.items():
            new_kwargs[k] = resolve_arg(k, v)

        fn(**new_kwargs)
