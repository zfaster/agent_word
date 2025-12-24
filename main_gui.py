import customtkinter as ctk
import tkinter as tk
from tkinter import filedialog, messagebox
import threading
import os
import json
import datetime
from typing import List

from format_analyzer import FormatAnalyzer
from document_processor import DocumentProcessor

class SmartWordAgentV2App:
    def __init__(self):
        ctk.set_appearance_mode("light")
        ctk.set_default_color_theme("blue")

        self.root = ctk.CTk()
        self.root.title("文档智能格式化助手")
        self.root.geometry("1200x800")

        # Data
        self.req_file_path = None
        self.target_files: List[str] = []
        self.format_requirements_text = ""

        # Config defaults
        self.api_key = tk.StringVar()
        self.base_url = tk.StringVar(value="https://dashscope.aliyuncs.com/compatible-mode/v1")
        self.model = tk.StringVar(value="deepseek-v3.2")

        self._create_layout()

    def _create_layout(self):
        # Main container
        self.main_container = ctk.CTkFrame(self.root)
        self.main_container.pack(fill="both", expand=True, padx=10, pady=10)

        # Left Panel - Configuration
        self.left_panel = ctk.CTkFrame(self.main_container, width=300)
        self.left_panel.pack(side="left", fill="y", padx=5, pady=5)
        self._create_config_panel()

        # Right Panel - Main Content
        self.right_panel = ctk.CTkFrame(self.main_container)
        self.right_panel.pack(side="right", fill="both", expand=True, padx=5, pady=5)
        self._create_main_content()

    def _create_config_panel(self):
        ctk.CTkLabel(self.left_panel, text="配置", font=("Arial", 20, "bold")).pack(pady=20)

        ctk.CTkLabel(self.left_panel, text="API Key:").pack(anchor="w", padx=20)
        self.entry_api_key = ctk.CTkEntry(self.left_panel, textvariable=self.api_key, show="*")
        self.entry_api_key.pack(fill="x", padx=20, pady=5)

        ctk.CTkLabel(self.left_panel, text="Base URL:").pack(anchor="w", padx=20)
        self.entry_base_url = ctk.CTkEntry(self.left_panel, textvariable=self.base_url)
        self.entry_base_url.pack(fill="x", padx=20, pady=5)

        ctk.CTkLabel(self.left_panel, text="模型名称:").pack(anchor="w", padx=20)
        self.entry_model = ctk.CTkEntry(self.left_panel, textvariable=self.model)
        self.entry_model.pack(fill="x", padx=20, pady=5)

    def _create_main_content(self):
        # 4. Progress & Logs (Pack FIRST to ensure it sticks to bottom)
        self.frame_log = ctk.CTkFrame(self.right_panel)
        self.frame_log.pack(side="bottom", fill="x", padx=10, pady=10)

        ctk.CTkLabel(self.frame_log, text="4. 执行日志", font=("Arial", 16, "bold")).pack(anchor="w", padx=10, pady=5)

        self.txt_logs = ctk.CTkTextbox(self.frame_log, height=150)
        self.txt_logs.pack(fill="both", expand=True, padx=10, pady=5)
        self.txt_logs.configure(state="disabled")

        self.progress_bar = ctk.CTkProgressBar(self.frame_log)
        self.progress_bar.pack(fill="x", padx=10, pady=5)
        self.progress_bar.set(0)

        self.lbl_status = ctk.CTkLabel(self.frame_log, text="就绪")
        self.lbl_status.pack(anchor="w", padx=10)

        # 1. Format Requirements Section
        self.frame_req = ctk.CTkFrame(self.right_panel)
        self.frame_req.pack(side="top", fill="x", padx=10, pady=10)

        ctk.CTkLabel(self.frame_req, text="1. 格式要求分析", font=("Arial", 16, "bold")).pack(anchor="w", padx=10, pady=5)

        btn_frame = ctk.CTkFrame(self.frame_req, fg_color="transparent")
        btn_frame.pack(fill="x", padx=10)

        self.btn_upload_req = ctk.CTkButton(btn_frame, text="上传格式要求文件 (PDF/Word)", command=self.upload_req_file)
        self.btn_upload_req.pack(side="left", padx=5)

        self.lbl_req_file = ctk.CTkLabel(btn_frame, text="未选择文件", text_color="gray")
        self.lbl_req_file.pack(side="left", padx=5)

        self.btn_analyze = ctk.CTkButton(btn_frame, text="分析格式", command=self.start_analysis, fg_color="#E67E22", hover_color="#D35400")
        self.btn_analyze.pack(side="right", padx=5)

        ctk.CTkLabel(self.frame_req, text="解析后的要求 (可编辑):").pack(anchor="w", padx=10, pady=(10,0))
        self.txt_requirements = ctk.CTkTextbox(self.frame_req, height=150)
        self.txt_requirements.pack(fill="x", padx=10, pady=5)

        # 2. Target Documents Section
        self.frame_target = ctk.CTkFrame(self.right_panel)
        self.frame_target.pack(side="top", fill="x", padx=10, pady=10)

        ctk.CTkLabel(self.frame_target, text="2. 批量处理", font=("Arial", 16, "bold")).pack(anchor="w", padx=10, pady=5)

        btn_frame_2 = ctk.CTkFrame(self.frame_target, fg_color="transparent")
        btn_frame_2.pack(fill="x", padx=10)

        self.btn_upload_target = ctk.CTkButton(btn_frame_2, text="添加目标文档", command=self.add_target_files)
        self.btn_upload_target.pack(side="left", padx=5)

        self.btn_clear_target = ctk.CTkButton(btn_frame_2, text="清空列表", command=self.clear_target_files, fg_color="#C0392B", hover_color="#A93226")
        self.btn_clear_target.pack(side="left", padx=5)

        self.btn_process = ctk.CTkButton(btn_frame_2, text="开始处理", command=self.start_processing, fg_color="#27AE60", hover_color="#1E8449")
        self.btn_process.pack(side="right", padx=5)

        self.list_files = ctk.CTkTextbox(self.frame_target, height=100)
        self.list_files.pack(fill="x", padx=10, pady=5)
        self.list_files.insert("0.0", "未添加文件。")
        self.list_files.configure(state="disabled")

        # 3. Processing Results Section
        self.frame_results = ctk.CTkFrame(self.right_panel)
        self.frame_results.pack(side="top", fill="both", expand=True, padx=10, pady=10)

        ctk.CTkLabel(self.frame_results, text="3. 处理结果 (点击打开)", font=("Arial", 16, "bold")).pack(anchor="w", padx=10, pady=5)

        self.results_scroll_frame = ctk.CTkScrollableFrame(self.frame_results, height=150)
        self.results_scroll_frame.pack(fill="both", expand=True, padx=10, pady=5)

    # --- Logic ---

    def upload_req_file(self):
        path = filedialog.askopenfilename(filetypes=[("Documents", "*.pdf *.docx *.doc")])
        if path:
            self.req_file_path = path
            self.lbl_req_file.configure(text=os.path.basename(path))

    def add_target_files(self):
        paths = filedialog.askopenfilenames(filetypes=[("Word Documents", "*.docx")])
        if paths:
            self.target_files.extend(paths)
            self._update_file_list()

    def clear_target_files(self):
        self.target_files = []
        self._update_file_list()

    def _update_file_list(self):
        self.list_files.configure(state="normal")
        self.list_files.delete("0.0", "end")
        if not self.target_files:
            self.list_files.insert("0.0", "未添加文件。")
        else:
            for p in self.target_files:
                self.list_files.insert("end", p + "\n")
        self.list_files.configure(state="disabled")

    def log(self, message):
        self.lbl_status.configure(text=message)
        
        # Append to log textbox
        self.txt_logs.configure(state="normal")
        timestamp = datetime.datetime.now().strftime("%H:%M:%S")
        self.txt_logs.insert("end", f"[{timestamp}] {message}\n")
        self.txt_logs.see("end")
        self.txt_logs.configure(state="disabled")
        
        self.root.update_idletasks()

    def update_progress(self, message, value):
        self.log(message)
        self.progress_bar.set(value)

    def start_analysis(self):
        if not self.req_file_path:
            messagebox.showwarning("警告", "请先上传格式要求文件。")
            return
        if not self.api_key.get():
            messagebox.showwarning("警告", "请输入 API Key。")
            return

        self.btn_analyze.configure(state="disabled")
        threading.Thread(target=self._run_analysis).start()

    def _run_analysis(self):
        try:
            self.log("正在分析格式要求...")
            analyzer = FormatAnalyzer(self.api_key.get(), self.base_url.get(), self.model.get())
            result = analyzer.analyze_file(self.req_file_path)

            # Update UI in main thread
            self.root.after(0, lambda: self._analysis_complete(result))
        except Exception as e:
            self.root.after(0, lambda: messagebox.showerror("错误", str(e)))
            self.root.after(0, lambda: self.btn_analyze.configure(state="normal"))

    def _analysis_complete(self, text):
        self.txt_requirements.delete("0.0", "end")
        self.txt_requirements.insert("0.0", text)
        self.btn_analyze.configure(state="normal")
        self.log("分析完成。请检查要求。")

    def start_processing(self):
        requirements = self.txt_requirements.get("0.0", "end").strip()
        if not requirements:
            messagebox.showwarning("警告", "请先分析格式要求或手动输入。")
            return
        if not self.target_files:
            messagebox.showwarning("警告", "请添加目标文档。")
            return
        if not self.api_key.get():
            messagebox.showwarning("警告", "请输入 API Key。")
            return

        self.btn_process.configure(state="disabled")
        threading.Thread(target=self._run_processing, args=(requirements,)).start()

    def _run_processing(self, requirements):
        try:
            self.root.after(0, self.clear_results)
            processor = DocumentProcessor(self.api_key.get(), self.base_url.get(), self.model.get())
            total_files = len(self.target_files)

            for i, file_path in enumerate(self.target_files):
                file_name = os.path.basename(file_path)

                def file_progress(msg, val):
                    # Map file progress (0-1) to global progress
                    global_val = (i + val) / total_files
                    self.root.after(0, lambda m=f"[{i+1}/{total_files}] {file_name}: {msg}", v=global_val: self.update_progress(m, v))

                output_path = os.path.splitext(file_path)[0] + "_formatted.docx"
                processor.process_document(file_path, output_path, requirements, progress_callback=file_progress)

                self.root.after(0, lambda p=output_path: self.add_result_link(p))

            self.root.after(0, lambda: self.update_progress("所有文件处理完成！", 1.0))
            self.root.after(0, lambda: messagebox.showinfo("成功", "批量处理完成。"))
        except Exception as e:
            error_msg = str(e)
            self.root.after(0, lambda: messagebox.showerror("错误", error_msg))
        finally:
            self.root.after(0, lambda: self.btn_process.configure(state="normal"))

    def clear_results(self):
        for widget in self.results_scroll_frame.winfo_children():
            widget.destroy()

    def add_result_link(self, file_path):
        def open_file(p=file_path):
            try:
                os.startfile(p)
            except Exception as e:
                messagebox.showerror("Error", f"Could not open file: {e}")

        btn = ctk.CTkButton(
            self.results_scroll_frame,
            text=f"📄 {file_path}",
            command=open_file,
            anchor="w",
            fg_color="transparent",
            text_color=("blue", "#5dade2"),
            hover_color=("gray90", "gray20"),
            height=30
        )
        btn.pack(fill="x", padx=5, pady=2)

    def run(self):
        self.root.mainloop()

if __name__ == "__main__":
    app = SmartWordAgentV2App()
    app.run()
