import tkinter as tk
from tkinter import filedialog, messagebox
import os
from docx import Document
from docx import Document

class WordMergerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Word 文档合并工具")
        self.root.geometry("450x250")

        self.file_paths = []

        # Frame for better layout
        main_frame = tk.Frame(self.root, padx=20, pady=20)
        main_frame.pack(expand=True, fill=tk.BOTH)

        # Button to select files
        self.select_button = tk.Button(main_frame, text="1. 选择待合并的 Word 文档", command=self.select_files, height=2, width=30)
        self.select_button.pack(pady=10)

        # Label to show selected files info
        self.info_label = tk.Label(main_frame, text="尚未选择文件", fg="blue")
        self.info_label.pack(pady=5)

        # Button to start merging
        self.merge_button = tk.Button(main_frame, text="2. 开始合并", command=self.merge_documents, height=2, width=30, state=tk.DISABLED)
        self.merge_button.pack(pady=10)

    def select_files(self):
        """Opens a dialog to select multiple .docx files."""
        self.file_paths = filedialog.askopenfilenames(
            title="请选择一个或多个 Word 文档",
            filetypes=[("Word Documents", "*.docx")]
        )
        
        if self.file_paths:
            self.info_label.config(text=f"已选择 {len(self.file_paths)} 个文件")
            self.merge_button.config(state=tk.NORMAL)
        else:
            self.info_label.config(text="尚未选择文件")
            self.merge_button.config(state=tk.DISABLED)

    def merge_documents(self):
        """Merges the selected Word documents into a new file using the original logic."""
        if not self.file_paths or len(self.file_paths) < 2:
            messagebox.showwarning("注意", "请至少选择两个 Word 文档进行合并。" )
            return

        try:
            # Use the first document as the base
            merged_document = Document(self.file_paths[0])

            # Append the content of the rest of the documents
            for filename in self.file_paths[1:]:
                doc_to_append = Document(filename)
                for element in doc_to_append.element.body:
                    merged_document.element.body.append(element)

            # Ask for a location to save the merged file
            output_path = filedialog.asksaveasfilename(
                title="保存合并后的文件",
                defaultextension=".docx",
                filetypes=[("Word Document", "*.docx")],
                initialfile="合并后的文档.docx"
            )

            if output_path:
                merged_document.save(output_path)
                messagebox.showinfo("成功", f"文档合并成功！\n文件已保存至: {output_path}")
            else:
                messagebox.showinfo("取消", "操作已取消，未保存文件。" )

        except Exception as e:
            messagebox.showerror("错误", f"合并过程中发生错误: {e}")
        
        finally:
            # Reset after merging
            self.file_paths = []
            self.info_label.config(text="尚未选择文件")
            self.merge_button.config(state=tk.DISABLED)



if __name__ == "__main__":
    root = tk.Tk()
    app = WordMergerApp(root)
    root.mainloop()
