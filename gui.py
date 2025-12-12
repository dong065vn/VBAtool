"""
Giao diện GUI cho VBA Manager - Tối ưu đa nhiệm
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
from concurrent.futures import ThreadPoolExecutor
import threading
import queue
import os
from pathlib import Path

from scanner import WordScanner
from vba_analyzer import VBAAnalyzer
from classifier import VBAClassifier
from userform_extractor import UserFormExtractor
from vba_file_extractor import VBAFileExtractor
from vba_restorer import VBARestorer


class AsyncTaskManager:
    """Quản lý tác vụ bất đồng bộ cho GUI mượt mà"""
    
    def __init__(self, root, max_workers=4):
        self.root = root
        self.executor = ThreadPoolExecutor(max_workers=max_workers)
        self.result_queue = queue.Queue()
        self._check_results()
    
    def submit(self, func, callback=None, error_callback=None, *args, **kwargs):
        """Submit task và gọi callback khi hoàn thành"""
        def wrapper():
            try:
                result = func(*args, **kwargs)
                self.result_queue.put(('success', callback, result))
            except Exception as e:
                self.result_queue.put(('error', error_callback, e))
        
        self.executor.submit(wrapper)
    
    def _check_results(self):
        """Kiểm tra kết quả từ queue và gọi callback trên main thread"""
        try:
            while True:
                status, callback, data = self.result_queue.get_nowait()
                if callback:
                    self.root.after_idle(callback, data)
        except queue.Empty:
            pass
        self.root.after(50, self._check_results)
    
    def shutdown(self):
        self.executor.shutdown(wait=False)


class VBAManagerGUI:
    """Giao diện GUI cho VBA Manager"""

    def __init__(self, root):
        self.root = root
        self.root.title("VBA Manager - Quản lý VBA trong Word")
        self.root.geometry("1200x800")
        self.root.minsize(900, 600)

        # Task manager cho đa nhiệm
        self.task_manager = AsyncTaskManager(root)
        
        # Components - lazy init
        self._scanner = None
        self._analyzer = None
        self._classifier = None
        self._userform_extractor = None
        self._file_extractor = None
        self._restorer = None

        # Variables
        self.scan_paths = []
        self.output_dir = tk.StringVar()
        self.recursive_var = tk.BooleanVar(value=True)
        self.organize_var = tk.BooleanVar(value=True)
        self.extract_original_var = tk.BooleanVar(value=True)
        self.scan_results = {}
        
        # Lock cho thread safety
        self._lock = threading.Lock()
        self._is_running = False

        self._setup_ui()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

    # Lazy loading properties
    @property
    def scanner(self):
        if self._scanner is None:
            self._scanner = WordScanner()
        return self._scanner
    
    @property
    def analyzer(self):
        if self._analyzer is None:
            self._analyzer = VBAAnalyzer()
        return self._analyzer
    
    @property
    def classifier(self):
        if self._classifier is None:
            self._classifier = VBAClassifier()
        return self._classifier
    
    @property
    def userform_extractor(self):
        if self._userform_extractor is None:
            self._userform_extractor = UserFormExtractor()
        return self._userform_extractor
    
    @property
    def file_extractor(self):
        if self._file_extractor is None:
            self._file_extractor = VBAFileExtractor()
        return self._file_extractor
    
    @property
    def restorer(self):
        if self._restorer is None:
            self._restorer = VBARestorer()
        return self._restorer

    def _setup_ui(self):
        """Thiết lập giao diện"""
        # Style
        style = ttk.Style()
        style.configure('Action.TButton', padding=5)
        
        # Main container
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky="nsew")
        
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(0, weight=1)
        main_frame.rowconfigure(2, weight=1)

        # Title
        ttk.Label(main_frame, text="VBA Manager", font=('Arial', 18, 'bold')).grid(row=0, column=0, pady=5)

        # Input section
        self._create_input_section(main_frame)
        
        # Actions section
        self._create_actions_section(main_frame)
        
        # Results section
        self._create_results_section(main_frame)
        
        # Status bar
        self._create_status_bar(main_frame)

    def _create_input_section(self, parent):
        """Tạo section input"""
        frame = ttk.LabelFrame(parent, text="Cấu hình", padding="8")
        frame.grid(row=1, column=0, sticky="ew", pady=5)
        frame.columnconfigure(1, weight=1)

        # Scan paths
        ttk.Label(frame, text="Thư mục quét:").grid(row=0, column=0, sticky="w", pady=3)
        
        list_frame = ttk.Frame(frame)
        list_frame.grid(row=0, column=1, sticky="ew", padx=5)
        list_frame.columnconfigure(0, weight=1)
        
        self.paths_listbox = tk.Listbox(list_frame, height=3, selectmode=tk.SINGLE)
        self.paths_listbox.grid(row=0, column=0, sticky="ew")
        
        scrollbar = ttk.Scrollbar(list_frame, orient="vertical", command=self.paths_listbox.yview)
        scrollbar.grid(row=0, column=1, sticky="ns")
        self.paths_listbox.config(yscrollcommand=scrollbar.set)

        btn_frame = ttk.Frame(frame)
        btn_frame.grid(row=0, column=2, padx=5)
        ttk.Button(btn_frame, text="+ Thư mục", command=self._add_directory, width=12).pack(pady=1)
        ttk.Button(btn_frame, text="+ File", command=self._add_file, width=12).pack(pady=1)
        ttk.Button(btn_frame, text="- Xóa", command=self._remove_path, width=12).pack(pady=1)

        # Output directory
        ttk.Label(frame, text="Thư mục đích:").grid(row=1, column=0, sticky="w", pady=3)
        ttk.Entry(frame, textvariable=self.output_dir).grid(row=1, column=1, sticky="ew", padx=5)
        ttk.Button(frame, text="Chọn...", command=self._select_output_dir, width=12).grid(row=1, column=2, padx=5)

        # Options
        opt_frame = ttk.Frame(frame)
        opt_frame.grid(row=2, column=0, columnspan=3, sticky="w", pady=5)
        ttk.Checkbutton(opt_frame, text="Quét đệ quy", variable=self.recursive_var).pack(side="left", padx=8)
        ttk.Checkbutton(opt_frame, text="Tổ chức theo loại", variable=self.organize_var).pack(side="left", padx=8)
        ttk.Checkbutton(opt_frame, text="Trích xuất file gốc (.bas/.frm/.frx)", variable=self.extract_original_var).pack(side="left", padx=8)

    def _create_actions_section(self, parent):
        """Tạo section actions"""
        frame = ttk.LabelFrame(parent, text="Chức năng", padding="8")
        frame.grid(row=2, column=0, sticky="ew", pady=5)

        buttons = [
            ("1. Quét VBA Files", self.scan_files),
            ("2. Phân tích VBA", self.analyze_vba),
            ("3. Phân loại Tools", self.classify_tools),
            ("4. Trích xuất UserForms", self.extract_userforms),
            ("5. Export VBA Files", self.export_vba),
            ("6. Sao chép vào dự án", self.copy_to_project),
            ("7. ⬅ Restore VBA", self.restore_vba),
        ]

        for i, (text, cmd) in enumerate(buttons):
            row, col = divmod(i, 4)
            ttk.Button(frame, text=text, command=cmd, width=22, style='Action.TButton').grid(row=row, column=col, padx=4, pady=3)

    def _create_results_section(self, parent):
        """Tạo section results"""
        frame = ttk.LabelFrame(parent, text="Kết quả", padding="8")
        frame.grid(row=3, column=0, sticky="nsew", pady=5)
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(0, weight=1)
        parent.rowconfigure(3, weight=1)

        # Notebook
        self.notebook = ttk.Notebook(frame)
        self.notebook.grid(row=0, column=0, sticky="nsew")

        # Tab Files
        files_tab = ttk.Frame(self.notebook)
        self.notebook.add(files_tab, text="Danh sách Files")
        files_tab.columnconfigure(0, weight=1)
        files_tab.rowconfigure(0, weight=1)

        # Treeview
        columns = ('Type', 'Modules', 'Path')
        self.files_tree = ttk.Treeview(files_tab, columns=columns, show='tree headings')
        self.files_tree.heading('#0', text='Tên File')
        self.files_tree.heading('Type', text='Loại')
        self.files_tree.heading('Modules', text='Modules')
        self.files_tree.heading('Path', text='Đường dẫn')
        self.files_tree.column('#0', width=250)
        self.files_tree.column('Type', width=80)
        self.files_tree.column('Modules', width=70)
        self.files_tree.column('Path', width=350)

        vsb = ttk.Scrollbar(files_tab, orient="vertical", command=self.files_tree.yview)
        hsb = ttk.Scrollbar(files_tab, orient="horizontal", command=self.files_tree.xview)
        self.files_tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        
        self.files_tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")

        # Tab Log
        log_tab = ttk.Frame(self.notebook)
        self.notebook.add(log_tab, text="Log")
        log_tab.columnconfigure(0, weight=1)
        log_tab.rowconfigure(0, weight=1)
        
        self.log_text = scrolledtext.ScrolledText(log_tab, wrap=tk.WORD, font=('Consolas', 9))
        self.log_text.grid(row=0, column=0, sticky="nsew")

    def _create_status_bar(self, parent):
        """Tạo status bar"""
        status_frame = ttk.Frame(parent)
        status_frame.grid(row=4, column=0, sticky="ew", pady=3)
        status_frame.columnconfigure(0, weight=1)
        
        self.status_var = tk.StringVar(value="Sẵn sàng")
        ttk.Label(status_frame, textvariable=self.status_var, relief=tk.SUNKEN, anchor="w").grid(row=0, column=0, sticky="ew")
        
        self.progress = ttk.Progressbar(status_frame, mode='indeterminate', length=200)
        self.progress.grid(row=0, column=1, padx=5)

    # Event handlers
    def _add_directory(self):
        directory = filedialog.askdirectory(title="Chọn thư mục")
        if directory:
            self.scan_paths.append(directory)
            self.paths_listbox.insert(tk.END, directory)
            self.log(f"+ Thư mục: {directory}")

    def _add_file(self):
        files = filedialog.askopenfilenames(
            title="Chọn file Word",
            filetypes=[("Word Macro Files", "*.docm *.dotm"), ("All Files", "*.*")]
        )
        for f in files:
            self.scan_paths.append(f)
            self.paths_listbox.insert(tk.END, f)
            self.log(f"+ File: {f}")

    def _remove_path(self):
        sel = self.paths_listbox.curselection()
        if sel:
            idx = sel[0]
            removed = self.scan_paths.pop(idx)
            self.paths_listbox.delete(idx)
            self.log(f"- Đã xóa: {removed}")

    def _select_output_dir(self):
        directory = filedialog.askdirectory(title="Chọn thư mục đích")
        if directory:
            self.output_dir.set(directory)
            self.log(f"Thư mục đích: {directory}")

    def log(self, message):
        """Ghi log thread-safe"""
        def _log():
            self.log_text.insert(tk.END, f"{message}\n")
            self.log_text.see(tk.END)
        self.root.after_idle(_log)

    def set_status(self, message):
        self.root.after_idle(lambda: self.status_var.set(message))

    def _start_task(self):
        """Bắt đầu task"""
        with self._lock:
            if self._is_running:
                return False
            self._is_running = True
        self.progress.start(10)
        return True

    def _end_task(self):
        """Kết thúc task"""
        with self._lock:
            self._is_running = False
        self.progress.stop()
        self.set_status("Sẵn sàng")

    def _on_close(self):
        """Xử lý khi đóng cửa sổ"""
        self.task_manager.shutdown()
        self.root.destroy()

    # Main functions
    def scan_files(self):
        """Quét VBA files"""
        if not self.scan_paths:
            messagebox.showwarning("Cảnh báo", "Vui lòng chọn thư mục hoặc file để quét!")
            return
        
        if not self._start_task():
            messagebox.showinfo("Thông báo", "Đang có tác vụ chạy, vui lòng đợi...")
            return

        self.set_status("Đang quét...")
        self.log("\n=== BẮT ĐẦU QUÉT VBA FILES ===")

        def task():
            return self.scanner.get_all_vba_files(self.scan_paths, recursive=self.recursive_var.get())

        def on_success(results):
            self.scan_results = results
            self._update_files_tree(results)
            self._end_task()
            
            total_modules = sum(len(m) for m in results.values())
            if results:
                self.log(f"✓ Tìm thấy {len(results)} file Word, {total_modules} modules")
                messagebox.showinfo("Thành công", f"Đã quét {len(results)} file Word!\nTổng modules: {total_modules}")
            else:
                self.log("⚠ Không tìm thấy file Word nào có VBA")
                messagebox.showinfo("Thông báo", "Không tìm thấy file Word có VBA!")

        def on_error(e):
            self._end_task()
            self.log(f"✗ Lỗi: {e}")
            messagebox.showerror("Lỗi", str(e))

        self.task_manager.submit(task, on_success, on_error)

    def _update_files_tree(self, results):
        """Cập nhật treeview"""
        for item in self.files_tree.get_children():
            self.files_tree.delete(item)
        
        for word_file, modules in results.items():
            file_name = Path(word_file).name
            parent_id = self.files_tree.insert('', tk.END, text=file_name,
                                               values=('Word File', len(modules), word_file))
            for module in modules:
                self.files_tree.insert(parent_id, tk.END, text=module.name,
                                       values=(module.module_type, '', module.file_path))

    def analyze_vba(self):
        """Phân tích VBA"""
        if not self.scan_results:
            messagebox.showwarning("Cảnh báo", "Vui lòng quét files trước!")
            return
        
        if not self._start_task():
            return

        self.set_status("Đang phân tích...")
        self.log("\n=== PHÂN TÍCH VBA ===")

        def task():
            total = 0
            for word_file, modules in self.scan_results.items():
                for module in modules:
                    components = self.analyzer.analyze_code(
                        module.code, module.name,
                        userform_name=module.userform_name,
                        module_type=module.module_type
                    )
                    total += len(components)
            return total

        def on_success(total):
            self._end_task()
            self.log(f"✓ Tổng số components: {total}")
            messagebox.showinfo("Thành công", f"Đã phân tích {total} components!")

        def on_error(e):
            self._end_task()
            self.log(f"✗ Lỗi: {e}")
            messagebox.showerror("Lỗi", str(e))

        self.task_manager.submit(task, on_success, on_error)

    def classify_tools(self):
        """Phân loại tools"""
        if not self.scan_results:
            messagebox.showwarning("Cảnh báo", "Vui lòng quét files trước!")
            return
        
        if not self._start_task():
            return

        self.set_status("Đang phân loại...")
        self.log("\n=== PHÂN LOẠI VBA TOOLS ===")

        def task():
            all_tools = []
            for word_file, modules in self.scan_results.items():
                for module in modules:
                    components = self.analyzer.analyze_code(module.code, module.name)
                    tool_info = self.classifier.classify_tool(components, f"{Path(word_file).name}::{module.name}")
                    all_tools.append(tool_info)
            return all_tools, self.classifier.group_by_category(all_tools)

        def on_success(data):
            all_tools, grouped = data
            self._end_task()
            self.log(f"✓ Đã phân loại {len(all_tools)} tools")
            for cat, tools in grouped.items():
                self.log(f"  {cat.value}: {len(tools)}")
            messagebox.showinfo("Thành công", f"Đã phân loại {len(all_tools)} tools!")

        def on_error(e):
            self._end_task()
            self.log(f"✗ Lỗi: {e}")
            messagebox.showerror("Lỗi", str(e))

        self.task_manager.submit(task, on_success, on_error)

    def extract_userforms(self):
        """Trích xuất UserForms"""
        if not self.scan_results:
            messagebox.showwarning("Cảnh báo", "Vui lòng quét files trước!")
            return
        if not self.output_dir.get():
            messagebox.showwarning("Cảnh báo", "Vui lòng chọn thư mục đích!")
            return
        
        if not self._start_task():
            return

        self.set_status("Đang trích xuất UserForms...")
        self.log("\n=== TRÍCH XUẤT USERFORMS ===")

        def task():
            all_modules = [m for modules in self.scan_results.values() for m in modules]
            userforms = self.userform_extractor.extract_userforms(all_modules)
            if userforms:
                output = os.path.join(self.output_dir.get(), "UserForms")
                self.userform_extractor.export_userforms(userforms, output)
            return userforms

        def on_success(userforms):
            self._end_task()
            if userforms:
                self.log(f"✓ Đã trích xuất {len(userforms)} UserForms")
                messagebox.showinfo("Thành công", f"Đã trích xuất {len(userforms)} UserForms!")
            else:
                self.log("⚠ Không tìm thấy UserForm")
                messagebox.showinfo("Thông báo", "Không tìm thấy UserForm nào!")

        def on_error(e):
            self._end_task()
            self.log(f"✗ Lỗi: {e}")
            messagebox.showerror("Lỗi", str(e))

        self.task_manager.submit(task, on_success, on_error)

    def export_vba(self):
        """Export VBA files"""
        if not self.scan_results:
            messagebox.showwarning("Cảnh báo", "Vui lòng quét files trước!")
            return
        if not self.output_dir.get():
            messagebox.showwarning("Cảnh báo", "Vui lòng chọn thư mục đích!")
            return
        
        if not self._start_task():
            return

        self.set_status("Đang export VBA...")
        self.log("\n=== EXPORT VBA FILES ===")

        def task():
            total = 0
            for word_file, modules in self.scan_results.items():
                word_name = Path(word_file).stem
                output = os.path.join(self.output_dir.get(), "VBA_Export", word_name)
                
                if self.extract_original_var.get():
                    extracted = self.file_extractor.extract_vba_files_from_word(word_file, output)
                    total += sum(len(f) for f in extracted.values())
                else:
                    self.scanner.export_vba_to_files(modules, output)
                    total += len(modules)
            return total

        def on_success(total):
            self._end_task()
            self.log(f"✓ Đã export {total} files")
            messagebox.showinfo("Thành công", f"Đã export {total} files!")

        def on_error(e):
            self._end_task()
            self.log(f"✗ Lỗi: {e}")
            messagebox.showerror("Lỗi", str(e))

        self.task_manager.submit(task, on_success, on_error)

    def copy_to_project(self):
        """Sao chép files vào dự án"""
        if not self.output_dir.get():
            messagebox.showwarning("Cảnh báo", "Vui lòng chọn thư mục đích!")
            return

        export_dir = os.path.join(self.output_dir.get(), "VBA_Export")
        if not os.path.exists(export_dir):
            messagebox.showinfo("Thông báo", "Vui lòng Export VBA trước!")
            return

        project_dir = filedialog.askdirectory(title="Chọn thư mục dự án VBA")
        if not project_dir:
            return
        
        if not self._start_task():
            return

        self.set_status("Đang sao chép...")
        self.log("\n=== SAO CHÉP VÀO DỰ ÁN ===")

        def task():
            import shutil
            total = 0
            organize = self.organize_var.get()
            
            for word_folder in os.listdir(export_dir):
                source = os.path.join(export_dir, word_folder)
                if not os.path.isdir(source):
                    continue
                
                for item in os.listdir(source):
                    item_path = os.path.join(source, item)
                    if not os.path.isfile(item_path):
                        continue
                    
                    if organize:
                        ext = Path(item).suffix.lower()
                        dest_folder = {
                            '.bas': 'Modules', '.cls': 'Classes',
                            '.frm': 'Forms', '.frx': 'Forms'
                        }.get(ext, '')
                        dest_dir = os.path.join(project_dir, dest_folder) if dest_folder else project_dir
                    else:
                        dest_dir = project_dir
                    
                    os.makedirs(dest_dir, exist_ok=True)
                    shutil.copy2(item_path, os.path.join(dest_dir, item))
                    total += 1
            return total

        def on_success(total):
            self._end_task()
            self.log(f"✓ Đã sao chép {total} files")
            messagebox.showinfo("Thành công", f"Đã sao chép {total} files vào dự án!")

        def on_error(e):
            self._end_task()
            self.log(f"✗ Lỗi: {e}")
            messagebox.showerror("Lỗi", str(e))

        self.task_manager.submit(task, on_success, on_error)

    def restore_vba(self):
        """Restore VBA vào Word file"""
        word_file = filedialog.askopenfilename(
            title="Chọn file Word để restore VBA",
            filetypes=[("Word Macro Files", "*.docm *.dotm"), ("All Files", "*.*")]
        )
        if not word_file:
            return

        vba_source = filedialog.askdirectory(title="Chọn thư mục chứa VBA files")
        if not vba_source:
            vba_files = filedialog.askopenfilenames(
                title="Chọn file VBA",
                filetypes=[("VBA Files", "*.bas *.cls *.frm"), ("All Files", "*.*")]
            )
            if not vba_files:
                return
            vba_source = list(vba_files)

        if not messagebox.askyesno("Xác nhận", f"Restore VBA vào:\n{word_file}\n\nFile gốc sẽ được backup.\nTiếp tục?"):
            return
        
        if not self._start_task():
            return

        self.set_status("Đang restore VBA...")
        self.log("\n=== RESTORE VBA VÀO WORD ===")
        self.log(f"Word: {word_file}")

        def task():
            if isinstance(vba_source, list):
                return self.restorer.restore_to_word(word_file, vba_source, backup=True)
            return self.restorer.restore_from_directory(word_file, vba_source, backup=True)

        def on_success(success):
            self._end_task()
            if success:
                self.log("✓ Restore thành công!")
                messagebox.showinfo("Thành công", "Đã restore VBA!\nMở Word và nhấn Alt+F11 để kiểm tra.")
            else:
                self.log("✗ Restore thất bại")
                messagebox.showwarning("Cảnh báo", "Restore không thành công.")

        def on_error(e):
            self._end_task()
            self.log(f"✗ Lỗi: {e}")
            messagebox.showerror("Lỗi", f"Lỗi restore:\n{e}\n\nCần cài Microsoft Word và pywin32")

        self.task_manager.submit(task, on_success, on_error)


def main():
    root = tk.Tk()
    VBAManagerGUI(root)
    root.mainloop()


if __name__ == '__main__':
    main()
