"""
Module quét và trích xuất VBA từ file Word
Hỗ trợ: .docm, .dotm
"""

import os
import re
import shutil
import tempfile
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List


@dataclass
class VBAModule:
    """Đại diện cho một VBA module"""
    name: str
    module_type: str
    code: str
    file_path: str
    word_file: str
    stream_name: str = ""
    userform_name: str = ""
    userform_designer: str = ""


class WordScanner:
    """Quét và trích xuất VBA từ file Word"""

    SUPPORTED_EXT = {'.docm', '.dotm'}
    MODULE_TYPES = {
        'ATTRIBUTE VB_EXPOSED = TRUE': 'Class',
        'VERSION': 'Class',
        'USERFORM': 'Form',
        'THISDOCUMENT': 'ThisDocument',
        'DOCUMENT': 'Document',
    }

    def scan_directory(self, directory: str, recursive: bool = True) -> List[str]:
        """Quét thư mục tìm file Word có macro"""
        path = Path(directory)
        pattern = '**/*' if recursive else '*'
        return [str(f) for f in path.glob(pattern) if f.suffix.lower() in self.SUPPORTED_EXT]

    def extract_vba(self, word_file: str) -> List[VBAModule]:
        """Trích xuất VBA từ file Word"""
        if not os.path.exists(word_file):
            raise FileNotFoundError(f"File không tồn tại: {word_file}")

        ext = Path(word_file).suffix.lower()
        if ext not in self.SUPPORTED_EXT:
            raise ValueError(f"Chỉ hỗ trợ: {', '.join(self.SUPPORTED_EXT)}")

        print(f"Đang quét: {word_file}")
        
        # Thử trích xuất trực tiếp từ file Word trước (không cần giải nén)
        try:
            from oletools.olevba import VBA_Parser
            parser = None
            try:
                parser = VBA_Parser(word_file)
                if parser.detect_vba_macros():
                    modules = []
                    for filename, stream_path, vba_filename, vba_code in parser.extract_all_macros():
                        if not vba_code or not vba_code.strip():
                            continue
                        
                        code_lines = [l for l in vba_code.split('\n') if l.strip() and not l.strip().startswith('Attribute')]
                        if not code_lines:
                            continue
                        
                        module_type = self._determine_module_type(vba_code, vba_filename)
                        modules.append(VBAModule(
                            name=vba_filename,
                            module_type=module_type,
                            code=vba_code,
                            file_path=word_file,
                            word_file=word_file,
                            stream_name=stream_path,
                            userform_name=vba_filename if module_type == "Form" else ""
                        ))
                        print(f"  + Module: {vba_filename} ({module_type})")
                    return modules
            finally:
                if parser:
                    parser.close()
        except Exception as e:
            print(f"  Thử phương pháp giải nén ZIP: {e}")

        # Fallback: giải nén và đọc vbaProject.bin
        temp_dir = tempfile.mkdtemp()
        try:
            with zipfile.ZipFile(word_file, 'r') as zf:
                zf.extractall(temp_dir)

            vba_path = os.path.join(temp_dir, 'word', 'vbaProject.bin')
            if os.path.exists(vba_path):
                return self._extract_from_vbaproject(vba_path, word_file)
            else:
                print(f"  Không tìm thấy vbaProject.bin trong {word_file}")
            return []
        finally:
            shutil.rmtree(temp_dir, ignore_errors=True)

    def _extract_from_vbaproject(self, vba_path: str, word_file: str) -> List[VBAModule]:
        """Trích xuất VBA từ vbaProject.bin"""
        try:
            from oletools.olevba import VBA_Parser
            modules = []
            parser = None
            
            try:
                parser = VBA_Parser(vba_path)
                
                # Kiểm tra xem có VBA macros không
                if not parser.detect_vba_macros():
                    print(f"Không tìm thấy VBA macros trong: {word_file}")
                    return []
                
                for filename, stream_path, vba_filename, vba_code in parser.extract_all_macros():
                    if not vba_code or not vba_code.strip():
                        continue
                    
                    # Bỏ qua các module rỗng hoặc chỉ có Attribute
                    code_lines = [l for l in vba_code.split('\n') if l.strip() and not l.strip().startswith('Attribute')]
                    if not code_lines:
                        continue
                    
                    module_type = self._determine_module_type(vba_code, vba_filename)
                    modules.append(VBAModule(
                        name=vba_filename,
                        module_type=module_type,
                        code=vba_code,
                        file_path=vba_path,
                        word_file=word_file,
                        stream_name=stream_path,
                        userform_name=vba_filename if module_type == "Form" else ""
                    ))
                    print(f"  + Tìm thấy module: {vba_filename} ({module_type})")
                    
            finally:
                if parser:
                    parser.close()
                    
            return modules
            
        except ImportError:
            print("Cần cài đặt oletools: pip install oletools")
            return []
        except Exception as e:
            print(f"Lỗi parse VBA từ {word_file}: {e}")
            import traceback
            traceback.print_exc()
            return []

    def _determine_module_type(self, code: str, module_name: str) -> str:
        """Xác định loại module"""
        code_upper = code.upper()
        name_upper = module_name.upper()
        
        for keyword, mtype in self.MODULE_TYPES.items():
            if keyword in code_upper or keyword in name_upper:
                return mtype
        return "Standard"

    def get_all_vba_files(self, base_paths: List[str], recursive: bool = True) -> Dict[str, List[VBAModule]]:
        """Quét nhiều đường dẫn và trích xuất VBA"""
        result = {}
        
        for path in base_paths:
            if os.path.isfile(path):
                files = [path]
            elif os.path.isdir(path):
                files = self.scan_directory(path, recursive)
            else:
                continue
            
            for word_file in files:
                try:
                    modules = self.extract_vba(word_file)
                    if modules:
                        result[word_file] = modules
                except Exception as e:
                    print(f"Lỗi xử lý {word_file}: {e}")
        
        return result

    def export_vba_to_files(self, modules: List[VBAModule], output_dir: str):
        """Export VBA modules ra files"""
        os.makedirs(output_dir, exist_ok=True)
        
        ext_map = {'Class': '.cls', 'Form': '.frm'}
        
        for module in modules:
            ext = ext_map.get(module.module_type, '.bas')
            safe_name = re.sub(r'[^\w\-_]', '_', module.name)
            file_path = os.path.join(output_dir, f"{safe_name}{ext}")
            
            with open(file_path, 'w', encoding='utf-8', errors='ignore') as f:
                f.write(module.code)
            print(f"Exported: {file_path}")
