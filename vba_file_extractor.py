"""
Module trích xuất file VBA nguyên bản (.bas, .frm, .frx) từ Word
"""

import os
import shutil
import tempfile
import zipfile
from pathlib import Path
from typing import Dict, List

import olefile


class VBAFileExtractor:
    """Trích xuất file VBA nguyên bản từ vbaProject.bin"""

    SKIP_STREAMS = {'_VBA_PROJECT', 'dir', '__SRP_0', '__SRP_1', '__SRP_2', '__SRP_3'}

    def __init__(self):
        self._temp_dirs = []

    def extract_vba_files_from_word(self, word_file: str, output_dir: str) -> Dict[str, List[str]]:
        """Trích xuất VBA files từ Word"""
        result = {'modules': [], 'classes': [], 'forms': [], 'form_binaries': []}

        if not os.path.exists(word_file):
            raise FileNotFoundError(f"File không tồn tại: {word_file}")

        os.makedirs(output_dir, exist_ok=True)
        temp_dir = tempfile.mkdtemp()
        self._temp_dirs.append(temp_dir)

        try:
            with zipfile.ZipFile(word_file, 'r') as zf:
                zf.extractall(temp_dir)

            vba_path = os.path.join(temp_dir, 'word', 'vbaProject.bin')
            if os.path.exists(vba_path):
                result = self._extract_from_vbaproject(vba_path, output_dir)
        except Exception as e:
            print(f"Lỗi trích xuất: {e}")

        return result

    def _extract_from_vbaproject(self, vba_path: str, output_dir: str) -> Dict[str, List[str]]:
        """Trích xuất từ vbaProject.bin"""
        result = {'modules': [], 'classes': [], 'forms': [], 'form_binaries': []}

        try:
            ole = olefile.OleFileIO(vba_path)
            vba_streams = [s for s in ole.listdir() if len(s) >= 2 and s[0] == 'VBA']

            for stream_path in vba_streams:
                name = stream_path[-1]
                if name in self.SKIP_STREAMS:
                    continue

                try:
                    data = ole.openstream(stream_path).read()
                    self._save_stream(name, data, output_dir, result)
                except Exception as e:
                    print(f"Lỗi đọc stream {name}: {e}")

            ole.close()
        except Exception as e:
            print(f"Lỗi mở vbaProject.bin: {e}")
            result = self._extract_fallback(vba_path, output_dir)

        return result

    def _save_stream(self, name: str, data: bytes, output_dir: str, result: Dict):
        """Lưu stream ra file"""
        # Determine type and extension
        if name.startswith('frm_'):
            ext, key = '.frx', 'form_binaries'
            is_binary = True
        elif 'Form' in name or name.startswith('frm'):
            ext, key = '.frm', 'forms'
            is_binary = False
        elif name.startswith('cls') or 'Class' in name:
            ext, key = '.cls', 'classes'
            is_binary = False
        else:
            ext, key = '.bas', 'modules'
            is_binary = False

        path = os.path.join(output_dir, f"{name}{ext}")
        
        if is_binary:
            with open(path, 'wb') as f:
                f.write(data)
        else:
            text = self._decode_stream(data)
            with open(path, 'w', encoding='utf-8', errors='ignore') as f:
                f.write(text)

        result[key].append(path)

    def _decode_stream(self, data: bytes) -> str:
        """Decode VBA stream"""
        for enc in ('utf-8', 'latin-1'):
            try:
                return data.decode(enc, errors='ignore')
            except:
                continue
        return str(data)

    def _extract_fallback(self, vba_path: str, output_dir: str) -> Dict[str, List[str]]:
        """Fallback using oletools"""
        result = {'modules': [], 'classes': [], 'forms': [], 'form_binaries': []}

        try:
            from oletools.olevba import VBA_Parser
            parser = None
            
            try:
                parser = VBA_Parser(vba_path)
                for _, _, vba_filename, vba_code in parser.extract_all_macros():
                    if not vba_code:
                        continue

                    code_upper = vba_code.upper()
                    if 'VERSION' in code_upper and 'CLASS' in code_upper:
                        ext, key = '.cls', 'classes'
                    elif 'Begin {' in vba_code or 'UserForm' in vba_code:
                        ext, key = '.frm', 'forms'
                    else:
                        ext, key = '.bas', 'modules'

                    path = os.path.join(output_dir, f"{vba_filename}{ext}")
                    with open(path, 'w', encoding='utf-8', errors='ignore') as f:
                        f.write(vba_code)
                    result[key].append(path)
            finally:
                if parser:
                    parser.close()

        except Exception as e:
            print(f"Lỗi oletools: {e}")

        return result

    def copy_to_project(self, source_files: Dict[str, List[str]], project_dir: str, organize: bool = True) -> Dict[str, str]:
        """Sao chép files vào dự án"""
        mapping = {}
        os.makedirs(project_dir, exist_ok=True)

        type_dirs = {'modules': 'Modules', 'classes': 'Classes', 'forms': 'Forms', 'form_binaries': 'Forms'}

        for file_type, files in source_files.items():
            dest_dir = os.path.join(project_dir, type_dirs[file_type]) if organize else project_dir
            os.makedirs(dest_dir, exist_ok=True)

            for src in files:
                if os.path.exists(src):
                    dest = os.path.join(dest_dir, os.path.basename(src))
                    shutil.copy2(src, dest)
                    mapping[src] = dest

        return mapping

    def cleanup(self):
        """Xóa thư mục tạm"""
        for d in self._temp_dirs:
            shutil.rmtree(d, ignore_errors=True)
        self._temp_dirs.clear()

    def __del__(self):
        self.cleanup()
