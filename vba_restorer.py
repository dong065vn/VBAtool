"""
Module restore VBA code vào Word document
"""

import os
import shutil
from pathlib import Path
from typing import Dict, List

import win32com.client as win32


class VBARestorer:
    """Restore VBA code vào Word document"""

    COMPONENT_TYPES = {1: 'Standard Module', 2: 'Class Module', 3: 'UserForm', 100: 'Document Module'}

    def __init__(self):
        self._word = None

    def restore_to_word(self, word_file: str, vba_files: List[str], backup: bool = True) -> bool:
        """Restore VBA files vào Word"""
        if not os.path.exists(word_file):
            raise FileNotFoundError(f"File không tồn tại: {word_file}")

        ext = Path(word_file).suffix.lower()
        if ext not in ('.docm', '.dotm'):
            raise ValueError("File phải là .docm hoặc .dotm")

        if backup:
            shutil.copy2(word_file, f"{word_file}.backup")
            print(f"✓ Backup: {word_file}.backup")

        try:
            self._init_word()
            doc = self._word.Documents.Open(word_file)
            
            imported = 0
            for vba_file in vba_files:
                if self._import_file(doc, vba_file):
                    imported += 1
                    print(f"✓ Imported: {os.path.basename(vba_file)}")
                else:
                    print(f"✗ Failed: {os.path.basename(vba_file)}")

            doc.Save()
            doc.Close()
            print(f"\n✓ Restored {imported}/{len(vba_files)} files")
            return True

        except Exception as e:
            print(f"✗ Lỗi: {e}")
            return False
        finally:
            self._cleanup()

    def restore_from_directory(self, word_file: str, vba_dir: str, backup: bool = True) -> bool:
        """Restore từ thư mục"""
        vba_files = []
        for ext in ('.bas', '.cls', '.frm'):
            vba_files.extend(str(f) for f in Path(vba_dir).rglob(f'*{ext}'))

        if not vba_files:
            print("⚠ Không tìm thấy file VBA")
            return False

        print(f"Tìm thấy {len(vba_files)} VBA files")
        return self.restore_to_word(word_file, vba_files, backup)

    def _import_file(self, doc, vba_file: str) -> bool:
        """Import một VBA file"""
        try:
            doc.VBProject.VBComponents.Import(vba_file)
            return True
        except Exception as e:
            print(f"  Lỗi import {vba_file}: {e}")
            return False

    def remove_module(self, word_file: str, module_name: str, backup: bool = True) -> bool:
        """Xóa VBA module"""
        if backup:
            shutil.copy2(word_file, f"{word_file}.backup")

        try:
            self._init_word()
            doc = self._word.Documents.Open(word_file)

            for comp in doc.VBProject.VBComponents:
                if comp.Name == module_name:
                    doc.VBProject.VBComponents.Remove(comp)
                    doc.Save()
                    doc.Close()
                    print(f"✓ Đã xóa: {module_name}")
                    return True

            print(f"⚠ Không tìm thấy: {module_name}")
            doc.Close()
            return False

        except Exception as e:
            print(f"✗ Lỗi: {e}")
            return False
        finally:
            self._cleanup()

    def list_modules(self, word_file: str) -> List[Dict]:
        """Liệt kê VBA modules"""
        modules = []
        try:
            self._init_word()
            doc = self._word.Documents.Open(word_file, ReadOnly=True)

            for comp in doc.VBProject.VBComponents:
                modules.append({
                    'name': comp.Name,
                    'type': self.COMPONENT_TYPES.get(comp.Type, f'Unknown ({comp.Type})'),
                    'code_lines': comp.CodeModule.CountOfLines
                })

            doc.Close(SaveChanges=False)
        except Exception as e:
            print(f"✗ Lỗi: {e}")
        finally:
            self._cleanup()

        return modules

    def _init_word(self):
        """Khởi tạo Word"""
        if self._word is None:
            try:
                self._word = win32.gencache.EnsureDispatch('Word.Application')
                self._word.Visible = False
                self._word.DisplayAlerts = 0
            except Exception as e:
                raise RuntimeError(f"Không thể khởi động Word: {e}")

    def _cleanup(self):
        """Đóng Word"""
        if self._word:
            try:
                self._word.Quit()
            except:
                pass
            self._word = None

    def __del__(self):
        self._cleanup()


def main():
    """CLI"""
    import argparse
    import sys

    parser = argparse.ArgumentParser(description='VBA Restorer')
    sub = parser.add_subparsers(dest='cmd')

    # restore
    p = sub.add_parser('restore', help='Restore VBA')
    p.add_argument('word_file')
    p.add_argument('vba_source')
    p.add_argument('--no-backup', action='store_true')

    # list
    p = sub.add_parser('list', help='List modules')
    p.add_argument('word_file')

    # remove
    p = sub.add_parser('remove', help='Remove module')
    p.add_argument('word_file')
    p.add_argument('module_name')
    p.add_argument('--no-backup', action='store_true')

    args = parser.parse_args()
    if not args.cmd:
        parser.print_help()
        return

    restorer = VBARestorer()

    try:
        if args.cmd == 'restore':
            backup = not args.no_backup
            if os.path.isdir(args.vba_source):
                ok = restorer.restore_from_directory(args.word_file, args.vba_source, backup)
            else:
                ok = restorer.restore_to_word(args.word_file, [args.vba_source], backup)
            sys.exit(0 if ok else 1)

        elif args.cmd == 'list':
            modules = restorer.list_modules(args.word_file)
            if modules:
                print(f"\nVBA Modules in {args.word_file}:")
                print("-" * 50)
                for m in modules:
                    print(f"  {m['name']:<25} {m['type']:<18} {m['code_lines']} lines")
                print(f"\nTotal: {len(modules)} modules")

        elif args.cmd == 'remove':
            ok = restorer.remove_module(args.word_file, args.module_name, not args.no_backup)
            sys.exit(0 if ok else 1)

    except Exception as e:
        print(f"\n✗ Lỗi: {e}")
        sys.exit(1)


if __name__ == '__main__':
    main()
