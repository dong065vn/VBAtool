"""
Module trích xuất và tổ chức UserForms
"""

import json
import os
from collections import defaultdict
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List

from scanner import VBAModule


@dataclass
class UserFormInfo:
    name: str
    code: str
    designer_code: str
    module_type: str
    stream_name: str
    related_modules: List[VBAModule]
    word_file: str

    def get_controls(self) -> List[str]:
        """Lấy danh sách controls"""
        controls = set()
        for line in self.code.split('\n'):
            if 'WithEvents' in line or 'As ' in line:
                parts = line.strip().split()
                for i, part in enumerate(parts):
                    if part in ('WithEvents', 'As') and i + 1 < len(parts):
                        name = parts[i - 1] if part == 'As' else parts[i + 1]
                        if name not in ('Public', 'Private', 'Dim', 'Friend'):
                            controls.add(name)
        return list(controls)


class UserFormExtractor:
    """Trích xuất và tổ chức UserForms"""

    EXT_MAP = {'Standard': '.bas', 'Class': '.cls', 'Form': '.frm', 'Document': '.cls', 'ThisDocument': '.cls'}

    def extract_userforms(self, modules: List[VBAModule]) -> List[UserFormInfo]:
        """Trích xuất UserForms từ modules"""
        form_modules = [m for m in modules if m.module_type == "Form"]
        
        return [
            UserFormInfo(
                name=fm.name,
                code=fm.code,
                designer_code=fm.userform_designer,
                module_type=fm.module_type,
                stream_name=fm.stream_name,
                related_modules=self._find_related(fm, modules),
                word_file=fm.word_file
            )
            for fm in form_modules
        ]

    def _find_related(self, form: VBAModule, all_modules: List[VBAModule]) -> List[VBAModule]:
        """Tìm modules liên quan"""
        code_lower = form.code.lower()
        related = []
        
        for m in all_modules:
            if m.name == form.name:
                continue
            name_lower = m.name.lower()
            if f"{name_lower}." in code_lower or f"new {name_lower}" in code_lower or f"call {name_lower}" in code_lower:
                related.append(m)
        
        return related

    def export_userforms(self, userforms: List[UserFormInfo], output_dir: str):
        """Export UserForms có tổ chức"""
        os.makedirs(output_dir, exist_ok=True)
        
        grouped = defaultdict(list)
        for form in userforms:
            grouped[Path(form.word_file).stem].append(form)

        for word_name, forms in grouped.items():
            word_dir = os.path.join(output_dir, word_name)
            os.makedirs(word_dir, exist_ok=True)
            
            for form in forms:
                self._export_single(form, word_dir)

        self._create_index(grouped, output_dir)
        print(f"✓ Exported {len(userforms)} UserForms to {output_dir}")

    def _export_single(self, form: UserFormInfo, word_dir: str):
        """Export một UserForm"""
        form_dir = os.path.join(word_dir, form.name)
        os.makedirs(form_dir, exist_ok=True)

        # Code
        with open(os.path.join(form_dir, f"{form.name}.frm"), 'w', encoding='utf-8', errors='ignore') as f:
            f.write(form.code)

        # Designer
        if form.designer_code:
            with open(os.path.join(form_dir, f"{form.name}.frx"), 'w', encoding='utf-8', errors='ignore') as f:
                f.write(form.designer_code)

        # Related modules
        if form.related_modules:
            rel_dir = os.path.join(form_dir, "related_modules")
            os.makedirs(rel_dir, exist_ok=True)
            for m in form.related_modules:
                ext = self.EXT_MAP.get(m.module_type, '.txt')
                with open(os.path.join(rel_dir, f"{m.name}{ext}"), 'w', encoding='utf-8', errors='ignore') as f:
                    f.write(m.code)

        # Metadata
        with open(os.path.join(form_dir, "_info.json"), 'w', encoding='utf-8') as f:
            json.dump({
                'name': form.name,
                'word_file': form.word_file,
                'controls': form.get_controls(),
                'related_modules': [m.name for m in form.related_modules],
                'has_designer': bool(form.designer_code)
            }, f, indent=2, ensure_ascii=False)

    def _create_index(self, grouped: Dict[str, List[UserFormInfo]], output_dir: str):
        """Tạo index file"""
        index = {
            'total_word_files': len(grouped),
            'total_userforms': sum(len(forms) for forms in grouped.values()),
            'word_files': {
                name: {
                    'userform_count': len(forms),
                    'userforms': [{'name': f.name, 'controls': len(f.get_controls()), 'related': len(f.related_modules)} for f in forms]
                }
                for name, forms in grouped.items()
            }
        }
        
        with open(os.path.join(output_dir, "INDEX.json"), 'w', encoding='utf-8') as f:
            json.dump(index, f, indent=2, ensure_ascii=False)

    def get_userform_statistics(self, userforms: List[UserFormInfo]) -> Dict:
        """Thống kê UserForms"""
        stats = {'total': len(userforms), 'by_word_file': {}, 'total_controls': 0, 'total_related_modules': 0, 'userforms_with_no_related': 0}
        
        for form in userforms:
            name = Path(form.word_file).stem
            stats['by_word_file'][name] = stats['by_word_file'].get(name, 0) + 1
            stats['total_controls'] += len(form.get_controls())
            stats['total_related_modules'] += len(form.related_modules)
            if not form.related_modules:
                stats['userforms_with_no_related'] += 1
        
        return stats
