"""
Module phân loại VBA tool
"""

import re
from dataclasses import dataclass, field
from enum import Enum
from typing import Dict, List, Set

from vba_analyzer import VBAComponent, ComponentType


class ToolCategory(Enum):
    TEXT_PROCESSING = "Xử lý văn bản"
    FORMATTING = "Định dạng"
    TABLE_MANIPULATION = "Thao tác bảng"
    FILE_IO = "File I/O"
    DATA_PROCESSING = "Xử lý dữ liệu"
    UI_AUTOMATION = "Tự động hóa UI"
    DOCUMENT_MANAGEMENT = "Quản lý tài liệu"
    REPORT_GENERATION = "Tạo báo cáo"
    DATABASE = "Cơ sở dữ liệu"
    EMAIL = "Email"
    UTILITIES = "Tiện ích"
    RIBBON_CUSTOMIZATION = "Tùy chỉnh Ribbon"
    UNKNOWN = "Chưa xác định"


@dataclass
class ToolInfo:
    name: str
    category: ToolCategory
    description: str
    keywords: Set[str]
    components: List[VBAComponent]
    entry_points: List[str]
    dependencies: Set[str]
    complexity_score: int


class VBAClassifier:
    """Phân loại VBA tool"""

    CATEGORY_KEYWORDS = {
        ToolCategory.TEXT_PROCESSING: {'replace', 'find', 'search', 'text', 'string', 'instr', 'mid', 'left', 'right', 'trim', 'split', 'regex'},
        ToolCategory.FORMATTING: {'format', 'font', 'style', 'bold', 'italic', 'underline', 'color', 'highlight', 'paragraph', 'alignment'},
        ToolCategory.TABLE_MANIPULATION: {'table', 'cell', 'row', 'column', 'merge', 'split', 'border', 'addrow'},
        ToolCategory.FILE_IO: {'open', 'save', 'saveas', 'close', 'export', 'import', 'file', 'folder', 'fso', 'filesystemobject'},
        ToolCategory.DATA_PROCESSING: {'array', 'collection', 'dictionary', 'sort', 'filter', 'unique', 'sum', 'average', 'count'},
        ToolCategory.UI_AUTOMATION: {'userform', 'msgbox', 'inputbox', 'dialog', 'ribbon', 'commandbar', 'button', 'combobox'},
        ToolCategory.DOCUMENT_MANAGEMENT: {'document', 'activedocument', 'bookmark', 'section', 'header', 'footer', 'toc'},
        ToolCategory.REPORT_GENERATION: {'report', 'generate', 'template', 'mailmerge', 'field', 'placeholder'},
        ToolCategory.DATABASE: {'database', 'sql', 'query', 'recordset', 'adodb', 'connection', 'select', 'insert'},
        ToolCategory.EMAIL: {'email', 'mail', 'outlook', 'send', 'recipient', 'attachment', 'mailitem'},
        ToolCategory.RIBBON_CUSTOMIZATION: {'ribbon', 'customui', 'onload', 'callback', 'irribbonui', 'invalidate'},
    }

    API_PATTERNS = {
        'Word.Application': ToolCategory.DOCUMENT_MANAGEMENT,
        'Scripting.FileSystemObject': ToolCategory.FILE_IO,
        'ADODB.Connection': ToolCategory.DATABASE,
        'Outlook.Application': ToolCategory.EMAIL,
        'VBScript.RegExp': ToolCategory.TEXT_PROCESSING,
    }

    CREATE_OBJ_RE = re.compile(r'CreateObject\s*\(\s*["\']([^"\']+)["\']', re.I)
    NEW_RE = re.compile(r'New\s+(\w+(?:\.\w+)*)', re.I)

    def classify_tool(self, components: List[VBAComponent], module_name: str = "") -> ToolInfo:
        """Phân loại tool"""
        all_code = '\n'.join(c.code for c in components)
        code_lower = all_code.lower()

        scores = {cat: 0 for cat in ToolCategory}
        found_keywords = set()

        for cat, keywords in self.CATEGORY_KEYWORDS.items():
            for kw in keywords:
                if kw in code_lower:
                    found_keywords.add(kw)
                    scores[cat] += 1

        for api, cat in self.API_PATTERNS.items():
            if api.lower() in code_lower:
                scores[cat] += 3
                found_keywords.add(api)

        main_cat = max(scores, key=scores.get)
        if scores[main_cat] == 0:
            main_cat = ToolCategory.UNKNOWN

        entry_points = [c.name for c in components 
                       if c.visibility == "Public" and c.component_type in (ComponentType.SUB, ComponentType.FUNCTION)]

        return ToolInfo(
            name=module_name,
            category=main_cat,
            description=self._generate_description(components, main_cat, entry_points),
            keywords=found_keywords,
            components=components,
            entry_points=entry_points,
            dependencies=self._find_dependencies(all_code),
            complexity_score=self._calculate_complexity(components, all_code)
        )

    def _find_dependencies(self, code: str) -> Set[str]:
        deps = set()
        for match in self.CREATE_OBJ_RE.finditer(code):
            deps.add(match.group(1))
        for match in self.NEW_RE.finditer(code):
            if '.' in match.group(1):
                deps.add(match.group(1))
        return deps

    def _calculate_complexity(self, components: List[VBAComponent], code: str) -> int:
        score = 0
        if len(components) > 20: score += 3
        elif len(components) > 10: score += 2
        elif len(components) > 5: score += 1

        lines = len(code.split('\n'))
        if lines > 1000: score += 3
        elif lines > 500: score += 2
        elif lines > 200: score += 1

        control_kw = ['if ', 'for ', 'while ', 'do while', 'select case', 'loop']
        control_count = sum(code.lower().count(kw) for kw in control_kw)
        if control_count > 50: score += 2
        elif control_count > 20: score += 1

        return min(score, 10)

    def _generate_description(self, components: List[VBAComponent], category: ToolCategory, entry_points: List[str]) -> str:
        parts = [f"Tool: {category.value}"]
        if entry_points:
            parts.append(f"Entry: {', '.join(entry_points[:3])}")
        
        sub_count = sum(1 for c in components if c.component_type == ComponentType.SUB)
        func_count = sum(1 for c in components if c.component_type == ComponentType.FUNCTION)
        if sub_count or func_count:
            parts.append(f"({sub_count} Subs, {func_count} Functions)")
        
        return " | ".join(parts)

    def group_by_category(self, tools: List[ToolInfo]) -> Dict[ToolCategory, List[ToolInfo]]:
        grouped = {}
        for tool in tools:
            grouped.setdefault(tool.category, []).append(tool)
        return grouped
