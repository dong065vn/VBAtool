"""
Module phân tích mã VBA từ file Word
"""

import re
from dataclasses import dataclass, field
from enum import Enum
from typing import Dict, List


class ComponentType(Enum):
    SUB = "Sub"
    FUNCTION = "Function"
    PROPERTY = "Property"
    CLASS = "Class"
    MODULE = "Module"
    FORM = "UserForm"
    VARIABLE = "Variable"
    CONSTANT = "Constant"


@dataclass
class VBAComponent:
    name: str
    component_type: ComponentType
    code: str
    line_start: int
    line_end: int
    visibility: str = "Public"
    parameters: List[str] = field(default_factory=list)
    description: str = ""
    userform_name: str = ""
    module_type: str = ""


class VBAAnalyzer:
    """Phân tích mã VBA"""

    # Compiled patterns for better performance
    PATTERNS = {
        'sub': re.compile(r'^\s*(Public|Private|Friend)?\s*(Static\s+)?(Sub)\s+(\w+)\s*\((.*?)\)', re.I | re.M),
        'function': re.compile(r'^\s*(Public|Private|Friend)?\s*(Static\s+)?(Function)\s+(\w+)\s*\((.*?)\)', re.I | re.M),
        'property': re.compile(r'^\s*(Public|Private|Friend)?\s*(Property)\s+(Get|Let|Set)\s+(\w+)\s*\((.*?)\)', re.I | re.M),
        'class': re.compile(r'^\s*VERSION\s+\d+\.\d+\s+CLASS', re.I | re.M),
        'const': re.compile(r'^\s*(Public|Private|Friend)?\s*Const\s+(\w+)', re.I | re.M),
        'param_name': re.compile(r'\b(\w+)\s+As\s+', re.I),
        'param_simple': re.compile(r'\b(\w+)$'),
    }

    def analyze_code(self, code: str, module_name: str = "Unknown",
                    userform_name: str = "", module_type: str = "") -> List[VBAComponent]:
        """Phân tích mã VBA và trả về danh sách components"""
        components = []
        lines = code.split('\n')

        # Find procedures
        for ptype, ctype in [('sub', ComponentType.SUB), ('function', ComponentType.FUNCTION)]:
            components.extend(self._find_procedures(code, lines, self.PATTERNS[ptype], ctype, userform_name, module_type))

        # Find properties
        components.extend(self._find_procedures(code, lines, self.PATTERNS['property'], ComponentType.PROPERTY, userform_name, module_type))

        # Find constants
        components.extend(self._find_declarations(code, lines, userform_name, module_type))

        # Check if class module
        if self.PATTERNS['class'].search(code):
            components.append(VBAComponent(
                name=module_name, component_type=ComponentType.CLASS,
                code=code, line_start=1, line_end=len(lines),
                description="Class Module", userform_name=userform_name, module_type=module_type
            ))

        return components

    def _find_procedures(self, code: str, lines: List[str], pattern: re.Pattern,
                        component_type: ComponentType, userform_name: str, module_type: str) -> List[VBAComponent]:
        """Tìm procedures"""
        components = []
        end_keyword = f"End {component_type.value}" if component_type != ComponentType.PROPERTY else "End Property"

        for match in pattern.finditer(code):
            visibility = match.group(1) or "Public"
            name = match.group(4)
            params_str = match.group(5)
            
            line_start = code[:match.start()].count('\n') + 1
            line_end = self._find_end_line(lines, line_start - 1, end_keyword)
            
            components.append(VBAComponent(
                name=name, component_type=component_type,
                code='\n'.join(lines[line_start - 1:line_end]),
                line_start=line_start, line_end=line_end,
                visibility=visibility, parameters=self._parse_parameters(params_str),
                description=self._find_description(lines, line_start - 1),
                userform_name=userform_name, module_type=module_type
            ))

        return components

    def _find_declarations(self, code: str, lines: List[str], userform_name: str, module_type: str) -> List[VBAComponent]:
        """Tìm constants"""
        components = []
        for match in self.PATTERNS['const'].finditer(code):
            visibility = match.group(1) or "Public"
            name = match.group(2)
            line_num = code[:match.start()].count('\n') + 1
            
            components.append(VBAComponent(
                name=name, component_type=ComponentType.CONSTANT,
                code=lines[line_num - 1].strip(),
                line_start=line_num, line_end=line_num,
                visibility=visibility, userform_name=userform_name, module_type=module_type
            ))
        return components

    def _find_end_line(self, lines: List[str], start: int, end_keyword: str) -> int:
        """Tìm dòng kết thúc"""
        pattern = re.compile(rf'^\s*{re.escape(end_keyword)}\s*$', re.I)
        for i in range(start, len(lines)):
            if pattern.match(lines[i]):
                return i + 1
        return len(lines)

    def _parse_parameters(self, params_str: str) -> List[str]:
        """Parse parameters"""
        if not params_str or not params_str.strip():
            return []
        
        params = []
        for param in params_str.split(','):
            param = param.strip()
            if not param:
                continue
            
            match = self.PATTERNS['param_name'].search(param)
            if match:
                params.append(match.group(1))
            else:
                match = self.PATTERNS['param_simple'].search(param)
                if match and match.group(1) not in ('Public', 'Private', 'Dim', 'Friend'):
                    params.append(match.group(1))
        return params

    def _find_description(self, lines: List[str], line_index: int) -> str:
        """Tìm mô tả từ comments"""
        desc = []
        for i in range(line_index - 1, -1, -1):
            line = lines[i].strip()
            if line.startswith("'"):
                desc.insert(0, line[1:].strip())
            elif line:
                break
        return " ".join(desc)

    def get_statistics(self, components: List[VBAComponent]) -> Dict:
        """Lấy thống kê"""
        stats = {'total': len(components), 'by_type': {}, 'by_visibility': {}, 'public_apis': []}
        
        for comp in components:
            type_name = comp.component_type.value
            stats['by_type'][type_name] = stats['by_type'].get(type_name, 0) + 1
            stats['by_visibility'][comp.visibility] = stats['by_visibility'].get(comp.visibility, 0) + 1
            
            if comp.visibility == "Public" and comp.component_type in (ComponentType.SUB, ComponentType.FUNCTION):
                stats['public_apis'].append(comp.name)
        
        return stats
