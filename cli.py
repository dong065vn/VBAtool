"""
CLI cho VBA Manager
"""

import argparse
import json
import os
import sys
from pathlib import Path

from colorama import Fore, Style, init
from tabulate import tabulate

from classifier import VBAClassifier
from scanner import WordScanner
from userform_extractor import UserFormExtractor
from vba_analyzer import VBAAnalyzer

init(autoreset=True)

if sys.platform == 'win32':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.stderr.reconfigure(encoding='utf-8')


class VBAManagerCLI:
    def __init__(self):
        self.scanner = WordScanner()
        self.analyzer = VBAAnalyzer()
        self.classifier = VBAClassifier()
        self.userform_extractor = UserFormExtractor()

    def scan(self, args):
        """Quét VBA files"""
        print(f"{Fore.CYAN}🔍 Đang quét...{Style.RESET_ALL}\n")
        
        paths = args.paths if isinstance(args.paths, list) else [args.paths]
        results = self.scanner.get_all_vba_files(paths, recursive=args.recursive)

        if not results:
            print(f"{Fore.YELLOW}⚠ Không tìm thấy file Word có VBA{Style.RESET_ALL}")
            return

        print(f"{Fore.GREEN}✓ Tìm thấy {len(results)} file Word{Style.RESET_ALL}\n")
        for word_file, modules in results.items():
            print(f"{Fore.BLUE}📄 {word_file}{Style.RESET_ALL}")
            for m in modules:
                print(f"   - {m.name} ({m.module_type})")
            print()

        if args.output:
            self._save_json(args.output, {
                f: [{'name': m.name, 'type': m.module_type, 'lines': len(m.code.split('\n'))} for m in modules]
                for f, modules in results.items()
            })
            print(f"{Fore.GREEN}✓ Saved to {args.output}{Style.RESET_ALL}")

    def analyze(self, args):
        """Phân tích VBA"""
        print(f"{Fore.CYAN}🔬 Đang phân tích...{Style.RESET_ALL}\n")
        
        paths = args.paths if isinstance(args.paths, list) else [args.paths]
        results = self.scanner.get_all_vba_files(paths, recursive=args.recursive)

        if not results:
            print(f"{Fore.YELLOW}⚠ Không tìm thấy file Word có VBA{Style.RESET_ALL}")
            return

        for word_file, modules in results.items():
            print(f"{Fore.BLUE}📄 {word_file}{Style.RESET_ALL}")
            for m in modules:
                components = self.analyzer.analyze_code(m.code, m.name)
                stats = self.analyzer.get_statistics(components)
                
                print(f"\n   {Fore.CYAN}{m.name}{Style.RESET_ALL} ({m.module_type})")
                if components:
                    table = [[c.component_type.value, c.name, c.visibility, ', '.join(c.parameters[:3])] for c in components[:10]]
                    print(tabulate(table, headers=['Type', 'Name', 'Visibility', 'Params'], tablefmt='simple'))
                print(f"   Total: {stats['total']} components")
            print()

    def classify(self, args):
        """Phân loại tools"""
        print(f"{Fore.CYAN}🏷️  Đang phân loại...{Style.RESET_ALL}\n")
        
        paths = args.paths if isinstance(args.paths, list) else [args.paths]
        results = self.scanner.get_all_vba_files(paths, recursive=args.recursive)

        if not results:
            print(f"{Fore.YELLOW}⚠ Không tìm thấy file Word có VBA{Style.RESET_ALL}")
            return

        tools = []
        for word_file, modules in results.items():
            for m in modules:
                components = self.analyzer.analyze_code(m.code, m.name)
                tools.append(self.classifier.classify_tool(components, f"{Path(word_file).name}::{m.name}"))

        grouped = self.classifier.group_by_category(tools)
        print(f"{Fore.GREEN}✓ Phân loại {len(tools)} tools{Style.RESET_ALL}\n")

        for cat, cat_tools in sorted(grouped.items(), key=lambda x: len(x[1]), reverse=True):
            print(f"\n{Fore.YELLOW}📁 {cat.value} ({len(cat_tools)}){Style.RESET_ALL}")
            table = [[t.name.split('::')[-1], len(t.components), t.complexity_score] for t in cat_tools[:10]]
            print(tabulate(table, headers=['Tool', 'Components', 'Complexity'], tablefmt='simple'))

        if args.output:
            self._save_json(args.output, {
                'summary': {'total': len(tools), 'by_category': {c.value: len(t) for c, t in grouped.items()}},
                'tools': [{'name': t.name, 'category': t.category.value, 'complexity': t.complexity_score} for t in tools]
            })

    def export(self, args):
        """Export VBA"""
        print(f"{Fore.CYAN}📤 Đang export...{Style.RESET_ALL}\n")
        
        paths = args.paths if isinstance(args.paths, list) else [args.paths]
        results = self.scanner.get_all_vba_files(paths, recursive=args.recursive)

        if not results:
            print(f"{Fore.YELLOW}⚠ Không tìm thấy file Word có VBA{Style.RESET_ALL}")
            return

        total = 0
        for word_file, modules in results.items():
            output_dir = os.path.join(args.output, Path(word_file).stem)
            self.scanner.export_vba_to_files(modules, output_dir)
            total += len(modules)

        print(f"\n{Fore.GREEN}✓ Exported {total} modules to {args.output}{Style.RESET_ALL}")

    def extract_userforms(self, args):
        """Trích xuất UserForms"""
        print(f"{Fore.CYAN}📋 Đang trích xuất UserForms...{Style.RESET_ALL}\n")
        
        paths = args.paths if isinstance(args.paths, list) else [args.paths]
        results = self.scanner.get_all_vba_files(paths, recursive=args.recursive)

        if not results:
            print(f"{Fore.YELLOW}⚠ Không tìm thấy file Word có VBA{Style.RESET_ALL}")
            return

        all_modules = [m for modules in results.values() for m in modules]
        userforms = self.userform_extractor.extract_userforms(all_modules)

        if not userforms:
            print(f"{Fore.YELLOW}⚠ Không tìm thấy UserForm{Style.RESET_ALL}")
            return

        print(f"{Fore.GREEN}✓ Tìm thấy {len(userforms)} UserForms{Style.RESET_ALL}\n")
        
        if not args.quiet:
            table = [[f.name, Path(f.word_file).stem, len(f.get_controls()), len(f.related_modules)] for f in userforms]
            print(tabulate(table, headers=['UserForm', 'Word File', 'Controls', 'Related'], tablefmt='simple'))

        self.userform_extractor.export_userforms(userforms, args.output)
        print(f"\n{Fore.GREEN}✓ Exported to {args.output}{Style.RESET_ALL}")

    def search(self, args):
        """Tìm kiếm"""
        print(f"{Fore.CYAN}🔎 Tìm kiếm '{args.query}'...{Style.RESET_ALL}\n")
        
        paths = args.paths if isinstance(args.paths, list) else [args.paths]
        results = self.scanner.get_all_vba_files(paths, recursive=args.recursive)

        if not results:
            print(f"{Fore.YELLOW}⚠ Không tìm thấy file Word có VBA{Style.RESET_ALL}")
            return

        found = 0
        for word_file, modules in results.items():
            for m in modules:
                matches = []
                for i, line in enumerate(m.code.split('\n'), 1):
                    if (args.query in line) if args.case_sensitive else (args.query.lower() in line.lower()):
                        matches.append((i, line.strip()))

                if matches:
                    found += 1
                    print(f"{Fore.BLUE}📄 {word_file} :: {m.name}{Style.RESET_ALL}")
                    for num, text in matches[:args.max_results]:
                        print(f"   {Fore.YELLOW}L{num}:{Style.RESET_ALL} {text[:100]}")
                    if len(matches) > args.max_results:
                        print(f"   ... +{len(matches) - args.max_results} more")
                    print()

        print(f"{Fore.GREEN}✓ Found in {found} modules{Style.RESET_ALL}" if found else f"{Fore.YELLOW}⚠ No results{Style.RESET_ALL}")

    def _save_json(self, path, data):
        with open(path, 'w', encoding='utf-8') as f:
            json.dump(data, f, indent=2, ensure_ascii=False)


def main():
    parser = argparse.ArgumentParser(description='VBA Manager CLI')
    sub = parser.add_subparsers(dest='cmd')

    # scan
    p = sub.add_parser('scan', help='Quét VBA files')
    p.add_argument('paths', nargs='+')
    p.add_argument('-r', '--recursive', action='store_true')
    p.add_argument('-o', '--output')

    # analyze
    p = sub.add_parser('analyze', help='Phân tích VBA')
    p.add_argument('paths', nargs='+')
    p.add_argument('-r', '--recursive', action='store_true')
    p.add_argument('-o', '--output')

    # classify
    p = sub.add_parser('classify', help='Phân loại tools')
    p.add_argument('paths', nargs='+')
    p.add_argument('-r', '--recursive', action='store_true')
    p.add_argument('-o', '--output')

    # export
    p = sub.add_parser('export', help='Export VBA')
    p.add_argument('paths', nargs='+')
    p.add_argument('-o', '--output', required=True)
    p.add_argument('-r', '--recursive', action='store_true')

    # extract-userforms
    p = sub.add_parser('extract-userforms', help='Trích xuất UserForms')
    p.add_argument('paths', nargs='+')
    p.add_argument('-o', '--output', required=True)
    p.add_argument('-r', '--recursive', action='store_true')
    p.add_argument('-q', '--quiet', action='store_true')

    # search
    p = sub.add_parser('search', help='Tìm kiếm')
    p.add_argument('query')
    p.add_argument('paths', nargs='+')
    p.add_argument('-r', '--recursive', action='store_true')
    p.add_argument('-c', '--case-sensitive', action='store_true')
    p.add_argument('-m', '--max-results', type=int, default=10)

    args = parser.parse_args()
    if not args.cmd:
        parser.print_help()
        return

    cli = VBAManagerCLI()
    try:
        getattr(cli, args.cmd.replace('-', '_'))(args)
    except Exception as e:
        print(f"{Fore.RED}✗ Lỗi: {e}{Style.RESET_ALL}")
        sys.exit(1)


if __name__ == '__main__':
    main()
