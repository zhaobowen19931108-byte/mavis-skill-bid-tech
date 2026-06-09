"""
check_偏离.py —— 自动从应答参数对比表里提取正/负偏离项

用法：
  python3 check_偏离.py <方案.docx>
  python3 check_偏离.py <方案.docx> --json

输出：
  - 正偏离项清单
  - 负偏离项清单（如果有）
  - 字数统计
  - 关键参数覆盖情况
"""

import argparse
import json
import re
import sys
from pathlib import Path

try:
    from docx import Document
except ImportError:
    print('需要安装 python-docx：pip install python-docx', file=sys.stderr)
    sys.exit(1)


def analyze(docx_path: Path) -> dict:
    doc = Document(str(docx_path))
    all_text_lines = []
    for p in doc.paragraphs:
        if p.text.strip():
            all_text_lines.append(p.text)
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                if cell.text.strip():
                    all_text_lines.append(cell.text)

    full_text = "\n".join(all_text_lines)
    chinese = len(re.findall(r'[\u4e00-\u9fff]', full_text))

    # 找应答表（特征：含"采购需求" + "应答参数" + "偏离"）
    positive = []
    negative = []
    no_marker = []

    for tbl in doc.tables:
        # 找表头
        if not tbl.rows:
            continue
        header = [c.text.strip() for c in tbl.rows[0].cells]
        if '采购需求' not in ''.join(header):
            continue
        if '应答参数' not in ''.join(header):
            continue
        if '偏离' not in ''.join(header):
            continue

        # 找列索引
        col_need = next((i for i, h in enumerate(header) if '采购需求' in h), 0)
        col_resp = next((i for i, h in enumerate(header) if '应答参数' in h), col_need + 1)
        col_dev = next((i for i, h in enumerate(header) if h == '偏离'), col_resp + 1)
        col_desc = next((i for i, h in enumerate(header) if '偏离说明' in h), col_dev + 1)

        for ri, row in enumerate(tbl.rows[1:], 1):
            cells = [c.text.strip() for c in row.cells]
            if len(cells) < col_desc + 1:
                continue
            need = cells[col_need]
            resp = cells[col_resp]
            dev = cells[col_dev]
            desc = cells[col_desc]

            # 跳过空行 / 总结行
            if not need or '应答参数对比' in need or '项目' in need[:5]:
                continue

            if '正偏离' in dev or '正偏离' in desc:
                positive.append({
                    'row': ri,
                    '需求': need[:80],
                    '应答': resp[:80],
                    '偏离': dev,
                    '说明': desc[:120],
                })
            elif '负偏离' in dev or '不满足' in dev:
                negative.append({
                    'row': ri,
                    '需求': need[:80],
                    '应答': resp[:80],
                    '偏离': dev,
                    '说明': desc[:120],
                })
            else:
                no_marker.append({
                    'row': ri,
                    '需求': need[:80],
                    '应答': resp[:80],
                })

    # 检查"附 X 证明"话术
    proof_patterns = [
        r'附功能截图',
        r'附技术承诺函',
        r'附.*证明文件',
        r'附.*证明材料',
        r'附.*认证证书',
        r'附.*证书复印件',
    ]
    proof_violations = []
    for pattern in proof_patterns:
        for m in re.finditer(pattern, full_text):
            line_start = full_text.rfind('\n', 0, m.start()) + 1
            line_end = full_text.find('\n', m.end())
            if line_end == -1:
                line_end = len(full_text)
            proof_violations.append({
                'pattern': pattern,
                'context': full_text[line_start:line_end].strip()[:100],
            })

    # 字数检查
    word_count_ok = chinese >= 10000

    return {
        'file': str(docx_path),
        'chinese_chars': chinese,
        'word_count_ok': word_count_ok,
        'positive_count': len(positive),
        'negative_count': len(negative),
        'unmarked_count': len(no_marker),
        'unmarked': no_marker,
        'positive': positive,
        'negative': negative,
        'proof_violations': proof_violations,
    }


def main():
    parser = argparse.ArgumentParser(description='投标方案应答表检查工具')
    parser.add_argument('docx_path', type=Path, help='方案 DOCX 路径')
    parser.add_argument('--json', action='store_true', help='输出 JSON 格式')
    args = parser.parse_args()

    if not args.docx_path.exists():
        print(f'文件不存在: {args.docx_path}', file=sys.stderr)
        sys.exit(1)

    result = analyze(args.docx_path)

    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        print(f'文件: {result["file"]}')
        print(f'中文字数: {result["chinese_chars"]} ({"✓ ≥10000" if result["word_count_ok"] else "✗ <10000"})')
        print()
        print(f'正偏离项: {result["positive_count"]}')
        for p in result['positive']:
            print(f'  - 行{p["row"]}: {p["需求"][:40]}...')
            print(f'    应答: {p["应答"][:40]}')
            print(f'    说明: {p["说明"][:60]}')
        print()
        print(f'负偏离项: {result["negative_count"]}')
        if result['negative']:
            for n in result['negative']:
                print(f'  ⚠️ 行{n["row"]}: {n["需求"][:40]}...')
                print(f'    应答: {n["应答"][:40]}')
        else:
            print('  ✓ 无负偏离')
        print()
        print(f'未标偏离项: {result["unmarked_count"]}')
        if result['unmarked_count'] > 0:
            for u in result['unmarked'][:5]:
                print(f'  - 行{u["row"]}: {u["需求"][:40]}...')
        print()
        print(f'"附 X 证明"话术检查: {len(result["proof_violations"])} 处')
        if result['proof_violations']:
            for v in result['proof_violations']:
                print(f'  ⚠️ {v["pattern"]}: {v["context"]}')
        else:
            print('  ✓ 无"附 X 证明"话术（技术方案是论证不是凭证）')


if __name__ == '__main__':
    main()
