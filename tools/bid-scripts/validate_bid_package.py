"""Validate the current flat bid package; legacy layout is explicit opt-in.

This checks file integrity, recorded response states and the default DOCX format.
It cannot certify the truth of evidence or completeness against procurement originals.
"""
from __future__ import annotations
import argparse
import hashlib
import json
import re
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET
from openpyxl import load_workbook

CONTRACT = json.loads(Path(__file__).with_name('bid_contract.json').read_text(encoding='utf-8'))
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
PLACEHOLDER = re.compile(r'P__|\{\{|\}\}|（此处附[:：]|\[(?:待补|待确认|公司全称|项目名称|姓名|填写)[^\]]*\]')

def table_rows(path: Path):
    """Yield data records only; prose listing allowable states is not a record."""
    header = None
    for line in path.read_text(encoding='utf-8-sig').splitlines():
        if not line.lstrip().startswith('|'):
            header = None
            continue
        cells = [c.strip().strip('`') for c in line.strip().strip('|').split('|')]
        if all(re.fullmatch(r'[:\- ]*', c) for c in cells):
            continue
        if '状态' in cells or '当前状态' in cells:
            header = cells
            continue
        if header is not None:
            if len(cells) != len(header):
                raise ValueError('表格列数不一致')
            yield dict(zip(header, cells))

def validate_project(project_dir: Path, *, analysis=None, mandatory=None, materials=None,
                     docx=None, format_report=None, report_dir=None, legacy_layout=False) -> dict:
    project = Path(project_dir).expanduser().resolve()
    issues, actions = [], []
    def issue(message, file=None, level='blocker'):
        issues.append({'level': level, 'message': message, 'file': str(file or '')})
    def locate(value, fallback):
        p = Path(value) if value is not None else project / fallback
        return (p if p.is_absolute() else project / p).resolve()
    paths = {key: locate(value, CONTRACT['files'][key]) for key, value in
             [('analysis', analysis), ('mandatory', mandatory), ('materials', materials)]}
    if legacy_layout:
        if analysis is None: paths['analysis'] = project / 'analysis/bid-analysis.md'
        if mandatory is None: paths['mandatory'] = project / 'analysis/mandatory-checklist.md'
        if materials is None: paths['materials'] = project / 'analysis/material-match-status.md'
        if docx is None: docx = project / 'output/投标响应文件.docx'
    if docx is None:
        candidates = sorted(p for p in project.glob('*.docx') if not p.name.startswith('~$'))
        if len(candidates) == 1: docx = candidates[0]
        else: issue('请用 --docx 指定最终文件；项目内没有唯一 DOCX 候选', project)
    if docx is not None: paths['docx'] = locate(docx, '')
    if not project.is_dir(): issue('项目目录不存在', project)

    for kind, path in paths.items():
        if not path.is_file() or path.stat().st_size == 0:
            issue(f'{kind} 文件缺失或为空', path)
    ap = paths['analysis']
    if ap.is_file() and ap.stat().st_size:
        try:
            if ap.suffix.lower() == '.xlsx':
                wb = load_workbook(ap, read_only=True, data_only=False)
                try:
                    for topic in ('评分', '采购需求', '商务', '资格'):
                        sheets = [s for s in wb if topic in s.title]
                        if len(sheets) != 1:
                            issue(f'分析表缺少唯一的{topic}工作表', ap); continue
                        rows = [r for r in sheets[0].iter_rows(values_only=True) if any(v is not None and str(v).strip() for v in r)]
                        if len(rows) < 2 or not any('原文' in str(v) for r in rows for v in r):
                            issue(f'{sheets[0].title}无原文表头或有效数据', ap)
                        else:
                            header_i = next(i for i,r in enumerate(rows) if any('原文' in str(v) for v in r))
                            if len(rows) <= header_i + 1: issue(f'{sheets[0].title}只有表头', ap)
                finally: wb.close()
            elif legacy_layout:
                if len(ap.read_text(encoding='utf-8-sig').strip().splitlines()) < 3:
                    issue('旧版分析文件内容不足', ap)
                scoring = project / 'analysis/scoring-matrix.md'
                if not scoring.is_file() or len(scoring.read_text(encoding='utf-8-sig').strip().splitlines()) < 3:
                    issue('旧版评分矩阵缺失或内容不足', scoring)
            else: issue('当前分析产物应为 XLSX', ap)
        except Exception as exc: issue(f'分析表无法解析：{exc}', ap)

    for kind, allowed, closed in [('mandatory', CONTRACT['mandatory'], {'已响应'}),
                                   ('materials', CONTRACT['material'], {'已具备','不适用'})]:
        path = paths[kind]
        if not path.is_file(): continue
        try:
            records = list(table_rows(path))
            if not records: issue(f'{kind}无可验证的状态记录；无适用项时请明确列一条不适用及依据（仅材料表允许）', path)
            for row in records:
                state = row.get('当前状态', row.get('状态', ''))
                label = row.get('编号', row.get('序号', row.get('条款', '条目')))
                if state not in allowed: issue(f'{kind} {label}：未知/空状态 {state!r}', path)
                elif state not in closed: issue(f'{kind} {label}：未闭环 {state}', path)
                if not any(row.get(k, '').strip() for k in ('条款原文','条款','材料名称')):
                    issue(f'{kind} {label}：缺少条款或材料内容', path)
                if kind == 'mandatory' and state == '已响应':
                    for field in ('出处','响应位置','证明材料'):
                        if not row.get(field,'').strip() or re.search(r'待|P__', row.get(field,'')):
                            issue(f'强制条款 {label} 缺少有效{field}', path)
        except Exception as exc: issue(f'{kind}表无法解析：{exc}', path)

    final = paths.get('docx')
    if final and final.is_file() and final.stat().st_size:
        try:
            with zipfile.ZipFile(final) as package:
                bad = package.testzip()
                if bad: raise ValueError(f'ZIP校验失败：{bad}')
                root = ET.fromstring(package.read('word/document.xml'))
                visible = '\n'.join(''.join(p.itertext()) for p in root.iter(W+'t'))
                if not visible.strip(): issue('最终 DOCX 无正文文字', final)
                for part in package.namelist():
                    if part.startswith('word/') and part.endswith('.xml') and re.search(r'(document|header\d+|footer\d+)\.xml$',part):
                        part_root = ET.fromstring(package.read(part))
                        # Join within paragraphs so split runs cannot conceal placeholders.
                        for para in part_root.iter(W+'p'):
                            text=''.join(t.text or '' for t in para.iter(W+'t'))
                            if PLACEHOLDER.search(text): issue('成品存在未回填占位或证明留白', final); break
            digest = hashlib.sha256(final.read_bytes()).hexdigest()
            rp = locate(format_report, '') if format_report else final.with_suffix('.format-report.json')
            if not rp.is_file(): issue('缺少最终版本格式报告，请在页码回填后重新校验', rp)
            else:
                report = json.loads(rp.read_text(encoding='utf-8-sig'))
                if report.get('ok') is not True: issue('格式报告未通过', rp)
                if report.get('sha256') != digest: issue('格式报告未绑定当前 DOCX；报告已过期或缺少哈希', rp)
                if report.get('profile') != 'bid-default-v1': issue('格式报告profile不受支持', rp)
                # A report flag alone is not proof: rerun the deterministic checker.
                from validate_docx_format import validate_docx_format
                if not validate_docx_format(final, write_files=False)['ok']:
                    issue('当前 DOCX 重新校验未通过', final)
            actions.append({'type':'人工复核','item':'核对采购原文覆盖、证明真实性、实际渲染分页及签章；自动校验不代替这些判断','file':str(final)})
        except Exception as exc: issue(f'成品或格式报告不可读：{exc}', final)
    result = {'project_dir':str(project),'ok':not any(i['level']=='blocker' for i in issues),
              'issues':issues,'manual_actions':actions,'files':{k:str(v) for k,v in paths.items()},
              'scope':'结构、状态与默认格式检查；非完整投标合规认证'}
    if report_dir is not None:
        dest=Path(report_dir).expanduser().resolve();dest.mkdir(parents=True,exist_ok=True)
        (dest/'validation-report.json').write_text(json.dumps(result,ensure_ascii=False,indent=2),encoding='utf-8')
        lines=['# 投标结构与状态检查', '', f'检查通过：{result["ok"]}', '',result['scope'],'']
        lines += [f'- {x["level"]}: {x["message"]}（{x["file"]}）' for x in issues]
        lines += ['', '## 仍需人工复核'] + [f'- {x["item"]}' for x in actions]
        (dest/'validation-report.md').write_text('\n'.join(lines)+'\n',encoding='utf-8')
    return result

def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('project_dir',type=Path)
    for option in ('analysis','mandatory','materials','docx','format-report','report-dir'):
        p.add_argument('--'+option,type=Path)
    p.add_argument('--legacy-layout',action='store_true',help='显式兼容旧analysis/output布局；仍执行严格校验')
    result=validate_project(**vars(p.parse_args()))
    print(json.dumps(result,ensure_ascii=False,indent=2))
    return 0 if result['ok'] else 1
if __name__=='__main__': raise SystemExit(main())
