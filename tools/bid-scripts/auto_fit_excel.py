"""Excel/WPS AutoFit. Failure is nonzero and the workbook is not saved.

Usage: auto_fit_excel.py workbook.xlsx [legacy JSON string]
       auto_fit_excel.py workbook.xlsx --restore-json-file widths.json
"""
import argparse
import json
import math
from pathlib import Path

def get_app():
    import win32com.client
    for progid in ('Excel.Application','Ket.Application'):
        try: return win32com.client.DispatchEx(progid)
        except Exception: pass
    return None

def main(argv=None):
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('path',type=Path)
    p.add_argument('legacy_json',nargs='?')
    g=p.add_mutually_exclusive_group()
    g.add_argument('--restore-json')
    g.add_argument('--restore-json-file',type=Path)
    a=p.parse_args(argv)
    if a.legacy_json and (a.restore_json or a.restore_json_file):p.error('列宽配置只能选一种输入方式')
    try:
        raw=a.restore_json_file.read_text(encoding='utf-8-sig') if a.restore_json_file else (a.restore_json or a.legacy_json or '{}')
        restore=json.loads(raw)
        if not isinstance(restore,dict):raise ValueError('列宽配置必须是对象')
        for sheet,columns in restore.items():
            if not isinstance(columns,dict):raise ValueError(f'{sheet}列配置必须是对象')
            for col,width in columns.items():
                if not isinstance(width,(int,float)) or isinstance(width,bool) or not math.isfinite(width) or not 0 < width <=255:
                    raise ValueError(f'{sheet}/{col}列宽不合法')
        if not a.path.is_file():raise ValueError('工作簿不存在')
    except (OSError,ValueError) as exc:
        print(f'ERROR: {exc}');return 2
    app=None;wb=None;errors=[]
    try:
        app=get_app()
        if app is None:raise RuntimeError('未找到 Excel/WPS COM')
        app.Visible=False;app.DisplayAlerts=False
        wb=app.Workbooks.Open(str(a.path.resolve()))
        actual=set()
        for ws in wb.Worksheets:
            actual.add(ws.Name)
            try:
                ws.Columns.AutoFit()
                for col,width in restore.get(ws.Name,{}).items():ws.Columns(col).ColumnWidth=width
                ws.Rows.AutoFit()
            except Exception as exc:errors.append(f'{ws.Name}: {exc}')
        errors.extend(f'配置的工作表不存在：{name}' for name in restore if name not in actual)
        if errors:raise RuntimeError('; '.join(errors))
        wb.Save()
        print('AutoFit 成功并已保存；合并单元格仍需渲染检查')
        return 0
    except Exception as exc:
        print(f'ERROR: AutoFit 未完成，未保存本轮修改：{exc}')
        return 1
    finally:
        if wb is not None:
            try:wb.Close(SaveChanges=False)
            except Exception:pass
        if app is not None:
            try:app.Quit()
            except Exception:pass
if __name__=='__main__':raise SystemExit(main())
