# -*- coding: utf-8 -*-
"""模板固定文本逐字比对。

用途：把招标文件「响应文件格式」章节里的固定文字，与响应文件对应段落逐字比对，
证明响应文件没有改动官方模板（或指出改了哪里）。

用法：
    python compare_forms.py <招标_extract输出.txt> <响应_extract输出.txt> [固定文本清单.txt]

输入是 extract.py dump 的输出（形如「[P0001|样式] 正文」）。
第三个参数可选：一行一条固定文本的文件；不给则用内置的常见固定条款清单。
"""
import io
import re
import sys
import difflib

DEFAULT_FIXED = [
    '1.我方知悉参加本次采购活动的风险，我方承诺接受采购文件的全部条款且无任何异议。',
    '2.我方承诺在响应有效期内不修改、不撤销响应文件。',
    '如与我方成交：',
    '（1）我方承诺收到成交通知书后，在规定的期限内与你方签订合同。',
    '（2）我方承诺按照采购文件规定向你方递交履约担保。',
    '（3）我方承诺在合同约定的期限内完成所有采购内容。',
    '我方在此声明，所递交的响应文件及有关资料内容完整、真实和准确。',
    '法定代表人（单位负责人）身份证明',
    '授权委托书',
    '代理人无转委托权。',
    '特此证明。',
    '注：供应商应根据供应商须知实质性响应采购文件资料要求填写。',
]


def load_paras(path):
    """从 extract.py dump 输出里取出段落文本。"""
    out = []
    for line in io.open(path, encoding='utf-8'):
        m = re.match(r'^\[P\d+\|[^|]*\] (.*)$', line.rstrip('\n'))
        if m:
            out.append(m.group(1))
    return out


def norm(s):
    """归一化：去空白、全半角标点统一，用于排除无关差异。"""
    s = s.replace(' ', '').replace('\u3000', '').replace('\t', '')
    for a, b in (('（', '('), ('）', ')'), ('，', ','), ('。', '.'), ('：', ':'),
                 ('；', ';'), ('、', ','), ('“', '"'), ('”', '"')):
        s = s.replace(a, b)
    return s


def main():
    if len(sys.argv) < 3:
        print(__doc__)
        sys.exit(1)
    tender_path, resp_path = sys.argv[1], sys.argv[2]
    if len(sys.argv) > 3:
        fixed = [l.strip() for l in io.open(sys.argv[3], encoding='utf-8') if l.strip()]
    else:
        fixed = DEFAULT_FIXED

    tender = load_paras(tender_path)
    resp = load_paras(resp_path)
    rset = {}
    for p in resp:
        rset.setdefault(norm(p), p)

    print('招标段落 %d 条，响应段落 %d 条\n' % (len(tender), len(resp)))
    print('### 固定条款逐字比对')
    ok = diff = miss = 0
    for f in fixed:
        n = norm(f)
        if n in rset:
            print('  OK    %s' % f[:70])
            ok += 1
            continue
        best = difflib.get_close_matches(n, list(rset.keys()), n=1, cutoff=0.6)
        if best:
            print('  DIFF  %s' % f[:70])
            print('        招标: %s' % f[:160])
            print('        响应: %s' % rset[best[0]][:160])
            diff += 1
        else:
            print('  MISS  %s' % f[:160])
            miss += 1
    print('\n合计：一致 %d，被改动 %d，缺失 %d' % (ok, diff, miss))
    print('说明：DIFF 需人工确认是填写值差异还是改动了模板措辞；MISS 表示响应文件里找不到该句。')


if __name__ == '__main__':
    main()
