#!/usr/bin/env python3
"""
minimal-redline：在 docx 原包里做「最小改动」的修订痕迹（Track Changes）。

用法：
  python redline.py 原件.docx 输出.docx edits.json [--author "Reviewer"] [--dry-run]
  python redline.py 原件.docx 输出.docx --find "原文一句" --replace "改后一句" [--dry-run]

edits.json：[{"find": "原文中唯一的一段（可以是整句）", "replace": "改后的这段",
              "part": "word/document.xml"（可省）, "whole": false（可省，true=整段删整段插）}]

规则：
- find 只需给到能唯一定位的整句，脚本自己算出真正变了的部分，只对这部分标删除/插入。
- 统一社会信用代码、编号、金额、日期、条款号、英文单词、【占位符】视为整体：要改就整个删、整个插。
- 两处改动之间只隔 1-2 个字时合并成一处；改得很碎（3 处以上且中间没变的字比改掉的少）时，保留首尾相同部分、中间整块替换。
- 只改了一个汉字时带上相邻一个字按词改（预期→逾期）。
- 插入的文字沿用被替换文字的格式，但去掉隐藏属性（w:vanish）。
- 只替换被改的 XML 部件，其他部件原样复制。
依赖：lxml（pip install lxml）。
"""
import argparse, copy, datetime, difflib, json, re, sys, zipfile
from lxml import etree

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
XML_NS = 'http://www.w3.org/XML/1998/namespace'
def q(tag): return f'{{{W}}}{tag}'

# ---------------------------------------------------------------- 分词
TOKEN_RE = re.compile(r'''
    【[^】]*】                                                   # 占位符
  | \d{4}\s*年\s*\d{1,2}\s*月(?:\s*\d{1,2}\s*日)?                # 日期
  | 第\s*[一二三四五六七八九十百零〇\d]+\s*[条款项章节]             # 条款号
  | [A-Za-z¥￥$]{0,3}\d{1,3}(?:[,，]\d{3})+(?:\.\d+)?%?           # 带千分位的金额
  | [零壹贰叁肆伍陆柒捌玖拾佰仟万亿元角分整]{2,}                    # 大写金额
  | [0-9A-Za-z]+(?:[-_/.:@][0-9A-Za-z]+)*%?                     # 代码、编号、数字、英文单词
  | \s+
  | .
''', re.X | re.S)

def tokenize(s):
    return TOKEN_RE.findall(s)

def plan_changes(old, new, whole=False):
    """返回 [(相对 old 的起点, 旧文本, 新文本)]，已是最小且符合规则的改动块。"""
    if old == new:
        return []
    if whole:
        return [(0, old, new)]
    a, b = tokenize(old), tokenize(new)
    ops = difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes()
    segs = []  # [kind, old_text, new_text]
    for tag, i1, i2, j1, j2 in ops:
        segs.append(['eq' if tag == 'equal' else 'chg', ''.join(a[i1:i2]), ''.join(b[j1:j2])])
    # 只改了一个汉字（如 预→逾）：带上相邻一个字，按词改（预期→逾期），更像人工修订
    cjk = lambda ch: '\u4e00' <= ch <= '\u9fff'
    for k, sg in enumerate(segs):
        if sg[0] == 'chg' and len(sg[1]) == 1 and len(sg[2]) == 1 and cjk(sg[1]) and cjk(sg[2]):
            if k + 1 < len(segs) and segs[k+1][0] == 'eq' and segs[k+1][1] and cjk(segs[k+1][1][0]):
                ch = segs[k+1][1][0]
                sg[1] += ch; sg[2] += ch; segs[k+1][1] = segs[k+1][1][1:]; segs[k+1][2] = segs[k+1][2][1:]
            elif k > 0 and segs[k-1][0] == 'eq' and segs[k-1][1] and cjk(segs[k-1][1][-1]):
                ch = segs[k-1][1][-1]
                sg[1] = ch + sg[1]; sg[2] = ch + sg[2]; segs[k-1][1] = segs[k-1][1][:-1]; segs[k-1][2] = segs[k-1][2][:-1]
    segs = [sg for sg in segs if sg[0] == 'chg' or sg[1]]
    k = 1
    while k < len(segs):  # 紧挨着的两块改动并成一块
        if segs[k][0] == 'chg' and segs[k-1][0] == 'chg':
            segs[k-1] = ['chg', segs[k-1][1] + segs[k][1], segs[k-1][2] + segs[k][2]]
            del segs[k]
        else:
            k += 1
    # 合并：两处改动之间只隔 1-2 个字（或只隔空白/标点）时并成一处
    merged = True
    while merged:
        merged = False
        for k in range(1, len(segs) - 1):
            if segs[k][0] == 'eq' and segs[k-1][0] == 'chg' and segs[k+1][0] == 'chg':
                gap = segs[k][1]
                if len(gap.strip()) <= 2:
                    segs[k-1] = ['chg', segs[k-1][1] + gap + segs[k+1][1], segs[k-1][2] + gap + segs[k+1][2]]
                    del segs[k:k+2]
                    merged = True
                    break
    # 改得很碎（3 处以上，且夹在中间没变的字比改掉的字还少）：保留首尾相同部分，中间整块替换
    chg_idx = [k for k, s in enumerate(segs) if s[0] == 'chg']
    if len(chg_idx) >= 3:
        span = segs[chg_idx[0]:chg_idx[-1] + 1]
        kept = sum(len(s[1]) for s in span if s[0] == 'eq')
        changed = sum(len(s[1]) for s in span if s[0] == 'chg')
    if len(chg_idx) >= 3 and kept < changed:
        f, l = chg_idx[0], chg_idx[-1]
        mid = segs[f:l+1]
        segs[f:l+1] = [['chg', ''.join(s[1] for s in mid), ''.join(s[2] for s in mid)]]
    out, pos = [], 0
    for kind, o, n in segs:
        if kind == 'chg':
            out.append((pos, o, n))
        pos += len(o)
    return out

# ---------------------------------------------------------------- 段落文本模型
LOCKED = {q('hyperlink'), q('ins'), q('del'), q('smartTag'), q('fldSimple'), q('sdt'),
          q('moveFrom'), q('moveTo'), q('customXml')}

def run_text(r):
    parts, plain = [], True
    for c in r:
        if c.tag == q('rPr'):
            continue
        if c.tag == q('t'):
            parts.append(c.text or '')
        elif c.tag == q('tab'):
            parts.append('\t'); plain = False
        elif c.tag in (q('br'), q('cr')):
            parts.append('\n'); plain = False
        else:
            plain = False
    return ''.join(parts), plain

def visible_text(el):
    if el.tag == q('del') or el.tag == q('moveFrom'):
        return ''
    return ''.join(t.text or '' for t in el.iter(q('t')))

def segments(p):
    """[(元素, 起, 止, 类型)]：类型 run=可拆, opaque=不可拆但可整删, locked=不能动。"""
    out, pos = [], 0
    for c in p:
        if c.tag == q('r'):
            txt, plain = run_text(c)
            kind = 'run' if plain else 'opaque'
        elif c.tag in LOCKED:
            txt, kind = visible_text(c), 'locked'
        else:
            continue
        out.append((c, pos, pos + len(txt), kind))
        pos += len(txt)
    return out

def para_text(p):
    return ''.join(run_text(c)[0] if c.tag == q('r') else visible_text(c)
                   for c in p if c.tag == q('r') or c.tag in LOCKED)

def normalize_run(r):
    """把一个纯文字 run 的多个 w:t 合成一个。"""
    ts = r.findall(q('t'))
    if len(ts) > 1:
        ts[0].text = ''.join(t.text or '' for t in ts)
        for t in ts[1:]:
            r.remove(t)
    if ts:
        ts[0].set(f'{{{XML_NS}}}space', 'preserve')

def split_at(p, offset):
    """确保 offset 处是元素边界；落在不可拆的元素中间就报错。"""
    for el, s, e, kind in segments(p):
        if s < offset < e:
            if kind != 'run':
                raise RedlineError(f'改动边界落在{"超链接/已有修订等" if kind == "locked" else "含制表符/换行的文字块"}中间，需要人工处理')
            normalize_run(el)
            t = el.find(q('t'))
            k = offset - s
            right = copy.deepcopy(el)
            t.text, right.find(q('t')).text = t.text[:k], t.text[k:]
            el.addnext(right)
            return

class RedlineError(Exception):
    pass

def clean_rpr(rpr):
    if rpr is None:
        return None
    rpr = copy.deepcopy(rpr)
    for tag in ('vanish', 'specVanish', 'rPrChange'):
        for x in rpr.findall(q(tag)):
            rpr.remove(x)
    return rpr

class Ctx:
    def __init__(self, root, author, date):
        ids = [int(v) for v in root.xpath('//@w:id', namespaces={'w': W}) if str(v).lstrip('-').isdigit()]
        self.next_id = max(ids + [0]) + 1
        self.author, self.date = author, date
    def nid(self):
        self.next_id += 1
        return str(self.next_id - 1)
    def mark(self, tag):
        el = etree.Element(q(tag))
        el.set(q('id'), self.nid()); el.set(q('author'), self.author); el.set(q('date'), self.date)
        return el

def apply_change(p, start, old, new, ctx):
    end = start + len(old)
    split_at(p, start); split_at(p, end)
    segs = segments(p)
    victims = [x for x in segs if x[1] >= start and x[2] <= end and x[2] > x[1]]
    if any(k == 'locked' for _, _, _, k in victims):
        raise RedlineError('要删除的文字在超链接或已有修订里，需要人工处理')
    # 插入文字用的格式：被删文字的格式 > 前一个 run > 后一个 run
    src = victims[0][0] if victims else None
    if src is None:
        before = [x for x in segs if x[2] == start and x[0].tag == q('r')]
        after = [x for x in segs if x[1] == start and x[0].tag == q('r')]
        src = (before[-1][0] if before else after[0][0] if after else None)
    rpr = clean_rpr(src.find(q('rPr'))) if src is not None else None
    anchor = None
    if victims:
        d = ctx.mark('del')
        victims[0][0].addprevious(d)
        for el, _, _, _ in victims:
            d.append(el)
            for t in el.findall(q('t')):
                t.tag = q('delText'); t.set(f'{{{XML_NS}}}space', 'preserve')
        anchor = d
    if new:
        ins = ctx.mark('ins')
        r = etree.SubElement(ins, q('r'))
        if rpr is not None:
            r.append(rpr)
        t = etree.SubElement(r, q('t')); t.text = new; t.set(f'{{{XML_NS}}}space', 'preserve')
        if anchor is not None:
            anchor.addnext(ins)
        else:
            nxt = [x for x in segments(p) if x[1] == start and x[2] > x[1]]
            if nxt:
                nxt[0][0].addprevious(ins)
            else:
                prev = [x for x in segments(p) if x[2] == start]
                if prev:
                    prev[-1][0].addnext(ins)
                else:
                    p.append(ins)

# ---------------------------------------------------------------- 修订后文本（用于自检）
def accepted_text(p):
    out = []
    for el in p.iter():
        if el.tag == q('t') and not any(a.tag == q('del') for a in el.iterancestors()):
            out.append(el.text or '')
    return ''.join(out)

def rejected_text(p):
    out = []
    for el in p.iter():
        if any(a.tag == q('ins') for a in el.iterancestors()):
            continue
        if el.tag in (q('t'), q('delText')):
            out.append(el.text or '')
    return ''.join(out)

# ---------------------------------------------------------------- 主流程
def run(src, dst, edits, author, dry):
    date = datetime.datetime.now().replace(microsecond=0).isoformat() + 'Z'
    zin = zipfile.ZipFile(src)
    trees, ctxs, report, checks = {}, {}, [], []
    for n, ed in enumerate(edits, 1):
        part = ed.get('part', 'word/document.xml')
        find, repl = ed['find'], ed['replace']
        if part not in trees:
            trees[part] = etree.fromstring(zin.read(part))
        root = trees[part]
        paras = list(root.iter(q('p')))
        hits = [(i, p) for i, p in enumerate(paras) if find in para_text(p)]
        total = sum(para_text(p).count(find) for _, p in hits)
        if total != 1:
            raise RedlineError(f'第{n}处：原文「{find[:40]}」在 {part} 里出现 {total} 次，需要正好 1 次（找不到时检查空格/标点/全半角；多次时把 find 写长一点）')
        idx, p = hits[0]
        base = para_text(p).index(find)
        changes = plan_changes(find, repl, ed.get('whole', False))
        desc = '；'.join(f'删「{o}」插「{nw}」' if o and nw else (f'删「{o}」' if o else f'在「{find[max(0,s-6):s]}」后插「{nw}」')
                        for s, o, nw in changes) or '无变化'
        report.append(f'第{n}处（{part} 第{idx+1}段）：{desc}')
        if dry or not changes:
            continue
        before = para_text(p)
        ctx = ctxs.setdefault(part, Ctx(root, author, date))
        for s, o, nw in sorted(changes, key=lambda c: -c[0]):
            apply_change(p, base + s, o, nw, ctx)
        checks.append((n, part, idx, before, before.replace(find, repl, 1)))
    if dry:
        return report
    with zipfile.ZipFile(dst, 'w') as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename in trees:
                data = etree.tostring(trees[info.filename], xml_declaration=True, encoding='UTF-8', standalone=True)
            zout.writestr(info, data, compress_type=info.compress_type)
    # 自检：拒绝全部修订 = 原文；接受全部修订 = 改后
    zchk = zipfile.ZipFile(dst)
    for n, part, idx, before, after in checks:
        p = list(etree.fromstring(zchk.read(part)).iter(q('p')))[idx]
        if rejected_text(p) != before or accepted_text(p) != after:
            raise RedlineError(f'第{n}处自检失败：接受/拒绝修订后的文字与预期不符，输出文件不可用')
    report.append(f'自检通过：{len(checks)} 处修订，拒绝全部修订=原文，接受全部修订=改后文字。')
    return report

def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('src'); ap.add_argument('dst'); ap.add_argument('edits', nargs='?')
    ap.add_argument('--find'); ap.add_argument('--replace')
    ap.add_argument('--whole', action='store_true')
    ap.add_argument('--part', default='word/document.xml')
    ap.add_argument('--author', default='Reviewer')
    ap.add_argument('--dry-run', action='store_true')
    a = ap.parse_args()
    if a.edits:
        edits = json.load(open(a.edits, encoding='utf-8'))
    elif a.find is not None and a.replace is not None:
        edits = [{'find': a.find, 'replace': a.replace, 'whole': a.whole, 'part': a.part}]
    else:
        ap.error('需要 edits.json，或 --find 加 --replace')
    if a.src == a.dst and not a.dry_run:
        ap.error('输出文件不能和原件相同，请另存')
    try:
        for line in run(a.src, a.dst, edits, a.author, a.dry_run):
            print(line)
    except RedlineError as e:
        print('错误：' + str(e), file=sys.stderr)
        sys.exit(2)

if __name__ == '__main__':
    main()
