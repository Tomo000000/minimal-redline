"""端到端测试：python tests/test_redline.py（需 lxml + python-docx，Python 3 + lxml + python-docx）"""
import json, os, subprocess, sys, tempfile, zipfile
from lxml import etree
from docx import Document

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
import redline as R

W = R.W
def q(t): return R.q(t)

def make_sample(path):
    d = Document()
    p = d.add_paragraph()
    p.add_run('甲方：上海测试科技有限公司，统一社会信用代码：')
    p.add_run('91310115MA1H7XXX0A').bold = True          # 代码单独一个加粗 run
    p.add_run('。')
    d.add_paragraph('9.2 若乙方预期交货，每逾期一日按合同总价的千分之一支付违约金。')
    p3 = d.add_paragraph()
    p3.add_run('乙方应于收到发票后30日内支付')
    r = p3.add_run('RMB1,600,000.00元')
    r.italic = True
    p3.add_run('。')
    p4 = d.add_paragraph()
    p4.add_run('6.2 货物签收即视为验收合格，')
    h = p4.add_run('（内部备注）'); h.font.hidden = True       # 隐藏文字紧挨着改动点
    p4.add_run('甲方不得再提出质量异议。')
    d.add_paragraph('重复的一句。')
    d.add_paragraph('重复的一句。')
    t = d.add_table(rows=1, cols=1)
    t.cell(0, 0).text = '合同编号：BG20261109018'
    d.save(path)

def para_by_text(root, needle):
    for p in root.iter(q('p')):
        if needle in R.rejected_text(p):
            return p
    raise AssertionError(needle)

def main():
    tmp = tempfile.mkdtemp()
    src, dst = os.path.join(tmp, 'in.docx'), os.path.join(tmp, 'out.docx')
    make_sample(src)
    edits = [
        {'find': '统一社会信用代码：91310115MA1H7XXX0A', 'replace': '统一社会信用代码：91310115MA1H7YYY9B'},
        {'find': '9.2 若乙方预期交货', 'replace': '9.2 若乙方逾期交货'},
        {'find': '乙方应于收到发票后30日内支付RMB1,600,000.00元', 'replace': '乙方应于收到发票后15个工作日内支付RMB1,800,000.00元'},
        {'find': '货物签收即视为验收合格，', 'replace': '货物签收后七日内完成验收，'},
        {'find': '合同编号：BG20261109018', 'replace': '合同编号：BG20261109019'},
    ]
    ej = os.path.join(tmp, 'e.json'); json.dump(edits, open(ej, 'w'), ensure_ascii=False)
    out = R.run(src, dst, edits, 'Reviewer', dry=False)
    print('\n'.join(out))

    root = etree.fromstring(zipfile.ZipFile(dst).read('word/document.xml'))
    dels = [''.join(t.text for t in d.iter(q('delText'))) for d in root.iter(q('del'))]
    inss = [''.join(t.text for t in i.iter(q('t'))) for i in root.iter(q('ins'))]
    print('删除块:', dels); print('插入块:', inss)
    # 1. 代码整体替换，且沿用加粗
    assert '91310115MA1H7XXX0A' in dels and '91310115MA1H7YYY9B' in inss
    ins_code = [i for i in root.iter(q('ins')) if '91310115MA1H7YYY9B' in ''.join(t.text for t in i.iter(q('t')))][0]
    assert ins_code.find(f'.//{q("b")}') is not None, '插入的代码应沿用加粗'
    # 2. 预期→逾期 按词改
    assert '预期' in dels and '逾期' in inss
    # 3. 期限、金额两处独立；金额沿用斜体
    assert '30' in dels and '15个工作' in inss and 'RMB1,600,000.00' in dels
    ins_amt = [i for i in root.iter(q('ins')) if 'RMB1,800,000.00' in ''.join(t.text for t in i.iter(q('t')))][0]
    assert ins_amt.find(f'.//{q("i")}') is not None, '插入的金额应沿用斜体'
    # 4. 隐藏文字没被带进插入块
    for i in root.iter(q('ins')):
        assert i.find(f'.//{q("vanish")}') is None, '插入块不应带隐藏属性'
    # 5. 表格里的编号整体替换
    assert 'BG20261109018' in dels and 'BG20261109019' in inss
    # 6. 修订 id 唯一，作者正确
    ids = [e.get(q('id')) for e in root.iter(q('ins'), q('del'))]
    assert len(ids) == len(set(ids)), ids
    assert all(e.get(q('author')) == 'Reviewer' for e in root.iter(q('ins'), q('del')))
    # 7. 其他部件逐字节不变
    zi, zo = zipfile.ZipFile(src), zipfile.ZipFile(dst)
    assert [i.filename for i in zi.infolist()] == [i.filename for i in zo.infolist()]
    for n in zi.namelist():
        if n != 'word/document.xml':
            assert zi.read(n) == zo.read(n), n
    # 8. 重复原文要报错，不能乱改
    try:
        R.run(src, os.path.join(tmp, 'x.docx'), [{'find': '重复的一句。', 'replace': '改'}], 'A', dry=False)
        raise AssertionError('应报错')
    except R.RedlineError as e:
        print('重复原文正确报错：', e)
    # 9. 找不到原文要报错
    try:
        R.run(src, os.path.join(tmp, 'x.docx'), [{'find': '不存在的话', 'replace': '改'}], 'A', dry=False)
        raise AssertionError('应报错')
    except R.RedlineError:
        pass
    # 10. python-docx 能打开
    Document(dst)
    # 11. 命令行 dry-run 不写文件
    r = subprocess.run([sys.executable, os.path.join(os.path.dirname(HERE), 'redline.py'), src, os.path.join(tmp, 'dry.docx'), ej, '--dry-run'],
                       capture_output=True, text=True)
    assert r.returncode == 0 and not os.path.exists(os.path.join(tmp, 'dry.docx')), r.stderr
    print('dry-run 输出：\n' + r.stdout)
    print('OUT=' + dst)
    print('ALL PASSED')

if __name__ == '__main__':
    main()
