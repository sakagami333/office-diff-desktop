#!/usr/bin/env python3
"""変更履歴（「変更履歴の記録」がオンのまま修正）を含む Word ファイルを作る。

使い方: python make_tracked_sample.py <出力先.docx>
PR コメント版（office-diff-sample）とデスクトップ版（office-diff-desktop）で同じファイルを使い、
どちらも EXPECTED と同じテキストになることをテストで確かめる。
"""
import sys

import docx
from docx.oxml import parse_xml

W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'

# すべて承諾した状態のテキスト（両版の期待値）
EXPECTED = '''# 手順
サイトアカウントを作成すると、画面上にキーが表示されます。
これはつながる段落です。

## つながった見出し

| 項目 | 内容 |
|---|---|
| 手順2 | 作成をクリック |
| セル | 前半後半 |

最後の段落
'''


def run(text):
    return parse_xml(f'<w:r {W}><w:t xml:space="preserve">{text}</w:t></w:r>')


def ins(text, i):
    return parse_xml(f'<w:ins {W} w:id="{i}" w:author="a"><w:r><w:t xml:space="preserve">{text}</w:t></w:r></w:ins>')


def dele(text, i):
    return parse_xml(f'<w:del {W} w:id="{i}" w:author="a"><w:r><w:delText xml:space="preserve">{text}</w:delText></w:r></w:del>')


def mark_deleted(p, i):
    """段落記号（改行）を削除済みにする → 承諾すると次の段落とつながる。"""
    ppr = p._p.get_or_add_pPr()
    ppr.append(parse_xml(f'<w:rPr {W}><w:del w:id="{i}" w:author="a"/></w:rPr>'))


def row_deleted(row, i):
    tr = row._tr
    trpr = tr.get_or_add_trPr()
    trpr.append(parse_xml(f'<w:del {W} w:id="{i}" w:author="a"/>'))


def main(out):
    d = docx.Document()
    d.add_heading('手順', 1)

    # 1. 文中の削除と挿入（教材 3.1.2 で起きたもの）
    p = d.add_paragraph()
    p._p.append(dele('サイトを利用開始', 1))
    p._p.append(ins('サイトアカウントを作成', 2))
    p._p.append(run('すると、画面上にキーが表示されます。'))

    # 2. 改行の削除: 「これはつながる」＋「段落です。」→ 1つの段落
    p = d.add_paragraph('これはつながる')
    mark_deleted(p, 3)
    d.add_paragraph('段落です。')

    # 3. 改行の削除で、次の段落の書式（見出し）になる
    p = d.add_paragraph('つながった')
    mark_deleted(p, 4)
    d.add_heading('見出し', 2)

    # 4. 表: 行の削除・セル内の変更履歴・セル内の改行の削除
    t = d.add_table(rows=4, cols=2)
    t.rows[0].cells[0].text, t.rows[0].cells[1].text = '項目', '内容'
    t.rows[1].cells[0].text, t.rows[1].cells[1].text = '手順1', 'この行は削除された'
    row_deleted(t.rows[1], 5)
    t.rows[2].cells[0].text = '手順2'
    cp = t.rows[2].cells[1].paragraphs[0]
    cp._p.append(dele('OK', 6))
    cp._p.append(ins('作成', 7))
    cp._p.append(run('をクリック'))
    c = t.rows[3].cells[1]
    t.rows[3].cells[0].text = 'セル'
    c.paragraphs[0].text = '前半'
    mark_deleted(c.paragraphs[0], 8)
    c.add_paragraph('後半')

    # 5. 段落ごと削除（文字も改行も削除）→ 何も残らない
    p = d.add_paragraph()
    p._p.append(dele('消えた段落', 9))
    mark_deleted(p, 10)
    d.add_paragraph('最後の段落')

    d.save(out)


if __name__ == '__main__':
    main(sys.argv[1])
