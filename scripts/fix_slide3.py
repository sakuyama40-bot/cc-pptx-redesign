# -*- coding: utf-8 -*-
import shutil, math
from pptx import Presentation
from pptx.util import Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from lxml import etree

C_BG     = RGBColor(0xFF,0xFF,0xFF)
C_TEXT   = RGBColor(0x22,0x22,0x22)
C_ORANGE = RGBColor(0xF0,0x6A,0x20)
C_LGRAY  = RGBColor(0xF5,0xF7,0xFA)
C_MGRAY  = RGBColor(0x88,0x88,0x99)
C_LINE   = RGBColor(0xDD,0xDD,0xEE)
C_WHITE  = RGBColor(0xFF,0xFF,0xFF)
C_BLUE   = RGBColor(0x3B,0x82,0xF6)
C_PURPLE = RGBColor(0x7C,0x3A,0xED)
C_GREEN  = RGBColor(0x10,0xB9,0x81)
C_YELLOW = RGBColor(0xF5,0x9E,0x0B)
FONT = "BIZ UDPGothic"
SL_W, SL_H, EMU = 1333, 750, 9144

def e(v): return int(v * EMU)

def clear_shapes(slide):
    sp = slide.shapes._spTree
    for el in list(sp):
        tag = etree.QName(el.tag).localname if '{' in el.tag else el.tag
        if tag in ('sp','pic','graphicFrame','cxnSp','grpSp','contentPart'):
            sp.remove(el)

def rect(slide, x, y, w, h, fill=None, lc=None, lw=0):
    s = slide.shapes.add_shape(1, e(x), e(y), e(w), e(h))
    s.fill.solid() if fill else s.fill.background()
    if fill: s.fill.fore_color.rgb = fill
    if lc and lw: s.line.color.rgb = lc; s.line.width = Pt(lw)
    else: s.line.fill.background()
    return s

def tb(slide, x, y, w, h, text, size, bold=False, color=None, align=PP_ALIGN.LEFT, wrap=True):
    color = color or C_TEXT
    t = slide.shapes.add_textbox(e(x), e(y), e(w), e(h))
    tf = t.text_frame; tf.word_wrap = wrap
    p = tf.paragraphs[0]; p.alignment = align
    r = p.add_run(); r.text = text
    r.font.size = Pt(size); r.font.bold = bold
    r.font.color.rgb = color; r.font.name = FONT
    return t

def hline(slide, x, y, w, c=None):
    rect(slide, x, y, w, 1, fill=(c or C_LINE))

def hdr(slide, label, title):
    rect(slide, 0, 0, SL_W, 5, fill=C_ORANGE)
    rect(slide, 35, 10, 170, 30, fill=C_ORANGE)
    tb(slide, 38, 12, 164, 26, label, 10, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
    tb(slide, 218, 10, SL_W-253, 35, title, 17, bold=True, color=C_TEXT)

def ftr(slide):
    rect(slide, 0, SL_H-26, SL_W, 26, fill=C_LGRAY)
    tb(slide, 0, SL_H-23, SL_W, 20,
       '株式会社ラフ  |  Claude Code 導入支援コンサルティング',
       9, color=C_MGRAY, align=PP_ALIGN.CENTER)

def s3(slide):
    clear_shapes(slide)
    rect(slide, 0, 0, SL_W, SL_H, fill=C_BG)
    hdr(slide, 'STRUCTURE', 'あなたの下にAI組織を設置する — COOが4チームを統率する')
    ftr(slide)

    tb(slide, 35, 50, SL_W-70, 22,
       'COOに名前をつけて「AI社員」として迎える。あなたはCOOに話しかけるだけ。COOが4チームに指示を出し、業務が自動で回り始める。',
       10, color=C_MGRAY)

    def vline(x, y, h): rect(slide, x-1, y, 3, h, fill=C_ORANGE)

    # あなたカード（y=82, h=88）→ 下端 170
    ow, oh = 300, 88
    ox, oy = (SL_W-ow)//2, 82
    rect(slide, ox, oy, ow, oh, fill=C_TEXT)
    tb(slide, ox+10, oy+14, ow-20, 34, 'あなた（オーナー）', 18,
       bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
    tb(slide, ox+10, oy+52, ow-20, 24, '業務のゴールを決める人', 12,
       color=RGBColor(0xAA,0xAA,0xBB), align=PP_ALIGN.CENTER)

    # 矢印（170→220）h=50
    vline(SL_W//2, oy+oh, 50)

    # COOカード（y=220, h=105）→ 下端 325
    cw, ch = 340, 105
    cx2, cy2 = (SL_W-cw)//2, oy+oh+50
    rect(slide, cx2, cy2, cw, ch, fill=C_ORANGE)
    tb(slide, cx2+10, cy2+10, cw-20, 40, 'COO（○○くん）', 22,
       bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
    tb(slide, cx2+10, cy2+52, cw-20, 26, '音声で話しかけるだけで指示完了', 13,
       color=RGBColor(0xFF,0xE0,0xC0), align=PP_ALIGN.CENTER)
    tb(slide, cx2+10, cy2+78, cw-20, 22,
       '高市くん / ゲイツくん / 三木谷くん … 好きな名前でOK', 10,
       color=RGBColor(0xFF,0xCC,0xAA), align=PP_ALIGN.CENTER)

    # 矢印（325→375）h=50
    vline(SL_W//2, cy2+ch, 50)

    # 水平接続ライン（y=375）
    line_y = cy2+ch+50

    teams = [
        ('Engineering', 'コード・自動化',
         'スクリプト作成\nAPI連携・ツール構築', C_BLUE),
        ('Business',    '分析・戦略',
         'データ分析\n意思決定サポート',   C_PURPLE),
        ('Content',     '資料・文章',
         '提案書・報告書\nマニュアル作成', C_GREEN),
        ('Operations',  'タスク管理',
         'スケジュール実行\n進捗監視・通知', C_YELLOW),
    ]
    tw, th, tgap = 285, 170, 18
    total_tw = 4*tw + 3*tgap
    tx0 = (SL_W-total_tw)//2

    # 水平ライン
    rect(slide, tx0+tw//2, line_y-1, total_tw-tw, 3, fill=C_LINE)

    for i,(nm, role, desc, col) in enumerate(teams):
        tx = tx0 + i*(tw+tgap)
        # 縦矢印（375→407）h=32
        vline(tx+tw//2, line_y, 32)
        ty = line_y+32   # チームカード top = 407

        rect(slide, tx, ty, tw, th, fill=col)
        # チーム名
        tb(slide, tx+10, ty+14, tw-20, 32, nm, 16,
           bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
        # 役割
        tb(slide, tx+10, ty+48, tw-20, 24, role, 11,
           bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
        # 区切り線（白）
        hline(slide, tx+15, ty+76, tw-30, c=C_WHITE)
        # 説明（2行）
        tb(slide, tx+10, ty+84, tw-20, 78, desc, 12,
           color=C_WHITE, align=PP_ALIGN.CENTER, wrap=True)

    # 下部メモボックス（407+170+14=591）
    note_y = line_y + 32 + th + 12
    rect(slide, 35, note_y, SL_W-70, 40, fill=C_LGRAY, lc=C_LINE, lw=1)
    tb(slide, 50, note_y+10, SL_W-100, 22,
       '※ COOの名前はプレゼン後に自由に設定できます。話しかけやすい名前ほど使いやすい組織になります。',
       11, color=C_MGRAY)


# メイン
PPTX = r'C:\Users\sakuy\OneDrive\Desktop\claude code新規提案PJ\Claude_Code_提案書_岡田社長向け_v2.pptx'
prs = Presentation(PPTX)
slides = list(prs.slides)
print(f'total slides: {len(slides)}')
print('Fixing slide 3...')
s3(slides[2])
prs.save(PPTX)
print('Saved:', PPTX)
