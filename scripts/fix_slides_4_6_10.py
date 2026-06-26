# -*- coding: utf-8 -*-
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

def tb(slide, x, y, w, h, text, size, bold=False, color=None,
       align=PP_ALIGN.LEFT, wrap=True):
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

# =====================================================================
# Slide 4: HOW IT WORKS  （カードh=200→370、下部3特徴ボックス追加）
# =====================================================================
def s4(slide):
    clear_shapes(slide)
    rect(slide, 0, 0, SL_W, SL_H, fill=C_BG)
    hdr(slide, 'HOW IT WORKS', 'COOに話しかけるだけ — 音声1声で組織全体が動き出す')
    ftr(slide)
    tb(slide, 35, 50, SL_W-70, 22,
       'マイクに向かってやりたいことを伝えるだけ。COOが判断して4チームに割り振り、成果物があなたの手元に届く。',
       10, color=C_MGRAY)

    steps = [
        ('01', '話す',   '音声 or テキストで\nCOOに指示する\n\n「〇〇をやって」\nそれだけでOK', C_TEXT),
        ('02', 'AI判断', 'COOが内容を解釈し\n4チームに最適な\nかたちで自動分配',          C_ORANGE),
        ('03', '各チーム', 'エンジニアリング/\nビジネス/コンテンツ/\n運用チームが並行実行', C_BLUE),
        ('04', '成果物',  '完成品があなたの\n手元に自動で届く\n\n確認して承認するだけ',   C_GREEN),
    ]
    # カードサイズ: 幅248×高さ370、y=75〜445
    bw, bh, gap = 248, 370, 32
    total = 4*bw + 3*gap
    sx = (SL_W - total) // 2
    sy = 75

    for i, (num, title, desc, col) in enumerate(steps):
        bx = sx + i*(bw+gap)
        # シャドウ
        rect(slide, bx+4, sy+4, bw, bh, fill=RGBColor(0xE0,0xE0,0xEE))
        # カード本体
        rect(slide, bx, sy, bw, bh, fill=C_WHITE, lc=C_LINE, lw=1)
        # 上部カラーバー
        rect(slide, bx, sy, bw, 6, fill=col)
        # 番号（大きく）
        tb(slide, bx+12, sy+16, bw-24, 65, num, 48,
           bold=True, color=col, align=PP_ALIGN.LEFT)
        # タイトル
        tb(slide, bx+12, sy+82, bw-24, 34, title, 20, bold=True, color=C_TEXT)
        # 区切り線
        hline(slide, bx+12, sy+122, bw-24)
        # 説明（余白たっぷり）
        tb(slide, bx+12, sy+132, bw-24, bh-145, desc, 13, color=C_MGRAY, wrap=True)
        # 矢印
        if i < 3:
            tb(slide, bx+bw+8, sy+bh//2-14, gap-14, 28, '▶', 17,
               bold=True, color=C_ORANGE, align=PP_ALIGN.CENTER)

    # 下部：3特徴ボックス（y=460〜580）
    features = [
        ('⏱  スピード',    '人間が操作しなくても\n数分〜十数分で完了',    C_ORANGE),
        ('🔄  繰り返し可能', '同じ指示を毎日・毎週\n自動で繰り返せる',      C_BLUE),
        ('📈  成長する組織', '使うほどCOOが賢くなり\n対応業務が増え続ける', C_GREEN),
    ]
    fw = (SL_W - 70 - 40) // 3
    fh = 115
    fy = sy + bh + 18
    for i, (ft, fd, fc) in enumerate(features):
        fx = 35 + i*(fw+20)
        rect(slide, fx, fy, fw, fh, fill=C_LGRAY, lc=C_LINE, lw=1)
        rect(slide, fx, fy, fw, 5, fill=fc)
        tb(slide, fx+12, fy+12, fw-24, 26, ft, 12, bold=True, color=C_TEXT)
        tb(slide, fx+12, fy+42, fw-24, fh-50, fd, 11, color=C_MGRAY, wrap=True)


# =====================================================================
# Slide 6: WORKFLOW  （カードh=310→530、内容を充実）
# =====================================================================
def s6(slide):
    clear_shapes(slide)
    rect(slide, 0, 0, SL_W, SL_H, fill=C_BG)
    hdr(slide, 'WORKFLOW', '情報収集から業務適用まで — 一気通貫の自動化サイクル')
    ftr(slide)

    steps = [
        ('INPUT',    'STEP 1', C_BLUE,
         'YouTube動画・音声・文書を\nNotebookLMに読み込み\n自動で要点を整理・要約',
         '対応形式\n動画 / 音声 / PDF / テキスト\n\n所要時間\n数分〜十数分で完了'),
        ('GENERATE', 'STEP 2', C_ORANGE,
         'Claude Codeが要約をもとに\n業務用スクリプト・ツールを\n自動生成',
         '生成物の例\nExcel自動集計 / メール自動返信\nPDFレポート / 通知ボット'),
        ('APPLY',    'STEP 3', C_GREEN,
         '生成ツールを御社の実業務に\n即時適用。改善サイクルを\n継続的に回す',
         '運用イメージ\n1回設定すれば毎回自動実行\n定期的にアップデート可能'),
    ]

    # カードサイズ: 幅340×高さ530、y=58〜588
    bw, bh, gap = 340, 530, 55
    total = 3*bw + 2*gap
    sx = (SL_W - total) // 2
    sy = 58

    for i, (lbl, num, col, desc1, desc2) in enumerate(steps):
        bx = sx + i*(bw+gap)
        # シャドウ
        rect(slide, bx+4, sy+4, bw, bh, fill=RGBColor(0xE8,0xE8,0xF0))
        # カード本体
        rect(slide, bx, sy, bw, bh, fill=C_WHITE, lc=C_LINE, lw=1)
        # 上部カラーバー
        rect(slide, bx, sy, bw, 8, fill=col)
        # ステップ番号
        tb(slide, bx+14, sy+18, bw-28, 22, num, 11, color=col, bold=True)
        # メインラベル（大きく）
        tb(slide, bx+14, sy+38, bw-28, 70, lbl, 36, bold=True, color=C_TEXT)
        # 区切り線
        hline(slide, bx+14, sy+115, bw-28)
        # 説明1（概要）
        tb(slide, bx+14, sy+128, bw-28, 100, desc1, 14, color=C_MGRAY, wrap=True)
        # 区切り線2
        hline(slide, bx+14, sy+238, bw-28)
        # 説明2（詳細）
        tb(slide, bx+14, sy+252, bw-28, bh-265, desc2, 13, color=C_TEXT, wrap=True)
        # 矢印
        if i < 2:
            tb(slide, bx+bw+12, sy+bh//2-14, gap-22, 28, '▶', 20,
               bold=True, color=C_ORANGE, align=PP_ALIGN.CENTER)


# =====================================================================
# Slide 10: ROI  （カードh=320→460、事例テキスト充実）
# =====================================================================
def s10(slide):
    clear_shapes(slide)
    rect(slide, 0, 0, SL_W, SL_H, fill=C_BG)
    hdr(slide, 'ROI', '導入で得られる効果 — 時間・コスト・品質の三拍子')
    ftr(slide)

    metrics = [
        ('80%',   '時間削減',   C_ORANGE,
         '定型作業の最大80%を削減',
         'メール返信・日報作成・\n請求書処理・報告書まとめ…\n毎日繰り返す作業が\nすべて自動化される'),
        ('数百万', 'コスト削減', C_BLUE,
         '外注費・人件費を年間で大幅削減',
         '外注すると数十万〜数百万・\n納期も数ヶ月かかっていた作業が\n社内で即日完結。\n積み重なれば年間数百万の差に'),
        ('ゼロ',   '手作業ミス', C_GREEN,
         '24時間365日・ミスなし自動実行',
         '人間の入力ミス・転記漏れ・\nコピペミスがゼロに。\n夜間・休日も止まらない\n自動実行で品質が安定する'),
    ]

    # カードサイズ: 幅380×高さ460、y=58〜518
    bw, bh, gap = 380, 460, 35
    total = 3*bw + 2*gap
    sx = (SL_W - total) // 2
    sy = 58

    for i, (num, lbl, col, sub, desc) in enumerate(metrics):
        bx = sx + i*(bw+gap)
        # シャドウ
        rect(slide, bx+4, sy+4, bw, bh, fill=RGBColor(0xE0,0xE0,0xEE))
        # カード本体
        rect(slide, bx, sy, bw, bh, fill=C_WHITE, lc=C_LINE, lw=1)
        # 上部カラーバー
        rect(slide, bx, sy, bw, 8, fill=col)
        # 巨大数字（一番目立たせる）
        tb(slide, bx+10, sy+15, bw-20, 120,
           num, 80, bold=True, color=col, align=PP_ALIGN.CENTER)
        # 区切り線（カラー）
        hline(slide, bx+30, sy+148, bw-60, c=col)
        # ラベル（時間削減etc）
        tb(slide, bx+10, sy+158, bw-20, 38, lbl, 22,
           bold=True, color=C_TEXT, align=PP_ALIGN.CENTER)
        # サブ説明（1行）
        tb(slide, bx+10, sy+198, bw-20, 28, sub, 11,
           color=C_MGRAY, align=PP_ALIGN.CENTER)
        # 区切り線2
        hline(slide, bx+30, sy+232, bw-60)
        # 詳細説明（大きな余白で）
        tb(slide, bx+20, sy+248, bw-40, bh-260, desc, 13,
           color=C_TEXT, wrap=True)

    # 下部：実績事例ボックス（y=530〜600）
    ey = sy + bh + 18
    rect(slide, 35, ey, SL_W-70, 80, fill=C_LGRAY, lc=C_LINE, lw=1)
    rect(slide, 35, ey, 8, 80, fill=C_ORANGE)
    tb(slide, 55, ey+10, 250, 22, '実際の業務変革イメージ', 11, bold=True)
    cases = [
        'メール対応:  Before 300分/日  →  After 監視だけ',
        '報告書作成:  Before 2〜3時間/件  →  After 30秒で完成',
        'Excel集計:  Before 2〜4時間/週  →  After ボタン1つで即完了',
    ]
    for j, c in enumerate(cases):
        tb(slide, 55, ey+30+j*17, SL_W-100, 16, c, 11, color=C_MGRAY)


# =====================================================================
# メイン
# =====================================================================
PPTX = r'C:\Users\sakuy\OneDrive\Desktop\claude code新規提案PJ\Claude_Code_提案書_岡田社長向け_v2.pptx'
prs = Presentation(PPTX)
slides = list(prs.slides)
print(f'total: {len(slides)} slides')

print('Fixing slide 4 (HOW IT WORKS)...')
s4(slides[3])

print('Fixing slide 6 (WORKFLOW)...')
s6(slides[5])

print('Fixing slide 10 (ROI)...')
s10(slides[9])

prs.save(PPTX)
print('Saved:', PPTX)
