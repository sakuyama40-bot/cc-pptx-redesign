# -*- coding: utf-8 -*-
import shutil, math
from pptx import Presentation
from pptx.util import Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from lxml import etree

C_BG     = RGBColor(0xFF,0xFF,0xFF)
C_DARK   = RGBColor(0x11,0x11,0x1A)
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
C_RED    = RGBColor(0xEF,0x44,0x44)
FONT     = "BIZ UDPGothic"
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

def oval(slide, x, y, w, h, fill, lc=None, lw=0):
    s = slide.shapes.add_shape(9, e(x), e(y), e(w), e(h))
    s.fill.solid(); s.fill.fore_color.rgb = fill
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

def hline(slide, x, y, w, c=None):
    rect(slide, x, y, w, 1, fill=c or C_LINE)

# ── Slide 1: タイトル ──────────────────────────────────────────
def s1(slide):
    clear_shapes(slide)
    rect(slide, 0, 0, SL_W, SL_H, fill=C_DARK)
    rect(slide, 0, 0, 8, SL_H, fill=C_ORANGE)
    for gx in range(560, SL_W, 55):
        rect(slide, gx, 0, 1, SL_H, fill=RGBColor(0x28,0x28,0x40))
    for gy in range(0, SL_H, 55):
        rect(slide, 560, gy, SL_W-560, 1, fill=RGBColor(0x28,0x28,0x40))
    for i in range(9):
        rect(slide, 600+i*85, 80+(i%4)*155, 7, 7, fill=C_ORANGE)
    tb(slide, 30, 22, 300, 26, '株式会社ラフ', 13, color=C_ORANGE)
    tb(slide, 42, 185, 680, 60, 'Claude Code で実現する', 30,
       color=RGBColor(0xCC,0xCC,0xDD))
    tb(slide, 42, 245, 720, 130, '業務自動化革命', 62, bold=True, color=C_WHITE)
    rect(slide, 42, 382, 380, 2, fill=C_ORANGE)
    tb(slide, 42, 390, 620, 34,
       'コピペ・手作業ゼロへ。AIが現場を動かす。', 16, color=C_ORANGE)
    pts = ['✓  Claude Code が業務自動化の中心になる理由',
           '✓  コピペ作業が完全になくなるメカニズム',
           '✓  御社でそのまま使える自動化の具体例',
           '✓  導入プランと投資対効果']
    for i,p in enumerate(pts):
        tb(slide, 42, 438+i*40, 580, 36, p, 12,
           color=RGBColor(0xAA,0xAA,0xBB))

# ── Slide 2: ENVIRONMENT ──────────────────────────────────────
def s2(slide):
    clear_shapes(slide)
    rect(slide, 0, 0, SL_W, SL_H, fill=C_BG)
    hdr(slide, 'ENVIRONMENT', 'この4環境の共存が、あらゆる作業の自動化を実現する')
    ftr(slide)
    tb(slide, 35, 52, SL_W-70, 22,
       'Claude Code を中心に、VSCode・Node.js・GitHub・PowerShell が連動。コード生成から実行・保存・通知まで、すべて自律完結。',
       10, color=C_MGRAY)
    cx, cy, cr = 666, 390, 85
    oval(slide, cx-cr-10, cy-cr-10, (cr+10)*2, (cr+10)*2,
         RGBColor(0xFF,0xF0,0xE8), lc=C_ORANGE, lw=2)
    oval(slide, cx-cr, cy-cr, cr*2, cr*2, C_ORANGE)
    tb(slide, cx-cr+8, cy-22, cr*2-16, 44, 'Claude\nCode', 16,
       bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
    nodes = [
        ('VS Code',    '作業部屋',     cx-460, cy-125, C_BLUE),
        ('Node.js',    '実行エンジン', cx+270, cy-125, C_GREEN),
        ('GitHub',     'バージョン管理', cx+270, cy+95, C_PURPLE),
        ('PowerShell', 'OS操作',       cx-460, cy+95, C_YELLOW),
    ]
    nw, nh = 155, 78
    for nm, role, nx, ny, col in nodes:
        ncx, ncy = nx+nw/2, ny+nh/2
        dx, dy = ncx-cx, ncy-cy
        dist = math.sqrt(dx*dx+dy*dy)
        sx, sy2 = cx+dx/dist*cr, cy+dy/dist*cr
        mx = (sx+ncx)/2
        for lx,ly,lw2,lh in [(min(sx,mx),sy2-1,abs(mx-sx)+1,2),
                              (mx-1,min(sy2,ncy),2,abs(ncy-sy2)+1),
                              (min(mx,ncx),ncy-1,abs(ncx-mx)+1,2)]:
            rect(slide,lx,ly,lw2,lh, fill=C_LINE)
        rect(slide, nx, ny, nw, nh, fill=C_WHITE, lc=col, lw=2)
        rect(slide, nx, ny, nw, 6, fill=col)
        tb(slide, nx+6, ny+12, nw-12, 26, nm, 13, bold=True, color=C_TEXT, align=PP_ALIGN.CENTER)
        tb(slide, nx+6, ny+42, nw-12, 20, role, 9, color=C_MGRAY, align=PP_ALIGN.CENTER)
    tb(slide, 35, SL_H-52, SL_W-70, 22,
       '▶  この5つが一体となって動くことで「コピペ不要・手作業ゼロ」の完全自動化が実現する',
       11, bold=True, color=C_ORANGE)

# ── Slide 3: STRUCTURE ──────────────────────────────────────────
def s3(slide):
    clear_shapes(slide)
    rect(slide, 0, 0, SL_W, SL_H, fill=C_BG)
    hdr(slide, 'STRUCTURE', 'あなたの下にAI組織を設置する — COOが4チームを統率する')
    ftr(slide)
    tb(slide, 35, 50, SL_W-70, 22,
       'COOに名前をつけて「AI社員」として迎える。あなたはCOOに話しかけるだけ。COOが4チームに指示を出し、業務が自動で回り始める。',
       10, color=C_MGRAY)
    def vline(x, y, h): rect(slide, x-1, y, 3, h, fill=C_ORANGE)

    # ── あなた（オーナー）カード ──
    ow, oh = 300, 88
    ox, oy = (SL_W-ow)//2, 82
    rect(slide, ox, oy, ow, oh, fill=C_TEXT)
    tb(slide, ox+10, oy+14, ow-20, 34, 'あなた（オーナー）', 18,
       bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
    tb(slide, ox+10, oy+52, ow-20, 24, '業務のゴールを決める人', 12,
       color=RGBColor(0xAA,0xAA,0xBB), align=PP_ALIGN.CENTER)

    # ── 矢印 ──
    vline(SL_W//2, oy+oh, 50)

    # ── COO カード ──
    cw, ch = 340, 105
    cx2, cy2 = (SL_W-cw)//2, oy+oh+50
    rect(slide, cx2, cy2, cw, ch, fill=C_ORANGE)
    tb(slide, cx2+10, cy2+10, cw-20, 42, 'COO（○○くん）', 22,
       bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
    tb(slide, cx2+10, cy2+54, cw-20, 26, '音声で話しかけるだけで指示完了', 13,
       color=RGBColor(0xFF,0xE0,0xC0), align=PP_ALIGN.CENTER)
    tb(slide, cx2+10, cy2+78, cw-20, 22, '高市くん / ゲイツくん / 三木谷くん … 好きな名前でOK', 10,
       color=RGBColor(0xFF,0xCC,0xAA), align=PP_ALIGN.CENTER)

    # ── 矢印 ──
    vline(SL_W//2, cy2+ch, 50)

    # ── 水平接続ライン ──
    line_y = cy2+ch+50
    teams = [
        ('Engineering', 'コード・自動化', 'スクリプト作成\nAPI連携・ツール構築', C_BLUE),
        ('Business',    '分析・戦略',     'データ分析\n意思決定サポート',         C_PURPLE),
        ('Content',     '資料・文章',     '提案書・報告書\nマニュアル作成',        C_GREEN),
        ('Operations',  'タスク管理',     'スケジュール実行\n進捗監視・通知',      C_YELLOW),
    ]
    tw, th, tgap = 285, 168, 18
    total_tw = 4*tw + 3*tgap
    tx0 = (SL_W-total_tw)//2
    rect(slide, tx0+tw//2, line_y-1, total_tw-tw, 3, fill=C_LINE)
    for i,(nm,role,desc,col) in enumerate(teams):
        tx = tx0+i*(tw+tgap)
        vline(tx+tw//2, line_y, 32)
        ty = line_y+32
        rect(slide, tx, ty, tw, th, fill=col)
        tb(slide, tx+10, ty+14, tw-20, 32, nm, 16,
           bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
        tb(slide, tx+10, ty+48, tw-20, 24, role, 11,
           bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
        hline(slide, tx+15, ty+75, tw-30, c=RGBColor(0xFF,0xFF,0xFF))
        tb(slide, tx+10, ty+84, tw-20, 75, desc, 12,
           color=C_WHITE, align=PP_ALIGN.CENTER, wrap=True)

    # ── 下部メモ ──
    note_y = line_y + 32 + th + 14
    rect(slide, 35, note_y, SL_W-70, 38, fill=C_LGRAY, lc=C_LINE, lw=1)
    tb(slide, 50, note_y+10, SL_W-100, 22,
       '※ COOの名前はプレゼン後に自由に設定できます。話しかけやすい名前ほど使いやすい組織になります。',
       11, color=C_MGRAY)

# ── Slide 4: HOW IT WORKS ────────────────────────────────────────
def s4(slide):
    clear_shapes(slide)
    rect(slide, 0, 0, SL_W, SL_H, fill=C_BG)
    hdr(slide, 'HOW IT WORKS', 'COOに話しかけるだけ — 音声1声で組織全体が動き出す')
    ftr(slide)
    tb(slide, 35, 52, SL_W-70, 22,
       'マイクに向かってやりたいことを伝えるだけ。COOが判断して4チームに割り振り、成果物があなたの手元に届く。',
       10, color=C_MGRAY)
    steps = [('01','話す','音声 or テキストで\nCOOに指示',C_TEXT),
             ('02','AI判断','COOが内容を解釈\nチームに分配',C_ORANGE),
             ('03','各チーム','4チームが\n並行実行',C_BLUE),
             ('04','成果物','完成品が\n手元に届く',C_GREEN)]
    bw, bh, gap = 248, 200, 32
    total = 4*bw+3*gap
    sx = (SL_W-total)//2
    sy = 88
    for i,(num,title,desc,col) in enumerate(steps):
        bx = sx+i*(bw+gap)
        rect(slide, bx+4, sy+4, bw, bh, fill=RGBColor(0xE0,0xE0,0xEE))
        rect(slide, bx, sy, bw, bh, fill=C_WHITE, lc=C_LINE, lw=1)
        rect(slide, bx, sy, bw, 6, fill=col)
        tb(slide, bx+12, sy+16, bw-24, 55, num, 40,
           bold=True, color=col, align=PP_ALIGN.LEFT)
        tb(slide, bx+12, sy+72, bw-24, 32, title, 18,
           bold=True, color=C_TEXT)
        hline(slide, bx+12, sy+110, bw-24)
        tb(slide, bx+12, sy+118, bw-24, 72, desc, 12, color=C_MGRAY, wrap=True)
        if i < 3:
            tb(slide, bx+bw+8, sy+bh//2-14, gap-14, 28, '▶', 17,
               bold=True, color=C_ORANGE, align=PP_ALIGN.CENTER)
    tb(slide, 35, SL_H-52, SL_W-70, 22,
       '実例：「先週の完了案件の報告書を全部PDFにして担当者にメールして」→ COOが即座に分解・実行 → 数分後に完了報告',
       11, bold=True, color=C_BLUE)

# ── Slide 5: SOLUTION ────────────────────────────────────────────
def s5(slide):
    clear_shapes(slide)
    rect(slide, 0, 0, SL_W, SL_H, fill=C_BG)
    hdr(slide, 'SOLUTION', 'Claude Code が「業務自動化の司令塔」になる')
    ftr(slide)
    tb(slide, 35, 52, SL_W-70, 22,
       '各ツールが役割を持ち、Claude Code の指揮のもとで連携。これが「コピペ不要」の自動化基盤です。',
       10, color=C_MGRAY)
    items = [('Claude Code','全体を指揮するAI司令塔。コード生成・実行・修正・\nファイル操作を自律的に完結させる。',C_ORANGE),
             ('VS Code','Claude Codeが常駐する「作業部屋」。\nターミナルからClaude Codeに指示を出す。',C_BLUE),
             ('Node.js','自動化スクリプトの実行エンジン。\nAPIの呼び出し・データ処理を担当。',C_GREEN),
             ('GitHub','コードの保存・バージョン管理。\n変更履歴を自動で記録しチームで共有。',C_PURPLE)]
    cw = (SL_W-90)//2
    ch = 220
    for i,(nm,desc,col) in enumerate(items):
        cx = 35+(i%2)*(cw+20)
        cy = 78+(i//2)*(ch+16)
        rect(slide, cx+3, cy+3, cw, ch, fill=RGBColor(0xE4,0xE4,0xF0))
        rect(slide, cx, cy, cw, ch, fill=C_WHITE, lc=C_LINE, lw=1)
        rect(slide, cx, cy, cw, 7, fill=col)
        tb(slide, cx+14, cy+16, cw-28, 30, nm, 16, bold=True, color=C_TEXT)
        hline(slide, cx+14, cy+50, cw-28)
        tb(slide, cx+14, cy+58, cw-28, ch-70, desc, 12, color=C_MGRAY, wrap=True)

# ── Slide 6: WORKFLOW ────────────────────────────────────────────
def s6(slide):
    clear_shapes(slide)
    rect(slide, 0, 0, SL_W, SL_H, fill=C_BG)
    hdr(slide, 'WORKFLOW', '情報収集から業務適用まで — 一気通貫の自動化サイクル')
    ftr(slide)
    steps = [('INPUT','STEP 1','YouTube動画・音声・文書を\nNotebookLMに読み込み\n自動で要点を整理・要約',C_BLUE),
             ('GENERATE','STEP 2','Claude Codeが要約をもとに\n業務用スクリプト・ツールを\n自動生成',C_ORANGE),
             ('APPLY','STEP 3','生成ツールを御社の実業務に\n即時適用。改善サイクルを\n継続的に回す',C_GREEN)]
    bw, bh, gap = 340, 310, 55
    total = 3*bw+2*gap
    sx = (SL_W-total)//2
    sy = 78
    for i,(lbl,num,desc,col) in enumerate(steps):
        bx = sx+i*(bw+gap)
        rect(slide, bx+4, sy+4, bw, bh, fill=RGBColor(0xE8,0xE8,0xF0))
        rect(slide, bx, sy, bw, bh, fill=C_WHITE, lc=C_LINE, lw=1)
        rect(slide, bx, sy, bw, 8, fill=col)
        tb(slide, bx+14, sy+18, bw-28, 22, num, 11, color=col, bold=True)
        tb(slide, bx+14, sy+38, bw-28, 45, lbl, 28, bold=True, color=C_TEXT)
        hline(slide, bx+14, sy+90, bw-28)
        tb(slide, bx+14, sy+102, bw-28, bh-115, desc, 13, color=C_MGRAY, wrap=True)
        if i < 2:
            tb(slide, bx+bw+12, sy+bh//2-14, gap-22, 28, '▶', 20,
               bold=True, color=C_ORANGE, align=PP_ALIGN.CENTER)

# ── Slide 7: BEFORE / AFTER ──────────────────────────────────────
def s7(slide):
    clear_shapes(slide)
    rect(slide, 0, 0, SL_W, SL_H, fill=C_BG)
    hdr(slide, 'TRANSFORMATION', '「コピペ地獄」からの解放 — すべてVSCode内で自律完結')
    ftr(slide)
    pw, ph, py = 550, 550, 60
    rect(slide, 28, py, pw, ph, fill=RGBColor(0xFF,0xF5,0xF5), lc=C_RED, lw=2)
    rect(slide, 28, py, pw, 8, fill=C_RED)
    tb(slide, 28, py+14, pw, 32, 'BEFORE', 22, bold=True, color=C_RED, align=PP_ALIGN.CENTER)
    tb(slide, 28, py+48, pw, 20, 'コピペの往復地獄', 12, color=C_RED, align=PP_ALIGN.CENTER)
    bi = ['Gemini でコード生成を依頼',
          'コードをコピー → VS Code に貼り付け',
          '実行 → エラー発生',
          'エラーをまた Gemini に貼り付け',
          '修正コードをまた貼り付け…',
          'この往復を何度も繰り返す']
    for j,it in enumerate(bi):
        iy = py+80+j*72
        rect(slide, 48, iy, pw-40, 58, fill=RGBColor(0xFF,0xEC,0xEC), lc=RGBColor(0xFF,0xCC,0xCC), lw=1)
        tb(slide, 60, iy+10, pw-64, 36, it, 11, color=RGBColor(0x99,0x22,0x22))
    tb(slide, 578, py+ph//2-42, 148, 84, '→', 68, bold=True, color=C_ORANGE, align=PP_ALIGN.CENTER)
    ax = 726
    rect(slide, ax, py, pw, ph, fill=RGBColor(0xF0,0xFF,0xF5), lc=C_GREEN, lw=2)
    rect(slide, ax, py, pw, 8, fill=C_GREEN)
    tb(slide, ax, py+14, pw, 32, 'AFTER', 22, bold=True, color=C_GREEN, align=PP_ALIGN.CENTER)
    tb(slide, ax, py+48, pw, 20, 'Claude Code が全て自律完結', 12, color=C_GREEN, align=PP_ALIGN.CENTER)
    ai = ['日本語で指示するだけ',
          'ファイルを直接自動生成',
          'Node.js で自動テスト実行',
          'エラーを自動で特定・修正',
          '成功するまで自律ループ',
          'コピペ不要・手作業ゼロ ✓']
    for j,it in enumerate(ai):
        iy = py+80+j*72
        rect(slide, ax+20, iy, pw-40, 58, fill=RGBColor(0xE8,0xFF,0xEE), lc=RGBColor(0xAA,0xEE,0xBB), lw=1)
        tb(slide, ax+32, iy+10, pw-64, 36, it, 11, color=RGBColor(0x11,0x77,0x44), bold=(j==5))

# ── Slide 8: USE CASES 1/2 ───────────────────────────────────────
def s8(slide):
    clear_shapes(slide)
    rect(slide, 0, 0, SL_W, SL_H, fill=C_BG)
    hdr(slide, 'USE CASES 1/2', '御社でそのまま使える — 業務自動化の具体例')
    ftr(slide)
    cases = [
        ('メール・問い合わせ\n自動処理','受信メールを自動分類。定型返信・\n転送・タスク登録まで自動化。',C_BLUE),
        ('報告書・書類\n自動作成','現場情報を入力するだけで\nWord・PDF報告書を自動生成。',C_GREEN),
        ('データ集計\nグラフ自動化','Excelデータを読み込み\n集計・グラフ作成・送信まで自動。',C_PURPLE),
        ('スケジュール\n日報自動化','カレンダーと連携して\n日報・週報を自動作成・配信。',C_ORANGE),
        ('通知・リマインダー\n自動化','期日・イベントをトリガーに\nLINE・メール・Slackへ自動通知。',C_YELLOW),
        ('Web情報収集\n自動要約','競合情報・ニュースを自動収集し\n要約レポートを毎朝自動生成。',C_BLUE),
    ]
    cw = (SL_W-90)//2
    ch = 155
    for i,(title,desc,col) in enumerate(cases):
        cx = 35+(i%2)*(cw+20)
        cy = 58+(i//2)*(ch+16)
        rect(slide, cx+3, cy+3, cw, ch, fill=RGBColor(0xE4,0xE4,0xF0))
        rect(slide, cx, cy, cw, ch, fill=C_WHITE, lc=C_LINE, lw=1)
        rect(slide, cx, cy, 6, ch, fill=col)
        tb(slide, cx+18, cy+14, cw-28, 42, title, 13, bold=True, color=C_TEXT)
        tb(slide, cx+18, cy+60, cw-28, 85, desc, 11, color=C_MGRAY, wrap=True)

# ── Slide 9: USE CASES 2/2 ───────────────────────────────────────
def s9(slide):
    clear_shapes(slide)
    rect(slide, 0, 0, SL_W, SL_H, fill=C_BG)
    hdr(slide, 'USE CASES 2/2', '御社でそのまま使える — 業務自動化の具体例（続き）')
    ftr(slide)
    cases = [
        ('SNS投稿\n自動化','X・Instagram・Facebookなど複数SNSへの投稿を自動化。\nNoLang・NotebookLMで作成した動画・画像コンテンツを\nスケジュール通りに自動投稿。毎週の更新が「仕組み」で回る。',C_BLUE),
        ('メール依頼→\n一覧表・フォルダ自動転記','受信メールを自動解析し、案件名・担当者・期日などを\nExcel一覧表に自動転記。同時に案件フォルダを自動生成して\n添付ファイルを整理保存。手作業のファイル管理が完全ゼロに。',C_GREEN),
        ('プレゼン資料\n自動作成','「こういう内容で提案書を作って」と指示するだけで\nPowerPointスライド（PPTX）を自動生成。\n図・色・レイアウトも自動調整。このスライド自体がClaude Codeで作成されています。',C_ORANGE),
        ('販促物\n自動生成','プロンプト設計＋画像生成AIと連携し、LINEスタンプ・バナー・\nチラシ・SNS広告素材などを量産。\nキャラクター・世界観を統一したまま大量制作が可能になる。',C_PURPLE),
    ]
    cw = (SL_W-90)//2
    ch = 218
    for i,(title,desc,col) in enumerate(cases):
        cx = 35+(i%2)*(cw+20)
        cy = 58+(i//2)*(ch+22)
        rect(slide, cx+3, cy+3, cw, ch, fill=RGBColor(0xE4,0xE4,0xF0))
        rect(slide, cx, cy, cw, ch, fill=C_WHITE, lc=C_LINE, lw=1)
        rect(slide, cx, cy, 6, ch, fill=col)
        tb(slide, cx+18, cy+14, cw-28, 42, title, 13, bold=True, color=C_TEXT)
        hline(slide, cx+18, cy+58, cw-28)
        tb(slide, cx+18, cy+66, cw-28, ch-76, desc, 11, color=C_MGRAY, wrap=True)

# ── Slide 10: ROI ────────────────────────────────────────────────
def s10(slide):
    clear_shapes(slide)
    rect(slide, 0, 0, SL_W, SL_H, fill=C_BG)
    hdr(slide, 'ROI', '導入で得られる効果 — 時間・コスト・品質の三拍子')
    ftr(slide)
    metrics = [('80%','時間削減','定型作業の最大80%\n削減を実現',C_ORANGE),
               ('数百万','コスト削減','外注費・人件費の\n年間削減が可能',C_BLUE),
               ('ゼロ','手作業ミス','24時間365日稼働\nミスなし自動実行',C_GREEN)]
    bw, bh, gap = 370, 320, 35
    total = 3*bw+2*gap
    sx = (SL_W-total)//2
    sy = 68
    for i,(num,lbl,desc,col) in enumerate(metrics):
        bx = sx+i*(bw+gap)
        rect(slide, bx+4, sy+4, bw, bh, fill=RGBColor(0xE0,0xE0,0xEE))
        rect(slide, bx, sy, bw, bh, fill=C_WHITE, lc=C_LINE, lw=1)
        rect(slide, bx, sy, bw, 8, fill=col)
        tb(slide, bx+10, sy+18, bw-20, 115, num, 72,
           bold=True, color=col, align=PP_ALIGN.CENTER)
        hline(slide, bx+30, sy+145, bw-60, c=col)
        tb(slide, bx+10, sy+155, bw-20, 38, lbl, 20,
           bold=True, color=C_TEXT, align=PP_ALIGN.CENTER)
        tb(slide, bx+10, sy+200, bw-20, 108, desc, 13,
           color=C_MGRAY, align=PP_ALIGN.CENTER, wrap=True)
    rect(slide, 35, SL_H-72, SL_W-70, 44, fill=C_LGRAY, lc=C_LINE, lw=1)
    tb(slide, 50, SL_H-66, SL_W-100, 18, '実際の業務変革イメージ', 10, bold=True)
    tb(slide, 50, SL_H-50, SL_W-100, 22,
       'メール対応: Before 300分/日 → After 監視だけ  ｜  報告書: Before 2〜3時間/件 → After 30秒で完成  ｜  集計: Before 2〜4時間/週 → After ボタン1つ',
       10, color=C_MGRAY)

# ── Slide 11: PRICING ────────────────────────────────────────────
def s11(slide):
    clear_shapes(slide)
    rect(slide, 0, 0, SL_W, SL_H, fill=C_BG)
    hdr(slide, 'PRICING', '導入プランと料金 — 3つのステップで選べる')
    ftr(slide)
    # プランA
    aw, ah, ax, ay = 295, 430, 30, 78
    rect(slide, ax+3, ay+3, aw, ah, fill=RGBColor(0xE4,0xE4,0xF0))
    rect(slide, ax, ay, aw, ah, fill=C_WHITE, lc=C_LINE, lw=1)
    rect(slide, ax, ay, aw, 6, fill=C_BLUE)
    tb(slide, ax+14, ay+14, aw-28, 30, 'プランA', 17, bold=True)
    tb(slide, ax+14, ay+46, aw-28, 22, 'まず試したい方', 11, color=C_MGRAY)
    hline(slide, ax+14, ay+70, aw-28)
    tb(slide, ax+14, ay+80, aw-28, 55, '¥100,000', 32, bold=True)
    tb(slide, ax+14, ay+133, aw-28, 20, '（税別）', 11, color=C_MGRAY)
    for j,it in enumerate(['Claude Code 環境構築','初期設定・動作確認','基本操作レクチャー','操作マニュアル提供']):
        tb(slide, ax+18, ay+162+j*48, aw-36, 40, '• '+it, 12)
    # プランB（目立たせ）
    bw, bh, bx, by = 338, 520, 358, 38
    rect(slide, bx+6, by+6, bw, bh, fill=RGBColor(0xCC,0xCC,0xDD))
    rect(slide, bx, by, bw, bh, fill=C_WHITE, lc=C_ORANGE, lw=3)
    rect(slide, bx, by, bw, 8, fill=C_ORANGE)
    bw2 = 160
    rect(slide, bx+(bw-bw2)//2, by-22, bw2, 32, fill=C_ORANGE)
    tb(slide, bx+(bw-bw2)//2+5, by-18, bw2-10, 26, '★ おすすめ', 13,
       bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
    tb(slide, bx+14, by+18, bw-28, 32, 'プランB', 20, bold=True)
    tb(slide, bx+14, by+52, bw-28, 22, 'しっかり使いこなしたい方', 12, color=C_MGRAY)
    hline(slide, bx+14, by+78, bw-28, c=C_ORANGE)
    tb(slide, bx+14, by+88, bw-28, 65, '¥200,000', 38, bold=True, color=C_ORANGE)
    tb(slide, bx+14, by+150, bw-28, 22, '（税別）', 12, color=C_MGRAY)
    for j,it in enumerate(['プランAの全内容','オンライン相談 3回（2時間×3回）','業務への具体的な適用サポート']):
        tb(slide, bx+18, by+185+j*56, bw-36, 48, '• '+it, 13, bold=(j==0))
    # プランC
    cw, ch, cx2, cy2 = 295, 430, 720, 78
    rect(slide, cx2+3, cy2+3, cw, ch, fill=RGBColor(0xE4,0xE4,0xF0))
    rect(slide, cx2, cy2, cw, ch, fill=C_WHITE, lc=C_LINE, lw=1)
    rect(slide, cx2, cy2, cw, 6, fill=C_GREEN)
    tb(slide, cx2+14, cy2+14, cw-28, 30, 'プランC', 17, bold=True)
    tb(slide, cx2+14, cy2+46, cw-28, 22, 'すぐに成果を出したい方', 11, color=C_MGRAY)
    hline(slide, cx2+14, cy2+70, cw-28)
    tb(slide, cx2+14, cy2+80, cw-28, 55, '¥500,000', 32, bold=True)
    tb(slide, cx2+14, cy2+133, cw-28, 20, '（税別）', 11, color=C_MGRAY)
    for j,it in enumerate(['プランBの全内容','簡易プロジェクト 2項目','完成品として納品','業務に合わせた自動化ツール構築']):
        tb(slide, cx2+18, cy2+162+j*48, cw-36, 40, '• '+it, 12)
    tb(slide, 35, SL_H-52, SL_W-70, 18,
       '※ 消費税は別途申し受けます  ｜  株式会社ラフへの直接ご発注の場合の料金',
       10, color=C_MGRAY)

# ── Slide 12: CTA ────────────────────────────────────────────────
def s12(slide):
    clear_shapes(slide)
    rect(slide, 0, 0, SL_W, SL_H, fill=C_DARK)
    rect(slide, 0, 0, 6, SL_H, fill=C_ORANGE)
    for gx in range(560, SL_W, 55):
        rect(slide, gx, 0, 1, SL_H, fill=RGBColor(0x28,0x28,0x40))
    tb(slide, 40, 48, SL_W-80, 58, 'まずは無料相談', 50,
       bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
    tb(slide, 40, 108, SL_W-80, 28,
       '御社の課題をヒアリングして最適なプランをご提案します',
       15, color=C_ORANGE, align=PP_ALIGN.CENTER)
    rect(slide, 200, 145, SL_W-400, 1, fill=RGBColor(0x44,0x44,0x66))
    steps = [('01','お問い合わせ','下記連絡先からご連絡ください'),
             ('02','無料ヒアリング\n（60分）','業務フローをお伺いし\n自動化箇所を洗い出します'),
             ('03','プランご提案','最適プランと投資対効果を\n明確にご提示'),
             ('04','契約・着手','最短1週間で\n環境構築・初期設定を完了')]
    bw, bh, gap = 270, 185, 24
    total = 4*bw+3*gap
    sx = (SL_W-total)//2
    sy = 160
    for i,(num,title,desc) in enumerate(steps):
        bx = sx+i*(bw+gap)
        rect(slide, bx, sy, bw, bh, fill=RGBColor(0x22,0x22,0x38),
             lc=RGBColor(0x44,0x44,0x66), lw=1)
        tb(slide, bx+12, sy+12, bw-24, 30, num, 20, bold=True, color=C_ORANGE)
        tb(slide, bx+12, sy+44, bw-24, 45, title, 14, bold=True, color=C_WHITE)
        hline(slide, bx+12, sy+92, bw-24, c=RGBColor(0x44,0x44,0x66))
        tb(slide, bx+12, sy+100, bw-24, 78, desc, 11, color=RGBColor(0xAA,0xAA,0xBB), wrap=True)
        if i < 3:
            tb(slide, bx+bw+6, sy+bh//2-14, gap-10, 28, '▶', 13,
               color=C_ORANGE, align=PP_ALIGN.CENTER)
    rect(slide, 35, 368, SL_W-70, 88, fill=RGBColor(0x1A,0x1A,0x30),
         lc=C_ORANGE, lw=1)
    tb(slide, 55, 380, 380, 28, '株式会社ラフ', 16, bold=True, color=C_WHITE)
    tb(slide, 55, 408, 380, 22, '代表取締役  作山 哲', 12, color=RGBColor(0xAA,0xAA,0xBB))
    tb(slide, 55, 428, 380, 22, '所在地: 岐阜市六条北3丁目19-9', 11, color=RGBColor(0xAA,0xAA,0xBB))
    tb(slide, 490, 380, SL_W-540, 70,
       'mail: sakuyama40@gmail.com\nまずはお気軽にご連絡ください',
       13, color=C_ORANGE)

# ── メイン ───────────────────────────────────────────────────────
SRC = r'C:\Users\sakuy\OneDrive\Desktop\Claude_Code_提案書_岡田社長向け.pptx'
DST = r'C:\Users\sakuy\OneDrive\Desktop\Claude_Code_提案書_岡田社長向け_v2.pptx'
shutil.copy2(SRC, DST)
prs = Presentation(DST)
slides = list(prs.slides)
for i, fn in enumerate([s1,s2,s3,s4,s5,s6,s7,s8,s9,s10,s11,s12]):
    print(f'Slide {i+1}...')
    fn(slides[i])
prs.save(DST)
print('Done:', DST)
