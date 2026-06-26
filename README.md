# Claude Code 提案書 PPTX リデザインプロジェクト

**作成者**: 作山 哲（株式会社ラフ）  
**作成日**: 2026-06-26  
**目的**: 岡田社長向けプレゼン資料（2026-07-01）のブラッシュアップ

---

## 成果物

| ファイル | 場所 |
|---|---|
| 完成PPTX | `C:\Users\sakuy\OneDrive\Desktop\claude code新規提案PJ\Claude_Code_提案書_岡田社長向け_v2.pptx` |

---

## デザインコンセプト

**Apple × McKinsey × Notion スタイル**

| 要素 | 仕様 |
|---|---|
| 背景 | 白（#FFFFFF） |
| メインテキスト | #222222 |
| アクセント | Claudeオレンジ（#F06A20） |
| 補助背景 | #F5F7FA |
| フォント | BIZ UDPGothic |

---

## スライド構成（12枚）

| # | スライド名 | 内容 | 修正内容 |
|---|---|---|---|
| 1 | タイトル | 業務自動化革命 | ダーク背景＋グリッド線画、62ptタイトル |
| 2 | ENVIRONMENT | 5環境ネットワーク図 | Claude Codeを中心に4ツールをL字線で接続 |
| 3 | STRUCTURE | AI組織図 | あなた→COO→4チームのカード組織図（下半分修正済）|
| 4 | HOW IT WORKS | COOへの指示フロー | 4ステップカード＋3特徴ボックス（下半分修正済）|
| 5 | SOLUTION | Claude Code司令塔 | 2×2カードグリッド |
| 6 | WORKFLOW | 自動化サイクル | 3ステップ大カード＋詳細説明（下半分修正済）|
| 7 | TRANSFORMATION | Before/After | 左赤パネル→矢印→右緑パネル |
| 8 | USE CASES 1/2 | 業務自動化6事例 | 2×3カードグリッド |
| 9 | USE CASES 2/2 | 業務自動化4事例 | 2×2カードグリッド |
| 10 | ROI | 効果指標 | 80pt巨大数字＋事例ボックス（下半分修正済）|
| 11 | PRICING | 料金プラン | Bプランだけ高く・目立たせ |
| 12 | CTA | 無料相談 | ダーク背景＋4ステップ＋連絡先 |

---

## スクリプト説明

### `scripts/redesign_all.py`
全12スライドを一括リデザインするメインスクリプト。  
元PPTX（`Claude_Code_提案書_岡田社長向け.pptx`）をベースに全スライドを上書き生成。

### `scripts/fix_slide3.py`
スライド3（STRUCTURE）の単体修正スクリプト。  
組織図が上半分に偏っていたため、全体に広げて再配置。

### `scripts/fix_slides_4_6_10.py`
スライド4・6・10の単体修正スクリプト。  
各スライドの下半分が空白だったため、カードを拡大して余白を解消。

---

## 使い方（再生成方法）

```bash
# 全面リデザイン（初回）
python scripts/redesign_all.py

# スライド3のみ修正
python scripts/fix_slide3.py

# スライド4・6・10のみ修正
python scripts/fix_slides_4_6_10.py
```

**前提条件**
- Python 3.x
- `pip install python-pptx`
- 元PPTXが `C:\Users\sakuy\OneDrive\Desktop\claude code新規提案PJ\` に存在すること

---

## チームカラー設定

| チーム | カラー | HEX |
|---|---|---|
| Engineering | 青 | #3B82F6 |
| Business | 紫 | #7C3AED |
| Content | 緑 | #10B981 |
| Operations | 黄橙 | #F59E0B |

---

## 今後の改善候補

- [ ] COO名を岡田社長向けに変更（「○○くん」→具体名）
- [ ] スライド2（ENVIRONMENT）に実際のロゴ画像を追加
- [ ] アニメーション（フェードイン）をPowerPoint上で手動追加
- [ ] QRコードをスライド12に追加
