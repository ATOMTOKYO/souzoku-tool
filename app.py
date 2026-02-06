"""
相続手続き書類自動作成SaaS MVP
================================
Streamlit + ReportLab + python-docx による相続関連書類の自動生成アプリ

実行方法:
    pip install -r requirements.txt
    streamlit run app.py
"""

import io
import os
import datetime
from dataclasses import dataclass, field

import streamlit as st
import pandas as pd

from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfbase.cidfonts import UnicodeCIDFont

from docx import Document
from docx.shared import Pt, Mm
from docx.enum.text import WD_ALIGN_PARAGRAPH


# ============================================================
# 日本語フォント設定
# ============================================================

# ReportLab用: フォント検索パスのリスト（優先順）
_FONT_SEARCH_PATHS = [
    "/usr/share/fonts/opentype/ipafont-gothic/ipag.ttf",        # IPAゴシック
    "/usr/share/fonts/opentype/ipafont-gothic/ipagp.ttf",       # IPAゴシック(P)
    "/usr/share/fonts/truetype/fonts-japanese-gothic.ttf",      # Debian系
    "/usr/share/fonts/truetype/ipag.ttf",
    "/usr/share/fonts/google-noto-cjk/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    "C:/Windows/Fonts/msgothic.ttc",                            # Windows
    "/System/Library/Fonts/ヒラギノ角ゴシック W3.ttc",           # macOS
    "/Library/Fonts/Arial Unicode.ttf",                         # macOS
]

JAPANESE_FONT_NAME = None
JAPANESE_FONT_PATH = None

def _register_japanese_font():
    """日本語フォントを探索して ReportLab に登録する"""
    global JAPANESE_FONT_NAME, JAPANESE_FONT_PATH
    for path in _FONT_SEARCH_PATHS:
        if os.path.exists(path):
            try:
                font_name = "JapaneseFont"
                pdfmetrics.registerFont(TTFont(font_name, path))
                JAPANESE_FONT_NAME = font_name
                JAPANESE_FONT_PATH = path
                return True
            except Exception:
                continue
    # フォールバック: CIDフォント (内蔵)
    try:
        pdfmetrics.registerFont(UnicodeCIDFont("HeiseiKakuGo-W5"))
        JAPANESE_FONT_NAME = "HeiseiKakuGo-W5"
        return True
    except Exception:
        pass
    return False

_HAS_JP_FONT = _register_japanese_font()


def _pdf_font(size=10):
    """PDF描画用フォント名を返す"""
    return JAPANESE_FONT_NAME if JAPANESE_FONT_NAME else "Helvetica"


# ============================================================
# データクラス
# ============================================================

@dataclass
class Decedent:
    """被相続人（故人）"""
    name: str = ""
    birth_date: datetime.date = datetime.date(1940, 1, 1)
    death_date: datetime.date = datetime.date(2024, 1, 1)
    last_address: str = ""
    domicile: str = ""  # 本籍地


@dataclass
class Representative:
    """請求者（代表相続人）"""
    name: str = ""
    address: str = ""
    relationship: str = ""


@dataclass
class Heir:
    """相続人"""
    name: str = ""
    relationship: str = ""
    birth_date: datetime.date = datetime.date(1970, 1, 1)


@dataclass
class BankAccount:
    """銀行口座情報"""
    bank_name: str = ""
    branch_name: str = ""
    account_type: str = "普通"
    account_number: str = ""


# ============================================================
# 書類生成: 遺産分割協議書 (Word)
# ============================================================

def generate_isan_bunkatsu(
    decedent: Decedent,
    representative: Representative,
    heirs: list[Heir],
    bank: BankAccount,
) -> io.BytesIO:
    """遺産分割協議書をWordファイルとして生成する"""
    doc = Document()

    # ページ設定 (A4)
    section = doc.sections[0]
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.top_margin = Mm(25)
    section.bottom_margin = Mm(25)
    section.left_margin = Mm(25)
    section.right_margin = Mm(25)

    # タイトル
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run("遺産分割協議書")
    run.bold = True
    run.font.size = Pt(18)

    doc.add_paragraph("")  # 空行

    # 前文
    birth_str = decedent.birth_date.strftime("%Y年%m月%d日")
    death_str = decedent.death_date.strftime("%Y年%m月%d日")

    preamble = (
        f"被相続人 {decedent.name}（{birth_str}生）は、"
        f"{death_str}に死亡した。"
        f"被相続人の最後の住所は{decedent.last_address}、"
        f"本籍地は{decedent.domicile}である。\n\n"
        f"被相続人の遺産について、共同相続人全員で協議を行った結果、"
        f"次のとおり遺産を分割することに合意した。"
    )
    p = doc.add_paragraph(preamble)
    p.paragraph_format.line_spacing = Pt(22)
    for run in p.runs:
        run.font.size = Pt(11)

    doc.add_paragraph("")

    # 第1条
    article1_title = doc.add_paragraph()
    run = article1_title.add_run("第１条（預貯金の相続）")
    run.bold = True
    run.font.size = Pt(12)

    article1_body = (
        f"相続人 {representative.name}（続柄：{representative.relationship}）は、"
        f"以下の預貯金を相続する。\n\n"
        f"　　金融機関名：{bank.bank_name}\n"
        f"　　支店名　　：{bank.branch_name}\n"
        f"　　口座種別　：{bank.account_type}\n"
        f"　　口座番号　：{bank.account_number}\n\n"
        f"上記口座に属する預貯金の全額を、{representative.name} が取得する。"
    )
    p = doc.add_paragraph(article1_body)
    p.paragraph_format.line_spacing = Pt(22)
    for run in p.runs:
        run.font.size = Pt(11)

    doc.add_paragraph("")

    # 第2条
    article2_title = doc.add_paragraph()
    run = article2_title.add_run("第２条（その他の財産）")
    run.bold = True
    run.font.size = Pt(12)

    article2_body = (
        "本協議書に記載のない遺産および後日判明した遺産については、"
        f"相続人 {representative.name} がすべて取得する。"
    )
    p = doc.add_paragraph(article2_body)
    p.paragraph_format.line_spacing = Pt(22)
    for run in p.runs:
        run.font.size = Pt(11)

    doc.add_paragraph("")

    # 合意文
    agree_text = (
        "以上のとおり、相続人全員による遺産分割の協議が成立したので、"
        "これを証するため本協議書を作成し、各相続人が署名捺印する。"
    )
    p = doc.add_paragraph(agree_text)
    p.paragraph_format.line_spacing = Pt(22)
    for run in p.runs:
        run.font.size = Pt(11)

    doc.add_paragraph("")

    # 日付
    today = datetime.date.today()
    date_p = doc.add_paragraph()
    date_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = date_p.add_run(today.strftime("%Y年%m月%d日"))
    run.font.size = Pt(11)

    doc.add_paragraph("")

    # 署名欄: 代表相続人
    sig = doc.add_paragraph()
    sig_text = (
        f"相続人（{representative.relationship}）\n"
        f"住所：{representative.address}\n"
        f"氏名：{representative.name}　　　　　　　印"
    )
    run = sig.add_run(sig_text)
    run.font.size = Pt(11)
    sig.paragraph_format.line_spacing = Pt(22)

    doc.add_paragraph("")

    # 署名欄: その他の相続人
    for heir in heirs:
        sig = doc.add_paragraph()
        sig_text = (
            f"相続人（{heir.relationship}）\n"
            f"住所：\n"
            f"氏名：{heir.name}　　　　　　　印"
        )
        run = sig.add_run(sig_text)
        run.font.size = Pt(11)
        sig.paragraph_format.line_spacing = Pt(22)
        doc.add_paragraph("")

    # BytesIOに出力
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf


# ============================================================
# 書類生成: 汎用委任状 (PDF)
# ============================================================

def generate_inin_jo(
    decedent: Decedent,
    representative: Representative,
    heirs: list[Heir],
) -> io.BytesIO:
    """汎用委任状をPDFとして生成する"""
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=A4)
    width, height = A4
    font = _pdf_font()

    def draw_text(x, y, text, size=11):
        c.setFont(font, size)
        c.drawString(x, y, text)

    def draw_centered(y, text, size=11):
        c.setFont(font, size)
        c.drawCentredString(width / 2, y, text)

    # タイトル
    draw_centered(height - 50 * mm, "委　任　状", size=22)

    y = height - 80 * mm

    # 委任者情報（代表相続人が受任者、各相続人が委任者）
    draw_text(25 * mm, y, "私（委任者）は、下記の者を代理人と定め、以下の権限を委任します。", 11)
    y -= 20 * mm

    # 受任者
    draw_text(25 * mm, y, "【受任者（代理人）】", 12)
    y -= 10 * mm
    draw_text(35 * mm, y, f"住　所：{representative.address}", 11)
    y -= 8 * mm
    draw_text(35 * mm, y, f"氏　名：{representative.name}", 11)
    y -= 8 * mm
    draw_text(35 * mm, y, f"続　柄：被相続人の{representative.relationship}", 11)
    y -= 15 * mm

    # 委任事項
    draw_text(25 * mm, y, "【委任事項】", 12)
    y -= 10 * mm
    items = [
        f"１．被相続人 {decedent.name} の相続に関する一切の手続き",
        "２．金融機関における預貯金の解約・払戻し手続き",
        "３．不動産の相続登記に関する手続き",
        "４．上記に付随する一切の行為",
    ]
    for item in items:
        draw_text(35 * mm, y, item, 11)
        y -= 8 * mm

    y -= 10 * mm

    # 被相続人情報
    death_str = decedent.death_date.strftime("%Y年%m月%d日")
    draw_text(25 * mm, y, "【被相続人】", 12)
    y -= 10 * mm
    draw_text(35 * mm, y, f"氏　名：{decedent.name}", 11)
    y -= 8 * mm
    draw_text(35 * mm, y, f"死亡日：{death_str}", 11)
    y -= 8 * mm
    draw_text(35 * mm, y, f"最後の住所：{decedent.last_address}", 11)
    y -= 20 * mm

    # 日付
    today = datetime.date.today().strftime("%Y年%m月%d日")
    draw_text(25 * mm, y, f"作成日：{today}", 11)
    y -= 20 * mm

    # 委任者署名欄
    draw_text(25 * mm, y, "【委任者】", 12)
    y -= 12 * mm

    # 代表相続人も委任者に含める場合あり→各相続人の署名欄
    all_signers = heirs if heirs else []
    for heir in all_signers:
        draw_text(35 * mm, y, f"氏　名：{heir.name}（{heir.relationship}）", 11)
        y -= 7 * mm
        draw_text(35 * mm, y, "住　所：", 11)
        y -= 7 * mm
        # 署名捺印欄の線
        c.line(100 * mm, y + 2 * mm, 180 * mm, y + 2 * mm)
        draw_text(140 * mm, y, "印", 11)
        y -= 15 * mm

        if y < 40 * mm:
            c.showPage()
            y = height - 30 * mm

    # ページ下部に注記
    c.setFont(font, 8)
    c.drawCentredString(width / 2, 15 * mm, "※本書は相続手続き支援ツールにより作成されました。法的助言を提供するものではありません。")

    c.save()
    buf.seek(0)
    return buf


# ============================================================
# 書類生成: 法定相続情報一覧図 (PDF)
# ============================================================

def generate_souzoku_ichiran(
    decedent: Decedent,
    representative: Representative,
    heirs: list[Heir],
) -> io.BytesIO:
    """法定相続情報一覧図をPDFとして生成する"""
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=A4)
    width, height = A4
    font = _pdf_font()

    def draw_text(x, y, text, size=11):
        c.setFont(font, size)
        c.drawString(x, y, text)

    def draw_centered(y, text, size=11):
        c.setFont(font, size)
        c.drawCentredString(width / 2, y, text)

    # タイトル
    draw_centered(height - 35 * mm, "法定相続情報一覧図", size=18)

    y = height - 55 * mm

    # 被相続人情報
    birth_str = decedent.birth_date.strftime("%Y年%m月%d日")
    death_str = decedent.death_date.strftime("%Y年%m月%d日")

    draw_text(25 * mm, y, "被相続人の表示", 13)
    c.setLineWidth(0.5)
    c.line(25 * mm, y - 2 * mm, 80 * mm, y - 2 * mm)
    y -= 12 * mm

    info_lines = [
        f"最後の住所　：{decedent.last_address}",
        f"最後の本籍　：{decedent.domicile}",
        f"氏　　　名　：{decedent.name}",
        f"生 年 月 日 ：{birth_str}",
        f"死 亡 日　　：{death_str}",
    ]
    for line in info_lines:
        draw_text(30 * mm, y, line, 11)
        y -= 8 * mm

    y -= 10 * mm

    # ── ツリー図 ──
    # 被相続人ボックス
    box_w = 60 * mm
    box_h = 18 * mm
    cx = width / 2  # 中央X

    decedent_box_y = y
    # ボックス描画
    c.setLineWidth(1.5)
    c.rect(cx - box_w / 2, decedent_box_y - box_h, box_w, box_h)
    c.setFont(font, 9)
    c.drawCentredString(cx, decedent_box_y - 7 * mm, f"【被相続人】 {decedent.name}")
    c.drawCentredString(cx, decedent_box_y - 13 * mm, f"{birth_str} ～ {death_str}")

    y = decedent_box_y - box_h

    # 縦線
    line_start_y = y
    line_end_y = y - 15 * mm
    c.setLineWidth(1)
    c.line(cx, line_start_y, cx, line_end_y)

    y = line_end_y

    # 横線（相続人分岐）
    all_heirs_data = []
    # 代表相続人
    all_heirs_data.append({
        "name": representative.name,
        "relationship": representative.relationship,
        "note": "（代表）",
    })
    for heir in heirs:
        all_heirs_data.append({
            "name": heir.name,
            "relationship": heir.relationship,
            "note": "",
        })

    n = len(all_heirs_data)
    if n == 0:
        # 相続人がいない場合
        draw_centered(y - 10 * mm, "（相続人の登録がありません）", 11)
    elif n == 1:
        # 1人の場合は直線
        heir_box_y = y - 5 * mm
        c.setLineWidth(1)
        c.rect(cx - box_w / 2, heir_box_y - box_h, box_w, box_h)
        h = all_heirs_data[0]
        c.setFont(font, 9)
        c.drawCentredString(cx, heir_box_y - 7 * mm, f"【{h['relationship']}】 {h['name']} {h['note']}")
    else:
        # 複数人: 横に分岐
        total_width = min(170 * mm, n * 55 * mm)
        start_x = cx - total_width / 2
        gap = total_width / (n - 1) if n > 1 else 0

        # 横線
        c.line(start_x, y, start_x + total_width, y)

        heir_box_w = 50 * mm
        heir_box_h = 18 * mm
        for i, h in enumerate(all_heirs_data):
            hx = start_x + i * gap
            # 縦線
            c.line(hx, y, hx, y - 10 * mm)
            # ボックス
            c.rect(hx - heir_box_w / 2, y - 10 * mm - heir_box_h, heir_box_w, heir_box_h)
            c.setFont(font, 8)
            c.drawCentredString(hx, y - 10 * mm - 7 * mm, f"【{h['relationship']}】{h['note']}")
            c.drawCentredString(hx, y - 10 * mm - 13 * mm, h["name"])

    # 作成日・申出人
    bottom_y = 55 * mm
    today = datetime.date.today().strftime("%Y年%m月%d日")
    draw_text(25 * mm, bottom_y, f"作成日：{today}", 10)
    bottom_y -= 10 * mm
    draw_text(25 * mm, bottom_y, f"申出人：{representative.name}（{representative.relationship}）", 10)
    bottom_y -= 8 * mm
    draw_text(25 * mm, bottom_y, f"住　所：{representative.address}", 10)

    # フッター注記
    c.setFont(font, 8)
    c.drawCentredString(width / 2, 15 * mm, "※本書は相続手続き支援ツールにより作成されました。法定相続情報一覧図として")
    c.drawCentredString(width / 2, 10 * mm, "　法務局への申出を行う際は、別途正式な書式でご提出ください。")

    c.save()
    buf.seek(0)
    return buf


# ============================================================
# Streamlit UI
# ============================================================

def main():
    st.set_page_config(
        page_title="相続手続き書類作成ツール",
        page_icon="📄",
        layout="wide",
    )

    st.title("📄 相続手続き書類 自動作成ツール")
    st.caption("必要な情報を入力するだけで、遺産分割協議書・委任状・法定相続情報一覧図を自動生成します。")

    if not _HAS_JP_FONT:
        st.warning(
            "⚠️ 日本語フォントが見つかりませんでした。PDF内の日本語が正しく表示されない可能性があります。\n\n"
            "IPAexゴシック等の日本語TTFフォントをインストールしてください。"
        )

    # ─── サイドバー: 入力フォーム ───
    with st.sidebar:
        st.header("📝 情報入力")

        # --- 被相続人 ---
        st.subheader("① 被相続人（故人）")
        dec_name = st.text_input("氏名", value="山田 太郎", key="dec_name")
        dec_birth = st.date_input("生年月日", value=datetime.date(1945, 3, 15), key="dec_birth",
                                  min_value=datetime.date(1900, 1, 1))
        dec_death = st.date_input("死亡日", value=datetime.date(2024, 6, 1), key="dec_death")
        dec_addr = st.text_input("最後の住所", value="東京都新宿区西新宿1-1-1", key="dec_addr")
        dec_domicile = st.text_input("本籍地", value="東京都新宿区西新宿1-1-1", key="dec_domicile")

        st.divider()

        # --- 請求者 ---
        st.subheader("② 請求者（代表相続人）")
        rep_name = st.text_input("氏名", value="山田 一郎", key="rep_name")
        rep_addr = st.text_input("住所", value="東京都渋谷区恵比寿2-2-2", key="rep_addr")
        rep_rel = st.selectbox("続柄", ["長男", "長女", "次男", "次女", "配偶者", "その他"], key="rep_rel")

        st.divider()

        # --- 相続人リスト ---
        st.subheader("③ その他の相続人")
        if "heirs" not in st.session_state:
            st.session_state.heirs = []

        def add_heir():
            st.session_state.heirs.append({"name": "", "relationship": "長女", "birth_date": datetime.date(1975, 1, 1)})

        def remove_heir(idx):
            st.session_state.heirs.pop(idx)

        st.button("＋ 相続人を追加", on_click=add_heir, use_container_width=True)

        for i, heir_data in enumerate(st.session_state.heirs):
            with st.expander(f"相続人 {i + 1}", expanded=True):
                heir_data["name"] = st.text_input("氏名", value=heir_data["name"], key=f"heir_name_{i}")
                heir_data["relationship"] = st.selectbox(
                    "続柄",
                    ["長男", "長女", "次男", "次女", "配偶者", "その他"],
                    index=["長男", "長女", "次男", "次女", "配偶者", "その他"].index(heir_data["relationship"]),
                    key=f"heir_rel_{i}",
                )
                heir_data["birth_date"] = st.date_input(
                    "生年月日", value=heir_data["birth_date"], key=f"heir_birth_{i}",
                    min_value=datetime.date(1900, 1, 1),
                )
                st.button(f"🗑 削除", key=f"heir_del_{i}", on_click=remove_heir, args=(i,))

        st.divider()

        # --- 財産情報 ---
        st.subheader("④ 銀行口座情報")
        bank_name = st.text_input("金融機関名", value="三菱UFJ銀行", key="bank_name")
        branch_name = st.text_input("支店名", value="新宿支店", key="branch_name")
        account_type = st.selectbox("口座種別", ["普通", "当座", "定期"], key="account_type")
        account_number = st.text_input("口座番号", value="1234567", key="account_number")

    # ─── データ構築 ───
    decedent = Decedent(
        name=dec_name,
        birth_date=dec_birth,
        death_date=dec_death,
        last_address=dec_addr,
        domicile=dec_domicile,
    )
    representative = Representative(
        name=rep_name,
        address=rep_addr,
        relationship=rep_rel,
    )
    heirs_list = [
        Heir(name=h["name"], relationship=h["relationship"], birth_date=h["birth_date"])
        for h in st.session_state.get("heirs", [])
    ]
    bank = BankAccount(
        bank_name=bank_name,
        branch_name=branch_name,
        account_type=account_type,
        account_number=account_number,
    )

    # ─── メインエリア: プレビュー & ダウンロード ───
    st.header("📋 入力内容の確認")

    col1, col2 = st.columns(2)
    with col1:
        st.markdown("**被相続人**")
        st.text(f"氏名: {decedent.name}")
        st.text(f"生年月日: {decedent.birth_date}")
        st.text(f"死亡日: {decedent.death_date}")
        st.text(f"住所: {decedent.last_address}")
        st.text(f"本籍: {decedent.domicile}")

    with col2:
        st.markdown("**代表相続人**")
        st.text(f"氏名: {representative.name}")
        st.text(f"住所: {representative.address}")
        st.text(f"続柄: {representative.relationship}")

    if heirs_list:
        st.markdown("**その他の相続人**")
        df = pd.DataFrame([
            {"氏名": h.name, "続柄": h.relationship, "生年月日": str(h.birth_date)}
            for h in heirs_list
        ])
        st.dataframe(df, use_container_width=True, hide_index=True)

    st.markdown("**銀行口座情報**")
    st.text(f"{bank.bank_name} {bank.branch_name} {bank.account_type} {bank.account_number}")

    st.divider()

    # ─── 書類生成セクション ───
    st.header("📥 書類の生成とダウンロード")

    # バリデーション
    missing = []
    if not decedent.name.strip():
        missing.append("被相続人の氏名")
    if not representative.name.strip():
        missing.append("代表相続人の氏名")
    if not bank.bank_name.strip():
        missing.append("金融機関名")

    if missing:
        st.warning(f"以下の必須項目が未入力です: {', '.join(missing)}")

    col_a, col_b, col_c = st.columns(3)

    with col_a:
        st.subheader("1️⃣ 遺産分割協議書")
        st.caption("Word形式（.docx）で出力。後から編集可能です。")
        if st.button("📝 遺産分割協議書を生成", use_container_width=True, disabled=bool(missing)):
            with st.spinner("生成中..."):
                docx_buf = generate_isan_bunkatsu(decedent, representative, heirs_list, bank)
                st.session_state["docx_buf"] = docx_buf
                st.success("生成完了！")

        if "docx_buf" in st.session_state:
            st.download_button(
                label="⬇ ダウンロード (.docx)",
                data=st.session_state["docx_buf"],
                file_name="遺産分割協議書.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True,
            )

    with col_b:
        st.subheader("2️⃣ 汎用委任状")
        st.caption("PDF形式で出力。銀行・役所提出用。")
        if st.button("📝 委任状を生成", use_container_width=True, disabled=bool(missing)):
            with st.spinner("生成中..."):
                pdf_inin = generate_inin_jo(decedent, representative, heirs_list)
                st.session_state["pdf_inin"] = pdf_inin
                st.success("生成完了！")

        if "pdf_inin" in st.session_state:
            st.download_button(
                label="⬇ ダウンロード (.pdf)",
                data=st.session_state["pdf_inin"],
                file_name="委任状.pdf",
                mime="application/pdf",
                use_container_width=True,
            )

    with col_c:
        st.subheader("3️⃣ 法定相続情報一覧図")
        st.caption("PDF形式で出力。戸籍謄本の代わりに利用可。")
        if st.button("📝 一覧図を生成", use_container_width=True, disabled=bool(missing)):
            with st.spinner("生成中..."):
                pdf_ichiran = generate_souzoku_ichiran(decedent, representative, heirs_list)
                st.session_state["pdf_ichiran"] = pdf_ichiran
                st.success("生成完了！")

        if "pdf_ichiran" in st.session_state:
            st.download_button(
                label="⬇ ダウンロード (.pdf)",
                data=st.session_state["pdf_ichiran"],
                file_name="法定相続情報一覧図.pdf",
                mime="application/pdf",
                use_container_width=True,
            )

    # 一括生成
    st.divider()
    if st.button("🚀 全書類を一括生成", type="primary", use_container_width=True, disabled=bool(missing)):
        with st.spinner("全書類を生成しています..."):
            st.session_state["docx_buf"] = generate_isan_bunkatsu(decedent, representative, heirs_list, bank)
            st.session_state["pdf_inin"] = generate_inin_jo(decedent, representative, heirs_list)
            st.session_state["pdf_ichiran"] = generate_souzoku_ichiran(decedent, representative, heirs_list)
        st.success("✅ 全書類の生成が完了しました。上のダウンロードボタンからダウンロードしてください。")
        st.rerun()

    # ─── フッター ───
    st.divider()
    st.markdown(
        """
        <div style="text-align: center; color: #888; font-size: 0.85em; padding: 16px 0;">
            ※本ツールは相続手続き書類の作成支援を行うものであり、法的なアドバイスを提供するものではありません。<br>
            実際の手続きにあたっては、弁護士・司法書士等の専門家にご相談ください。<br><br>
            相続手続き書類自動作成ツール MVP v1.0
        </div>
        """,
        unsafe_allow_html=True,
    )


if __name__ == "__main__":
    main()
