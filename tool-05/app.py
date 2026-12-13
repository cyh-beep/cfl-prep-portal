import html
import io
import re

import pandas as pd
import streamlit as st
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

# ==============================================================================
# 1. 頁面設定與視覺樣式
# ==============================================================================
st.set_page_config(
    page_title="工具 05｜Information Gap 資訊差工作單生成器",
    page_icon="🗣️",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
    .block-container {
        padding-top: 1.5rem;
        padding-bottom: 2.5rem;
    }
    .worksheet-card {
        background-color: #FFFFFF;
        border: 1.5px solid #CBD5E1;
        border-radius: 14px;
        padding: 1.35rem 1.5rem;
        box-shadow: 0 2px 6px rgba(15, 23, 42, 0.04);
        line-height: 2.0;
        color: #1E293B;
    }
    .ws-header-a {
        background: #EFF6FF;
        border-left: 5px solid #2563EB;
        padding: 0.65rem 1rem;
        border-radius: 8px;
        margin-bottom: 1rem;
    }
    .ws-header-b {
        background: #FFF1F2;
        border-left: 5px solid #E11D48;
        padding: 0.65rem 1rem;
        border-radius: 8px;
        margin-bottom: 1rem;
    }
    .known-chip-a {
        background-color: #DBEAFE;
        color: #1E40AF;
        font-weight: 600;
        padding: 1px 7px;
        border-radius: 5px;
        border-bottom: 1.5px solid #3B82F6;
    }
    .known-chip-b {
        background-color: #FFE4E6;
        color: #9F1239;
        font-weight: 600;
        padding: 1px 7px;
        border-radius: 5px;
        border-bottom: 1.5px solid #F43F5E;
    }
    .blank-slot {
        display: inline-block;
        background-color: #F8FAFC;
        color: #64748B;
        border-bottom: 2px dashed #475569;
        padding: 0 10px;
        margin: 0 3px;
        font-weight: 600;
        min-width: 95px;
        text-align: center;
    }
    .vocab-pill {
        display: inline-block;
        background: #F1F5F9;
        border: 1px solid #CBD5E1;
        border-radius: 6px;
        padding: 2px 9px;
        margin: 3px 4px 3px 0;
        font-size: 0.88rem;
        color: #0F172A;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


# ==============================================================================
# 2. 內建《當代中文課程》Information Gap 經典範本庫
# ==============================================================================
PRESETS = {
    "範本 1｜餐廳點菜與結帳（雙人 A/B 互補｜當代一 L5）": {
        "title": "任務一：台灣小吃店點菜與結帳（Information Gap）",
        "mode": "雙人 A/B 互補對話＋任務資訊卡（Pair Work）",
        "level": "當代中文課程第一冊 L5（初級）",
        "language_point": "點菜句型（我要一份…）、詢問口味（辣不辣）、詢問價錢（多少錢）、推薦（你們推薦什麼？）",
        "substitutable_vocab": "牛肉麵、小籠包、酸辣湯、珍珠奶茶、不辣、小辣、一份、一碗、一共",
        "model_dialogue": (
            "服務生：歡迎光臨！請問幾位？\n"
            "客人：兩位。請問你們有什麼特色菜？\n"
            "服務生：我們的牛肉麵非常有名，很好吃。\n"
            "客人：好，我要一碗牛肉麵，不要太辣。請問多少錢？\n"
            "服務生：一碗一百八十塊。"
        ),
        "practice_dialogue": (
            "A（客人）：請問，你們最有名的小吃是什麼？\n"
            "B（店員）：我們的[B: 小籠包 | 招牌菜]跟[B: 珍珠奶茶 | 飲料]非常受歡迎。\n"
            "A（客人）：太好了！我想點[A: 兩份 | 數量]小籠包，還有[A: 一碗酸辣湯 | 湯品]。\n"
            "B（店員）：沒問題。請問酸辣湯要[B: 加辣 | 口味調整]嗎？\n"
            "A（客人）：我怕辣，請幫我做[A: 不辣的 | 辣度需求]。請問這樣一共多少錢？\n"
            "B（店員）：一共是[B: 三百二十塊 | 總金額]，請到櫃台結帳。"
        ),
        "supp_vocab": (
            "特色菜 (tèsècài)｜受歡迎 (shòu huānyíng)｜招牌 (zhāopái)\n"
            "酸辣湯 (suānlàtāng)｜怕辣 (pà là)｜櫃台 (guìtái)｜結帳 (jiézhàng)"
        ),
        "info_rows": [
            {"詢問項目": "招牌推薦菜色", "學生 A 已知資訊": "", "學生 B 已知資訊": "小籠包、珍珠奶茶"},
            {"詢問項目": "客人點的數量與湯品", "學生 A 已知資訊": "兩份小籠包、一碗酸辣湯", "學生 B 已知資訊": ""},
            {"詢問項目": "口味特殊需求", "學生 A 已知資訊": "怕辣（做不辣的）", "學生 B 已知資訊": ""},
            {"詢問項目": "結帳總金額", "學生 A 已知資訊": "", "學生 B 已知資訊": "一共 320 塊"},
        ],
    },
    "範本 2｜週末出遊交通與問路（雙人 A/B 互補｜當代一 L8）": {
        "title": "任務二：週末台南小旅行交通規劃（Information Gap）",
        "mode": "雙人 A/B 互補對話＋任務資訊卡（Pair Work）",
        "level": "當代中文課程第一冊 L8（初級）",
        "language_point": "交通方式（坐高鐵／搭公車）、詢問時間（要坐多久？）、距離表達（離…遠不遠）",
        "substitutable_vocab": "高鐵、火車、計程車、公車、走路、從…到…、分鐘、小時、左轉、右轉",
        "model_dialogue": (
            "甲：你週末打算怎麼去台中？\n"
            "乙：我打算坐高鐵去，又快又方便。\n"
            "甲：從台北坐高鐵到台中要多久？\n"
            "乙：大概一個小時就到了。"
        ),
        "practice_dialogue": (
            "A：你這個週末打算怎麼去台南？\n"
            "B：我打算[B: 坐高鐵 | 交通工具]去，因為比較省時間。\n"
            "A：你買了幾點的票？從台北到台南要坐多久？\n"
            "B：我買了[B: 早上九點半 | 出發時間]的票，大概要坐[B: 一個小時四十五分鐘 | 車程時間]。\n"
            "A：到了台南高鐵站以後，怎麼去我們訂的飯店？\n"
            "B：飯店離高鐵站有點遠，我們可以[A: 搭計程車 | 接駁方式]過去，車錢大概[A: 三百塊 | 預估車資]。\n"
            "A：好，那我們[A: 早上八點五十 | 集合時間]在台北車站東三門見！"
        ),
        "supp_vocab": (
            "省時間 (shěng shíjiān)｜高鐵站 (gāotiězhàn)｜接駁 (jiēbó)\n"
            "車資 (chēzī)｜集合 (jíhé)｜東三門 (Dōng sānmén)"
        ),
        "info_rows": [
            {"詢問項目": "主要交通工具", "學生 A 已知資訊": "", "學生 B 已知資訊": "坐高鐵"},
            {"詢問項目": "高鐵出發與車程時間", "學生 A 已知資訊": "", "學生 B 已知資訊": "9:30 出發（車程 1 小時 45 分）"},
            {"詢問項目": "高鐵站到飯店方式", "學生 A 已知資訊": "搭計程車（約 300 塊）", "學生 B 已知資訊": ""},
            {"詢問項目": "出發集合時間與地點", "學生 A 已知資訊": "早上 8:50 台北車站東三門", "學生 B 已知資訊": ""},
        ],
    },
    "範本 3｜全班訪問：畢業與未來打算（一對多全班任務｜當代一 L10）": {
        "title": "任務三：全班大調查——畢業以後你有什麼打算？（1-to-Many）",
        "mode": "一對多全班訪問任務單（Whole-Class Mingle）",
        "level": "當代中文課程第一冊 L10（初級後段）",
        "language_point": "未來計畫（打算 + VP）、原因表達（因為…所以…）、職業與專業（當工程師／念研究所）",
        "substitutable_vocab": "打算、畢業、留學、申請研究所、工作、當老師、工程師、有興趣、將來",
        "model_dialogue": (
            "訪問者：你畢業以後有什麼打算？\n"
            "受訪者：我打算先在台灣工作一兩年，再申請研究所。\n"
            "訪問者：為什麼你想先工作？\n"
            "受訪者：因為我想多累積一點經驗。"
        ),
        "practice_dialogue": (
            "訪問者（全班同學）：你好！請問你叫什麼名字？你畢業以後打算做什麼？\n"
            "受訪者（各別同學）：我叫[B: 自己的名字 | 姓名]，我打算[B: 回國工作 / 繼續念研究所 | 畢業計畫]。\n"
            "訪問者（全班同學）：真的嗎？你打算去哪個城市／做什麼工作？\n"
            "受訪者（各別同學）：我想去[B: 目標城市或職業 | 具體方向]，因為[B: 個人原因或興趣 | 理由]。\n"
            "訪問者（全班同學）：謝謝你！祝你順利！"
        ),
        "supp_vocab": (
            "累積經驗 (lěijī jīngyàn)｜申請 (shēnqǐng)｜研究所 (yánjiùsuǒ)\n"
            "專業 (zhuānyè)｜順利 (shùnlì)｜將來 (jiānglái)"
        ),
        "info_rows": [
            {"詢問項目": "受訪同學 1（姓名／打算／原因）", "學生 A 已知資訊": "請離開座位訪問第 1 位同學", "學生 B 已知資訊": "口頭回答個人真實打算"},
            {"詢問項目": "受訪同學 2（姓名／打算／原因）", "學生 A 已知資訊": "請離開座位訪問第 2 位同學", "學生 B 已知資訊": "口頭回答個人真實打算"},
            {"詢問項目": "受訪同學 3（姓名／打算／原因）", "學生 A 已知資訊": "請離開座位訪問第 3 位同學", "學生 B 已知資訊": "口頭回答個人真實打算"},
        ],
    },
}


# ==============================================================================
# 3. 核心解析函式：A/B 互補挖空與渲染引擎
# ==============================================================================
TAG_PATTERN = re.compile(r"\[(A|B)\s*[:：]\s*([^\]|]+?)(?:\s*\|\s*([^\]]+?))?\]")


def parse_dialogue_for_role(raw_text: str, role: str) -> str:
    """
    將含有 [A: 答案 | 提示] 與 [B: 答案 | 提示] 的對話轉換為 HTML 預覽：
    - role == 'A'：保留 [A: ...] 顯示為已知重點，將 [B: ...] 轉為空白填寫線。
    - role == 'B'：保留 [B: ...] 顯示為已知重點，將 [A: ...] 轉為空白填寫線。
    - role == 'KEY'：教師解答版，同時標出 A 與 B 的資訊歸屬。
    """
    lines_html = []
    for line in raw_text.strip().splitlines():
        if not line.strip():
            lines_html.append("<br>")
            continue

        result_parts = []
        last_idx = 0
        for match in TAG_PATTERN.finditer(line):
            result_parts.append(html.escape(line[last_idx : match.start()]))
            owner = match.group(1)
            answer = match.group(2).strip()
            hint = match.group(3).strip() if match.group(3) else ""

            if role == "KEY":
                chip_cls = "known-chip-a" if owner == "A" else "known-chip-b"
                result_parts.append(
                    f'<span class="{chip_cls}">[{owner}已知] {html.escape(answer)}</span>'
                )
            elif role == owner:
                chip_cls = "known-chip-a" if owner == "A" else "known-chip-b"
                result_parts.append(
                    f'<span class="{chip_cls}">{html.escape(answer)}</span>'
                )
            else:
                hint_label = f"（{html.escape(hint)}：    ）" if hint else "（     ）"
                result_parts.append(f'<span class="blank-slot">{hint_label}</span>')

            last_idx = match.end()

        result_parts.append(html.escape(line[last_idx:]))
        lines_html.append("<div>" + "".join(result_parts) + "</div>")

    return "\n".join(lines_html)


def parse_dialogue_plain(raw_text: str, role: str) -> str:
    """純文字版本（用於 Word 與列印匯出）。"""
    out_lines = []
    for line in raw_text.strip().splitlines():
        def replacer(match):
            owner = match.group(1)
            answer = match.group(2).strip()
            hint = match.group(3).strip() if match.group(3) else ""
            if role == "KEY":
                return f"【{owner}：{answer}】"
            elif role == owner:
                return f"【{answer}】"
            else:
                return f"（{hint}：＿＿＿＿＿＿）" if hint else "（＿＿＿＿＿＿＿）"

        out_lines.append(TAG_PATTERN.sub(replacer, line))
    return "\n".join(out_lines)


def build_role_table_df(info_df: pd.DataFrame, role: str) -> pd.DataFrame:
    """依據 A/B 已知資訊欄位，自動生成互補的任務記錄表。"""
    rows = []
    for _, r in info_df.iterrows():
        item = str(r.get("詢問項目", "")).strip()
        info_a = str(r.get("學生 A 已知資訊", "")).strip()
        info_b = str(r.get("學生 B 已知資訊", "")).strip()
        if not item and not info_a and not info_b:
            continue

        if role == "A":
            if info_a:
                cell_val = f"✅ 你的資訊：{info_a}"
            else:
                cell_val = "❓ 問對方 B：____________________"
        elif role == "B":
            if info_b:
                cell_val = f"✅ 你的資訊：{info_b}"
            else:
                cell_val = "❓ 問對方 A：____________________"
        else:
            cell_val = f"A：{info_a or '(空)'} ｜ B：{info_b or '(空)'}"

        rows.append({"詢問項目": item, "任務資訊與紀錄欄": cell_val})
    return pd.DataFrame(rows)


# ==============================================================================
# 4. 檔案匯出器：Word (.docx) 與 可直接列印的 A4 HTML
# ==============================================================================
def set_run_font(run, font_name="Microsoft JhengHei", size_pt=11, bold=False, color_rgb=None):
    run.font.name = font_name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), font_name)
    run.font.size = Pt(size_pt)
    run.bold = bold
    if color_rgb:
        run.font.color.rgb = RGBColor(*color_rgb)


def generate_docx_bytes(
    title: str,
    level: str,
    language_point: str,
    model_dialogue: str,
    practice_dialogue: str,
    supp_vocab: str,
    info_df: pd.DataFrame,
    include_guide: bool,
) -> bytes:
    doc = Document()

    def add_student_sheet(role_code: str, role_title: str, theme_rgb: tuple[int, int, int]):
        h = doc.add_paragraph()
        h.alignment = WD_ALIGN_PARAGRAPH.LEFT
        r_title = h.add_run(f"{title} — 【{role_title}】")
        set_run_font(r_title, size_pt=15, bold=True, color_rgb=theme_rgb)

        meta = doc.add_paragraph()
        r_meta = meta.add_run(
            f"姓名：________________   組別：_______   教材程度：{level}\n"
            f"🎯 目標語言點：{language_point}\n"
            f"⚠️ 任務規則：請勿給對方看你的學習單！透過口語問答蒐集【（＿＿＿）】裡缺少的資訊。"
        )
        set_run_font(r_meta, size_pt=10, color_rgb=(71, 85, 105))

        # 1. 示範對話
        p1 = doc.add_paragraph()
        set_run_font(p1.add_run("一、示範對話（Model Dialogue）"), size_pt=12, bold=True)
        p1_body = doc.add_paragraph()
        set_run_font(p1_body.add_run(model_dialogue.strip()), size_pt=10.5)

        # 2. 補充生詞欄
        p2 = doc.add_paragraph()
        set_run_font(p2.add_run("二、補充生詞欄（Supplementary Vocabulary）"), size_pt=12, bold=True)
        p2_body = doc.add_paragraph()
        set_run_font(p2_body.add_run(supp_vocab.strip()), size_pt=10.5, color_rgb=(30, 41, 59))

        # 3. 資訊落差練習對話
        p3 = doc.add_paragraph()
        set_run_font(
            p3.add_run(f"三、資訊落差練習對話（{role_title}專用版 — 聽說讀寫整合）"),
            size_pt=12,
            bold=True,
        )
        dialogue_text = parse_dialogue_plain(practice_dialogue, role_code)
        p3_body = doc.add_paragraph()
        p3_body.paragraph_format.line_spacing = 1.5
        set_run_font(p3_body.add_run(dialogue_text), size_pt=11)

        # 4. 互補資訊任務表
        role_table = build_role_table_df(info_df, role_code)
        if not role_table.empty:
            p4 = doc.add_paragraph()
            set_run_font(p4.add_run("四、任務資訊核對表（請邊問邊記錄對方的回答）"), size_pt=12, bold=True)
            table = doc.add_table(rows=1, cols=2)
            table.style = "Table Grid"
            hdr_cells = table.rows[0].cells
            hdr_cells[0].width = Inches(2.2)
            hdr_cells[1].width = Inches(4.3)
            set_run_font(hdr_cells[0].paragraphs[0].add_run("詢問項目"), size_pt=10.5, bold=True)
            set_run_font(hdr_cells[1].paragraphs[0].add_run("任務資訊與紀錄欄"), size_pt=10.5, bold=True)

            for _, row_data in role_table.iterrows():
                row_cells = table.add_row().cells
                row_cells[0].width = Inches(2.2)
                row_cells[1].width = Inches(4.3)
                set_run_font(row_cells[0].paragraphs[0].add_run(str(row_data["詢問項目"])), size_pt=10.5)
                set_run_font(row_cells[1].paragraphs[0].add_run(str(row_data["任務資訊與紀錄欄"])), size_pt=10.5)

    # 第 1 頁：學生 A 工作單
    add_student_sheet("A", "學生 A 工作單 (Sheet A)", (37, 99, 235))

    # 分頁符 -> 第 2 頁：學生 B 工作單
    doc.add_page_break()
    add_student_sheet("B", "學生 B 工作單 (Sheet B)", (225, 29, 72))

    # 第 3 頁：教師解答與四步驟實施指引
    if include_guide:
        doc.add_page_break()
        hg = doc.add_paragraph()
        set_run_font(hg.add_run(f"{title} — 【教師解答與四步驟課堂實施指引】"), size_pt=14, bold=True)

        pk = doc.add_paragraph()
        set_run_font(pk.add_run("【完整對話解答對照】"), size_pt=11.5, bold=True)
        pk_body = doc.add_paragraph()
        set_run_font(pk_body.add_run(parse_dialogue_plain(practice_dialogue, "KEY")), size_pt=10.5)

        pg = doc.add_paragraph()
        set_run_font(pg.add_run("【課堂實施四步驟（Teacher's Implementation Guide）】"), size_pt=11.5, bold=True)
        steps_text = (
            "STEP 1｜指定角色：將全班分為 A 組與 B 組。若全班人數為單數，請安排三人一組（其中一人擔任觀摩員，每輪輪流互換角色操練）。\n"
            "STEP 2｜準備時間：先讓全班所有 A 組學生聚在一起、所有 B 組學生聚在一起，各自熟悉自己的學習單與補充生詞並練習提問/回答；完成後可互換兩組角色再預習一次。\n"
            "STEP 3｜練習實施：重新兩兩分組（1 位 A 配 1 位 B）。教師明確下達指令：「A，你問問題；B，你回答他…」（此階段可使用學生母語快速說明規則，因為教學重點在於目標語法與內容操練）。為避免學生偷看對方紙張，請安排背對背坐，或面對面坐遠一點。\n"
            "STEP 4｜互對答案：任務完成後，請 A 與 B 交換或核對彼此的互補學習單，確認聽寫紀錄是否完全一致，達成聽、說、讀、寫四項技能整合。"
        )
        pg_body = doc.add_paragraph()
        pg_body.paragraph_format.line_spacing = 1.45
        set_run_font(pg_body.add_run(steps_text), size_pt=10.5)

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()


def generate_printable_html(
    title: str,
    level: str,
    language_point: str,
    model_dialogue: str,
    practice_dialogue: str,
    supp_vocab: str,
    info_df: pd.DataFrame,
) -> str:
    """生成開啟後可直接按 Ctrl+P 分頁列印的 A4 網頁檔。"""
    def render_page(role_code: str, role_label: str, accent_hex: str) -> str:
        diag_html = parse_dialogue_for_role(practice_dialogue, role_code)
        t_df = build_role_table_df(info_df, role_code)
        table_rows = "".join(
            f"<tr><td>{html.escape(str(r['詢問項目']))}</td><td>{html.escape(str(r['任務資訊與紀錄欄']))}</td></tr>"
            for _, r in t_df.iterrows()
        )
        model_html = "<br>".join(html.escape(l) for l in model_dialogue.strip().splitlines())
        vocab_html = "<br>".join(html.escape(l) for l in supp_vocab.strip().splitlines())

        return f"""
        <div class="page">
          <div class="banner" style="border-left: 6px solid {accent_hex};">
            <h1>{html.escape(title)} — {role_label}</h1>
            <div class="meta">姓名：________________ 組別：_______ 程度：{html.escape(level)}</div>
            <div class="goal">🎯 練習語言點：{html.escape(language_point)}</div>
            <div class="rule">⚠️ 請勿給對方看你的紙張！請背對背或保持距離，透過對話問出空白處缺少的資訊。</div>
          </div>
          <h3>一、示範對話（Model Dialogue）</h3>
          <div class="box">{model_html}</div>
          <h3>二、補充生詞欄（Supplementary Vocabulary）</h3>
          <div class="box vocab">{vocab_html}</div>
          <h3>三、資訊落差練習對話（{role_label}專用）</h3>
          <div class="box dialogue">{diag_html}</div>
          <h3>四、互補資訊任務表</h3>
          <table>
            <thead><tr><th style="width:34%;">詢問項目</th><th>任務資訊與紀錄欄</th></tr></thead>
            <tbody>{table_rows}</tbody>
          </table>
        </div>
        """

    page_a = render_page("A", "學生 A 工作單 (Sheet A)", "#2563EB")
    page_b = render_page("B", "學生 B 工作單 (Sheet B)", "#E11D48")

    return f"""<!DOCTYPE html>
<html lang="zh-Hant">
<head>
  <meta charset="UTF-8" />
  <title>{html.escape(title)} - A/B 互補工作單</title>
  <style>
    body {{ font-family: "Noto Sans TC", "Microsoft JhengHei", sans-serif; color: #1E293B; margin: 0; padding: 20px; background: #F1F5F9; }}
    .page {{ background: #FFF; max-width: 780px; margin: 0 auto 24px auto; padding: 32px 38px; border-radius: 10px; box-shadow: 0 2px 8px rgba(0,0,0,0.08); }}
    .banner {{ background: #F8FAFC; padding: 12px 16px; border-radius: 6px; margin-bottom: 16px; }}
    h1 {{ font-size: 20px; margin: 0 0 6px 0; }}
    .meta, .goal, .rule {{ font-size: 13px; margin-top: 4px; color: #334155; }}
    .rule {{ font-weight: bold; color: #B91C1C; }}
    h3 {{ font-size: 15px; margin: 16px 0 6px 0; border-bottom: 1px solid #E2E8F0; padding-bottom: 4px; }}
    .box {{ background: #F8FAFC; border: 1px solid #E2E8F0; border-radius: 6px; padding: 10px 14px; font-size: 14px; line-height: 1.9; }}
    .known-chip-a, .known-chip-b {{ font-weight: bold; text-decoration: underline; padding: 0 4px; }}
    .blank-slot {{ display: inline-block; border-bottom: 1.5px dashed #334155; min-width: 110px; text-align: center; color: #475569; margin: 0 3px; }}
    table {{ width: 100%; border-collapse: collapse; font-size: 14px; margin-top: 6px; }}
    th, td {{ border: 1px solid #94A3B8; padding: 8px 10px; text-align: left; }}
    th {{ background: #F1F5F9; }}
    @media print {{
      body {{ background: #FFF; padding: 0; }}
      .page {{ box-shadow: none; margin: 0; max-width: 100%; page-break-after: always; }}
      .no-print {{ display: none; }}
    }}
  </style>
</head>
<body>
  <div class="no-print" style="text-align:center; margin-bottom:16px;">
    <button onclick="window.print()" style="padding:10px 22px; font-size:15px; font-weight:bold; background:#0F172A; color:#FFF; border:none; border-radius:8px; cursor:pointer;">
      🖨️ 立即列印或另存為 A4 PDF（自動分頁為 A 單與 B 單）
    </button>
  </div>
  {page_a}
  {page_b}
</body>
</html>"""


# ==============================================================================
# 5. 初始化 Session State 與頂部導覽
# ==============================================================================
def load_preset_state(preset_name: str):
    p = PRESETS[preset_name]
    st.session_state["ws_title"] = p["title"]
    st.session_state["ws_mode"] = p["mode"]
    st.session_state["ws_level"] = p["level"]
    st.session_state["ws_lang_point"] = p["language_point"]
    st.session_state["ws_sub_vocab"] = p["substitutable_vocab"]
    st.session_state["ws_model_diag"] = p["model_dialogue"]
    st.session_state["ws_prac_diag"] = p["practice_dialogue"]
    st.session_state["ws_supp_vocab"] = p["supp_vocab"]
    st.session_state["ws_info_df"] = pd.DataFrame(p["info_rows"])


if "ws_title" not in st.session_state:
    load_preset_state("範本 1｜餐廳點菜與結帳（雙人 A/B 互補｜當代一 L5）")

# 頂部標題列
c_head, c_tag = st.columns([4, 1])
with c_head:
    st.title("🗣️ Information Gap（資訊差）工作單生成器")
    st.caption(
        "Complementary A/B Task Worksheet Generator · 示範對話遷移 × A/B 互補挖空 × 聽說讀寫四技整合"
    )
with c_tag:
    st.markdown(
        '<div style="text-align:right; padding-top:0.8rem;">'
        '<span style="background:#FFE4E6; color:#FF4B4B; padding:4px 10px; border-radius:6px; font-family:monospace; font-size:0.8rem; font-weight:600;">'
        'TOOL #05 · Streamlit</span></div>',
        unsafe_allow_html=True,
    )

# 側邊欄：範本載入與教學設計檢核
with st.sidebar:
    st.markdown("### 📋 1. 快速載入《當代》任務範本")
    selected_preset = st.selectbox(
        "選擇課堂任務情境範本",
        options=list(PRESETS.keys()),
    )
    if st.button("載入此範本內容", type="primary", use_container_width=True):
        load_preset_state(selected_preset)
        st.rerun()

    st.divider()
    st.markdown("### ✏️ 2. A/B 互補挖空語法說明")
    st.info(
        "在「練習對話」編輯框中，使用以下標籤即可自動生成互補學習單：\n\n"
        "- **`[A: 答案 | 提示]`**\n"
        "  保留在 **A 單**（已知資訊），在 **B 單**自動挖空為 `（提示：＿＿＿）`。\n\n"
        "- **`[B: 答案 | 提示]`**\n"
        "  保留在 **B 單**（已知資訊），在 **A 單**自動挖空為 `（提示：＿＿＿）`。"
    )

    st.divider()
    st.markdown("### 🎓 3. 四步驟課堂實施原則")
    st.markdown(
        """
        - **STEP 1 指定角色**：分 A/B 組；單數三人一組（一人觀摩，輪流操練）。
        - **STEP 2 準備時間**：全班先分 A/B 兩大組各自團練，再互換角色預習。
        - **STEP 3 練習實施**：重新兩兩配對；可用母語說明規則；**背對背坐**或拉開距離防偷看。
        - **STEP 4 互對答案**：雙方核對互補學習單，整合聽說讀寫。
        """
    )


# ==============================================================================
# 6. 主工作區分頁：設計編輯器 / A&B 互補學習單預覽與下載 / 四步驟實施指引
# ==============================================================================
tab_design, tab_preview, tab_guide = st.tabs(
    [
        "1️⃣ 設計語言點與 A/B 互補內容",
        "2️⃣ 預覽與下載 A/B 互補學習單（Word / 列印）",
        "3️⃣ 課堂實施四步驟指引（Teacher's Guide）",
    ]
)

with tab_design:
    col_meta, col_diag = st.columns([1, 1.15], gap="large")

    with col_meta:
        st.subheader("步驟 A：設定語言點、可替代詞彙與示範對話")
        ws_title = st.text_input("工作單標題", key="ws_title")
        c_m1, c_m2 = st.columns(2)
        with c_m1:
            ws_mode = st.selectbox(
                "分組互動模式",
                options=[
                    "雙人 A/B 互補對話＋任務資訊卡（Pair Work）",
                    "一對多全班訪問任務單（Whole-Class Mingle）",
                ],
                key="ws_mode",
            )
        with c_m2:
            ws_level = st.text_input("適用冊課與程度", key="ws_level")

        ws_lang_point = st.text_area(
            "1. 要練習的目標語言點（語法功能／交際任務）",
            key="ws_lang_point",
            height=75,
        )
        ws_sub_vocab = st.text_input(
            "2. 可替代詞彙（供學生替換操練的語塊）",
            key="ws_sub_vocab",
        )
        ws_model_diag = st.text_area(
            "3. 示範對話（Model Dialogue — 呈現完整句型結構）",
            key="ws_model_diag",
            height=135,
        )
        ws_supp_vocab = st.text_area(
            "4. 補充生詞欄（印在工作單上輔助學生開口）",
            key="ws_supp_vocab",
            height=80,
        )

    with col_diag:
        st.subheader("步驟 B：編寫互補練習對話與任務資訊卡")
        st.caption(
            "使用 `[A: 資訊 | 提示]` 與 `[B: 資訊 | 提示]` 標記，系統將自動為 A、B 兩份工作單移除互補資訊。"
        )
        ws_prac_diag = st.text_area(
            "5. 資訊落差練習對話（含 A/B 互補標記）",
            key="ws_prac_diag",
            height=225,
        )

        st.markdown("**6. 互補資訊任務表（可直接在表格內增刪或修改列）**")
        st.caption("原則：同一列中，若「學生 A 已知資訊」有填寫，則該欄在 B 單自動變為詢問空格（反之亦然）。")
        edited_info_df = st.data_editor(
            st.session_state["ws_info_df"],
            num_rows="dynamic",
            use_container_width=True,
            key="info_editor_widget",
        )


with tab_preview:
    st.subheader("A / B 互補學習單即時預覽與檔案匯出")

    # 下載區（Word .docx 與 可分頁列印 HTML）
    dl_col1, dl_col2, dl_col3 = st.columns([1.2, 1.2, 1])
    with dl_col3:
        include_teacher_guide = st.checkbox("Word 檔附加第 3 頁「教師解答與實施指引」", value=True)

    docx_data = generate_docx_bytes(
        title=ws_title,
        level=ws_level,
        language_point=ws_lang_point,
        model_dialogue=ws_model_diag,
        practice_dialogue=ws_prac_diag,
        supp_vocab=ws_supp_vocab,
        info_df=edited_info_df,
        include_guide=include_teacher_guide,
    )
    printable_html_str = generate_printable_html(
        title=ws_title,
        level=ws_level,
        language_point=ws_lang_point,
        model_dialogue=ws_model_diag,
        practice_dialogue=ws_prac_diag,
        supp_vocab=ws_supp_vocab,
        info_df=edited_info_df,
    )

    with dl_col1:
        st.download_button(
            label="📥 下載 Word 學習單 (.docx) — 含 A/B 雙份分頁",
            data=docx_data,
            file_name="Information_Gap_AB工作單.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            type="primary",
            use_container_width=True,
        )
    with dl_col2:
        st.download_button(
            label="🖨️ 下載 A4 列印網頁 (.html) — 開啟直接列印 PDF",
            data=printable_html_str.encode("utf-8"),
            file_name="Information_Gap_AB列印版.html",
            mime="text/html",
            use_container_width=True,
        )

    st.divider()

    # 並排預覽 Sheet A 與 Sheet B
    sheet_a_col, sheet_b_col = st.columns(2, gap="large")

    with sheet_a_col:
        st.markdown(
            f"""
            <div class="worksheet-card">
              <div class="ws-header-a">
                <strong style="color:#1D4ED8; font-size:1.05rem;">📄 學生 A 工作單（Sheet A）</strong><br>
                <span style="font-size:0.83rem; color:#334155;">藍底為你的已知資訊；虛線空格請向 <strong>B 同學</strong>發問並記錄！</span>
              </div>
              <div style="font-size:0.88rem; margin-bottom:0.6rem;">
                <strong>🎯 目標語言點：</strong>{html.escape(ws_lang_point)}
              </div>
              <div style="font-size:0.88rem; margin-bottom:0.8rem;">
                <strong>📖 補充生詞：</strong><br>
                {"".join(f'<span class="vocab-pill">{html.escape(v.strip())}</span>' for v in re.split(r'[｜|\n]+', ws_supp_vocab) if v.strip())}
              </div>
              <div style="font-size:0.9rem; font-weight:700; margin-bottom:0.35rem;">💬 練習對話（A 單視角）：</div>
              <div style="background:#F8FAFC; padding:0.75rem 1rem; border-radius:8px; border:1px solid #E2E8F0; font-size:0.95rem;">
                {parse_dialogue_for_role(ws_prac_diag, "A")}
              </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        df_a = build_role_table_df(edited_info_df, "A")
        if not df_a.empty:
            st.markdown("**📋 學生 A 任務資訊核對表：**")
            st.dataframe(df_a, use_container_width=True, hide_index=True)

    with sheet_b_col:
        st.markdown(
            f"""
            <div class="worksheet-card">
              <div class="ws-header-b">
                <strong style="color:#BE123C; font-size:1.05rem;">📄 學生 B 工作單（Sheet B）</strong><br>
                <span style="font-size:0.83rem; color:#334155;">紅底為你的已知資訊；虛線空格請向 <strong>A 同學</strong>發問並記錄！</span>
              </div>
              <div style="font-size:0.88rem; margin-bottom:0.6rem;">
                <strong>🎯 目標語言點：</strong>{html.escape(ws_lang_point)}
              </div>
              <div style="font-size:0.88rem; margin-bottom:0.8rem;">
                <strong>📖 補充生詞：</strong><br>
                {"".join(f'<span class="vocab-pill">{html.escape(v.strip())}</span>' for v in re.split(r'[｜|\n]+', ws_supp_vocab) if v.strip())}
              </div>
              <div style="font-size:0.9rem; font-weight:700; margin-bottom:0.35rem;">💬 練習對話（B 單視角）：</div>
              <div style="background:#F8FAFC; padding:0.75rem 1rem; border-radius:8px; border:1px solid #E2E8F0; font-size:0.95rem;">
                {parse_dialogue_for_role(ws_prac_diag, "B")}
              </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        df_b = build_role_table_df(edited_info_df, "B")
        if not df_b.empty:
            st.markdown("**📋 學生 B 任務資訊核對表：**")
            st.dataframe(df_b, use_container_width=True, hide_index=True)


with tab_guide:
    st.subheader("課堂實施四步驟與四項技能整合設計")
    st.markdown(
        "本工作單同時涵蓋**機械操練（Practice）**與**交際應用（Application）**，並整合**聽、說、讀、寫**四項語言技能："
    )

    g1, g2 = st.columns(2, gap="medium")
    with g1:
        st.info(
            "### STEP 1｜指定角色（Assign Roles）\n"
            "- 將全班平均分為 **A 組**與 **B 組**（若為一對多調查模式，則指定受訪者與訪問者）。\n"
            "- **單數人數處理**：若全班為單數，請安排 **3 人一組**，其中 **1 人擔任觀摩員（Observer）**，每完成一輪對話即輪流互換角色，確保每位學生都有開口機會。"
        )
        st.warning(
            "### STEP 3｜練習實施（Practice Execution）\n"
            "- **重新配對**：將 A 組與 B 組打散，進行一對一配對（1 位 A 配 1 位 B）。\n"
            "- **明確指令與母語輔助**：老師直接下達指令：「*A，你問問題；B，你回答他…*」。此步驟**可以使用學生母語說明規則**，因為本活動的教學重點在於練習目標語言內容，而非考驗聽懂課室指令。\n"
            "- **防偷看座位安排**：為避免學生直接偷看對方的學習單，請安排學生**背對背坐**，或**面對面坐遠一點**，強迫透過口語溝通獲取資訊。"
        )

    with g2:
        st.info(
            "### STEP 2｜準備時間（Preparation Time）\n"
            "- 在正式一對一配對前，先讓全班**所有 A 組學生聚在一起**、**所有 B 組學生聚在一起**，各自熟悉手上的已知資訊與**補充生詞欄**，集體練習如何提問與回答。\n"
            "- **角色互換預習**：練習一輪後，可讓兩大組先互換角色熟悉另一邊的句型，降低正式配對時的焦慮感。"
        )
        st.success(
            "### STEP 4｜互對答案（Check Answers & Four Skills）\n"
            "- 對話任務結束後，請 A 與 B 兩位同學亮出彼此的**互補學習單**，逐項核對空格內填寫的答案是否正確。\n"
            "- **聽說讀寫四技整合**：\n"
            "  1. **讀**：閱讀示範對話、補充生詞與已知資訊卡。\n"
            "  2. **說**：依據提示發問並口頭回答對方問題。\n"
            "  3. **聽**：專注聆聽對方回答中的關鍵數據與細節。\n"
            "  4. **寫**：將聽到的資訊正確記錄在任務空格中。"
        )
