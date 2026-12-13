import html
import io
import json
import re

import jieba
import pandas as pd
import requests
import streamlit as st
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from gtts import gTTS

# ==============================================================================
# 1. 頁面設定與樣式微調
# ==============================================================================
st.set_page_config(
    page_title="工具 07｜TBCL 分級真實語料改寫與聽讀測驗生成器",
    page_icon="🎧",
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
    .reader-box {
        background-color: #FFFFFF;
        border: 1.5px solid #E2E8F0;
        border-radius: 14px;
        padding: 1.25rem 1.4rem;
        line-height: 2.25;
        font-size: 1.06rem;
        color: #1E293B;
        box-shadow: 0 1px 3px rgba(15, 23, 42, 0.04);
    }
    .rewritten-box {
        background-color: #F0FDF4;
        border: 1.5px solid #BBF7D0;
        border-radius: 14px;
        padding: 1.25rem 1.4rem;
        line-height: 2.25;
        font-size: 1.08rem;
        color: #14532D;
    }
    .tok-ok {
        display: inline-block;
        padding: 1px 3px;
        border-radius: 4px;
    }
    .tok-over {
        display: inline-block;
        background-color: #FEF3C7;
        color: #92400E;
        border-bottom: 2px solid #F59E0B;
        font-weight: 600;
        padding: 1px 6px;
        margin: 0 2px;
        border-radius: 6px;
        cursor: help;
    }
    .tok-unlisted {
        display: inline-block;
        background-color: #FFE4E6;
        color: #9F1239;
        border-bottom: 2px solid #F43F5E;
        font-weight: 600;
        padding: 1px 6px;
        margin: 0 2px;
        border-radius: 6px;
        cursor: help;
    }
    .quiz-card {
        background-color: #FFFFFF;
        border: 1px solid #CBD5E1;
        border-radius: 12px;
        padding: 1rem 1.25rem;
        margin-bottom: 0.9rem;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


# ==============================================================================
# 2. 國教院 TBCL（臺灣華語文能力基準）1–5 級核心詞彙與降階替換詞庫
# ==============================================================================
@st.cache_data
def get_tbcl_lexicon() -> dict[str, int]:
    """
    對照國教院 COCT 臺灣華語文能力基準（TBCL）第 1–5 級建立核心分級詞表。
    數值代表該詞所屬之 TBCL 等級（1=基礎初級 ~ 5=高階流利級）。
    """
    levels = {
        1: [
            "我", "你", "他", "她", "我們", "你們", "他們", "這", "那", "哪", "誰", "什麼",
            "人", "台灣", "臺灣", "台北", "老師", "學生", "朋友", "同學", "爸爸", "媽媽",
            "家", "學校", "教室", "公司", "醫院", "商店", "便利商店", "餐廳", "咖啡店", "車站",
            "捷運", "公車", "高鐵", "火車", "飛機", "走路", "坐", "去", "來", "回", "到",
            "吃", "喝", "買", "賣", "看", "聽", "說", "讀", "寫", "做", "工作", "學習",
            "喜歡", "想", "要", "會", "能", "可以", "是", "有", "沒有", "沒", "不", "很",
            "太", "非常", "都", "也", "還", "再", "就", "才", "已經", "正在", "現在",
            "今天", "明天", "昨天", "每天", "週末", "早上", "中午", "下午", "晚上", "時間",
            "點", "分", "年", "月", "日", "星期", "多少", "錢", "塊", "大", "小", "多", "少",
            "好", "壞", "快", "慢", "冷", "熱", "貴", "便宜", "方便", "好吃", "漂亮", "高興",
            "忙", "累", "餓", "渴", "水", "茶", "咖啡", "飯", "菜", "水果", "衣服", "手機",
            "電腦", "書", "電影", "音樂", "運動", "天氣", "下雨", "的", "了", "嗎", "呢", "吧",
            "和", "跟", "在", "從", "給", "對", "裡", "外面", "前面", "後面", "旁邊", "上", "下",
            "一", "二", "兩", "三", "四", "五", "六", "七", "八", "九", "十", "百", "千", "萬",
            "個", "杯", "碗", "件", "本", "張", "次", "種", "因為", "所以", "可是", "如果",
            "大家", "東西", "地方", "事情", "問題", "名字", "時候", "知道", "覺得", "認識",
            "希望", "幫助", "開始", "結束", "變", "新", "舊", "一樣", "不同", "一起", "自己",
        ],
        2: [
            "打算", "計畫", "準備", "決定", "選擇", "希望", "需要", "應該", "必須", "願意",
            "習慣", "適應", "練習", "複習", "預習", "進步", "努力", "擔心", "緊張", "害怕",
            "舒服", "健康", "生病", "感冒", "休息", "照顧", "安全", "危險", "小心", "注意",
            "環境", "社區", "附近", "交通", "文化", "傳統", "節日", "旅遊", "旅行", "風景",
            "護照", "行李", "飯店", "房間", "搬家", "租", "房租", "鄰居", "客廳", "廚房",
            "超市", "市場", "網路", "上網", "照片", "拍照", "禮物", "明信片", "刷卡", "現金",
            "服務生", "老闆", "客人", "菜單", "點菜", "結帳", "推薦", "特色", "味道", "新鮮",
            "安靜", "吵", "乾淨", "亂", "涼快", "暖和", "季節", "春天", "夏天", "秋天", "冬天",
            "颱風", "溫度", "傘", "記得", "忘記", "發現", "解決", "辦法", "討論", "解釋",
            "道歉", "原諒", "誤會", "禮貌", "客氣", "熱情", "親切", "經驗", "興趣", "專業",
            "大學", "研究所", "畢業", "留學", "申請", "將來", "工程師", "醫生", "記者",
            "比較", "特別", "越來越", "剛剛", "後來", "一直", "一定", "可能", "大概", "其實",
            "雖然", "但是", "不過", "除了", "以外", "只要", "而且", "或者", "然後", "先",
            "把", "被", "離", "向", "往", "經過", "通過", "關於", "為了", "根據", "很多",
            "考慮", "方向", "常見", "遇到", "變好", "變少", "變多", "提醒", "使用", "帶",
        ],
        3: [
            "影響", "改善", "減少", "增加", "提高", "降低", "發展", "變化", "成長", "成功",
            "失敗", "壓力", "放鬆", "心情", "態度", "習慣", "生活方式", "飲食", "氣候", "空氣",
            "污染", "環保", "回收", "分類", "垃圾", "塑膠袋", "保護", "地球", "節約", "能源",
            "科技", "資訊", "社群媒體", "網路購物", "行動支付", "信用卡", "打折", "優惠", "消費",
            "經濟", "社會", "教育", "政府", "規定", "法律", "制度", "責任", "權利", "自由",
            "公平", "尊重", "溝通", "表達", "理解", "支持", "鼓勵", "批評", "建議", "意見",
            "研究", "調查", "資料", "數據", "結果", "原因", "目的", "條件", "標準", "程度",
            "功能", "效果", "優點", "缺點", "特色", "品質", "價格", "成本", "市場", "品牌",
            "因此", "此外", "然而", "不過", "反而", "甚至", "畢竟", "總之", "例如", "尤其",
            "明顯", "重要", "嚴重", "複雜", "簡單", "正常", "自然", "直接", "正式", "普遍",
            "購買", "提供", "參加", "舉辦", "設計", "建立", "完成", "維持", "避免", "解決",
            "專家", "學者", "年輕人", "上班族", "消費者", "顧客", "市民", "外國人",
        ],
        4: [
            "趨勢", "現象", "議題", "觀念", "價值觀", "意識", "政策", "措施", "方案", "策略",
            "挑戰", "危機", "風險", "機會", "潛力", "優勢", "劣勢", "競爭", "合作", "互動",
            "效率", "品質", "資源", "結構", "比例", "範圍", "領域", "層面", "核心", "關鍵",
            "民眾", "族群", "世代", "人口", "結構", "高齡化", "少子化", "都市", "偏鄉", "產業",
            "人工智慧", "演算法", "數位轉型", "平台", "隱私", "資安", "假訊息", "媒體識讀",
            "永續", "減碳", "綠能", "生態", "循環經濟", "自備", "環保杯", "一次性", "淘汰",
            "考量", "評估", "分析", "探討", "觀察", "強調", "指出", "顯示", "證明", "反映",
            "促進", "推動", "實施", "執行", "推廣", "普及", "吸引", "滿足", "符合", "適應",
            "面臨", "遭遇", "克服", "應對", "處理", "調整", "轉變", "取代", "依賴", "沉迷",
            "普遍", "顯著", "劇烈", "頻繁", "穩定", "靈活", "多元", "豐富", "深刻", "迫切",
            "由於", "隨著", "針對", "透過", "藉由", "不僅", "並且", "進而", "從而", "換句話說",
        ],
        5: [
            "因應", "衝擊", "推行", "呼籲", "便捷", "大幅提升", "蔚為風潮", "層出不窮",
            "息息相關", "勢在必行", "有鑑於此", "綜上所述", "首當其衝", "日新月異",
            "潛移默化", "相輔相成", "雙刃劍", "門檻", "瓶頸", "轉捩點", "里程碑", "典範",
            "倡議", "落實", "配套", "規範", "罰則", "補助", "誘因", "成效", "爭議", "反彈",
            "仰賴", "擷取", "判讀", "思辨", "自律", "成癮", "焦慮感", "疏離", "凝聚", "共識",
            "低碳", "淨零", "碳足跡", "過度包裝", "塑膠微粒", "生態浩劫", "永續發展",
        ],
    }

    lexicon = {}
    for lvl, words in levels.items():
        for w in words:
            if w not in lexicon:
                lexicon[w] = lvl
    return lexicon


# 離線降階替換詞典：將高階/新聞詞彙替換為較低 TBCL 等級的同義表達
# 格式：{超綱詞: (替換後的低階詞, 替換後所屬等級)}
SIMPLIFICATION_RULES = {
    "因應": ("為了配合", 2),
    "衝擊": ("帶來很大的影響", 3),
    "推行": ("開始做", 1),
    "呼籲": ("希望", 1),
    "便捷": ("方便", 1),
    "大幅提升": ("提高很多", 2),
    "民眾": ("大家", 1),
    "考量": ("考慮", 2),
    "顯著": ("很明顯", 3),
    "探討": ("討論", 2),
    "趨勢": ("常見的方向", 2),
    "普遍": ("很常見", 2),
    "面臨": ("遇到", 2),
    "改善": ("變好", 1),
    "減少": ("變少", 1),
    "增加": ("變多", 1),
    "專家": ("研究的人", 2),
    "由於": ("因為", 1),
    "然而": ("可是", 1),
    "因此": ("所以", 1),
    "此外": ("還有", 1),
    "許多": ("很多", 1),
    "購買": ("買", 1),
    "飲食": ("吃東西", 1),
    "氣候": ("天氣", 1),
    "實施": ("開始用", 1),
    "措施": ("新辦法", 2),
    "政策": ("規定", 2),
    "推廣": ("介紹給大家", 2),
    "自備": ("自己帶", 1),
    "一次性": ("用一次就丟的", 2),
    "消費者": ("買東西的人", 1),
    "業者": ("老闆和商店", 1),
    "調查": ("問了很多人", 1),
    "顯示": ("讓我們看到", 1),
    "指出": ("說", 1),
    "強調": ("特別說", 1),
    "依賴": ("常常需要", 1),
    "仰賴": ("靠", 2),
    "搜尋": ("找", 1),
    "瀏覽": ("看", 1),
    "社群媒體": ("網路平台", 2),
    "人工智慧": ("AI電腦工具", 2),
    "效率": ("速度", 2),
    "成效": ("結果", 2),
    "爭議": ("不同的意見", 2),
    "克服": ("解決", 2),
    "調整": ("改變", 2),
    "維持": ("保持", 2),
    "避免": ("不要", 1),
    "隨手": ("順便", 2),
    "塑膠微粒": ("很小的塑膠垃圾", 2),
}


def register_all_words(lexicon: dict[str, int]):
    for w in list(lexicon.keys()) + list(SIMPLIFICATION_RULES.keys()):
        if len(w) >= 2:
            jieba.add_word(w, freq=10000)


def is_non_chinese(token: str) -> bool:
    return bool(re.match(r"^[\s\W_0-9a-zA-Z]+$", token))


# ==============================================================================
# 3. 預設真實台灣語料範本（含三層次閱讀題組）
# ==============================================================================
SAMPLE_CORPUS = {
    "語料 1｜台灣超商與手搖飲「自備環保杯」生活新聞": {
        "source": "台灣生活環保報導改編",
        "text": (
            "因應環保政策推行，台灣各地的便利商店與飲料店普遍提供自備環保杯折價五元的措施。"
            "根據最新調查顯示，超過七成民眾認為這項規定相當便捷，不僅能減少一次性塑膠杯的使用，"
            "長期下來也能省下不少飲食開銷。然而，部分消費者指出，隨身攜帶杯子有時候不太方便，"
            "清洗也是一個考量。因此，許多業者開始推廣循環杯租借服務，希望大幅提升大家的環保意識。"
        ),
        "preset_quizzes": [
            {
                "tier": "第一層次｜字面訊息提取（Literal）",
                "question": "根據文章，台灣便利商店和飲料店對自己帶杯子的人提供什麼優惠？",
                "options": ["A. 免費送一杯飲料", "B. 折價五塊錢", "C. 送一個新杯子", "D. 買一送一"],
                "answer": "B. 折價五塊錢",
                "explanation": "文中第一句明確提到「自備環保杯折價五元的措施」，屬於直接字面訊息提取。",
            },
            {
                "tier": "第二層次｜文意推論與因果判斷（Inferential）",
                "question": "為什麼商店要開始推廣「租借杯子（循環杯）」的服務？",
                "options": [
                    "A. 因為買新杯子太貴了",
                    "B. 因為有些人覺得自己帶杯子和洗杯子不方便",
                    "C. 因為飲料店沒有賣塑膠杯了",
                    "D. 因為政府規定每個人都要租杯子",
                ],
                "answer": "B. 因為有些人覺得自己帶杯子和洗杯子不方便",
                "explanation": "文中提到部分人覺得「自己帶杯子不方便、清洗也是問題」，「因此」商店才推廣循環杯解決這個痛點。",
            },
            {
                "tier": "第三層次｜語氣態度與主旨判讀（Evaluative / Tone）",
                "question": "作者寫這篇文章的整體態度是什麼？",
                "options": [
                    "A. 批評飲料店的服務不好",
                    "B. 反對大家使用環保杯",
                    "C. 客觀介紹環保杯的好處與目前遇到的問題",
                    "D. 抱怨天氣太熱需要喝飲料",
                ],
                "answer": "C. 客觀介紹環保杯的好處與目前遇到的問題",
                "explanation": "文章先說明環保杯省錢又環保的優點，再用「可是／然而」客觀指出攜帶與清洗的不便及商店的改善方法。",
            },
        ],
    },
    "語料 2｜年輕人使用 AI 工具學習語言的趨勢（社群討論）": {
        "source": "台灣社群平台教育議題貼文改編",
        "text": (
            "近年來，越來越多大學生在學習外語時依賴人工智慧工具搜尋資料或修改作文。"
            "許多專家指出，透過科技輔助確實能大幅提升學習效率，讓學生隨時隨地練習對話。"
            "然而，如果過度仰賴電腦自動翻譯，反而會減少自己思考與表達的機會。"
            "因此，老師們呼籲年輕人應該把數位工具當作練習的夥伴，而不是完全取代自己的大腦。"
        ),
        "preset_quizzes": [
            {
                "tier": "第一層次｜字面訊息提取（Literal）",
                "question": "現在很多大學生常用 AI 電腦工具做哪兩件事？",
                "options": ["A. 玩遊戲和看電影", "B. 找資料和改作文", "C. 買東西和訂機票", "D. 聽音樂和拍照"],
                "answer": "B. 找資料和改作文",
                "explanation": "文章開頭指出大學生在學外語時常使用工具「搜尋資料或修改作文」。",
            },
            {
                "tier": "第二層次｜文意推論與因果判斷（Inferential）",
                "question": "如果學生太常依靠電腦自動翻譯，可能會發生什麼問題？",
                "options": [
                    "A. 電腦會很快壞掉",
                    "B. 自己思考和練習說話、寫字的機會會變少",
                    "C. 老師會給學生更高的分數",
                    "D. 上網的費用會變得很貴",
                ],
                "answer": "B. 自己思考和練習說話、寫字的機會會變少",
                "explanation": "文中指出「如果過度仰賴電腦自動翻譯，反而會減少自己思考與表達的機會」。",
            },
            {
                "tier": "第三層次｜語氣態度與主旨判讀（Evaluative / Tone）",
                "question": "老師們對學生使用 AI 學習工具的看法是哪一種？",
                "options": [
                    "A. 完全禁止學生使用電腦",
                    "B. 認為電腦比老師還重要",
                    "C. 贊成當作練習幫手，但不能完全不自己思考",
                    "D. 覺得只有工程師才需要學",
                ],
                "answer": "C. 贊成當作練習幫手，但不能完全不自己思考",
                "explanation": "最後一句「把數位工具當作練習的夥伴，而不是完全取代自己的大腦」點出了平衡使用的核心主旨。",
            },
        ],
    },
}


# ==============================================================================
# 4. 改寫與出題引擎（支援內建離線規則 + 選配 Gemini API）
# ==============================================================================
def rule_based_rewrite(text: str, target_level: int, lexicon: dict[str, int]) -> tuple[str, list[dict]]:
    """
    免 API Key 的規則降階改寫引擎：
    將超出 target_level 的詞彙依据 SIMPLIFICATION_RULES 替換為較低等級同義詞，
    並回傳改寫後文本與「替換對照紀錄」。
    """
    tokens = list(jieba.cut(text))
    rewritten_parts = []
    replacements = []
    seen_pairs = set()

    for tok in tokens:
        if is_non_chinese(tok):
            rewritten_parts.append(tok)
            continue

        tok_lvl = lexicon.get(tok, 99)
        if tok_lvl > target_level and tok in SIMPLIFICATION_RULES:
            sub_word, sub_lvl = SIMPLIFICATION_RULES[tok]
            rewritten_parts.append(sub_word)
            pair_key = (tok, sub_word)
            if pair_key not in seen_pairs:
                seen_pairs.add(pair_key)
                replacements.append(
                    {
                        "原超綱詞": tok,
                        "原 TBCL 等級": f"第 {tok_lvl} 級" if tok_lvl <= 5 else "課外高階詞",
                        "降階替換詞": sub_word,
                        "替換後等級": f"第 {sub_lvl} 級",
                    }
                )
        else:
            rewritten_parts.append(tok)

    return "".join(rewritten_parts), replacements


def generate_offline_quizzes(rewritten_text: str, target_level: int) -> list[dict]:
    """針對任意自訂貼上語料（未提供 API Key 時），生成結構化三層次閱讀題組框架。"""
    sentences = [s.strip() for s in re.split(r"[。！？!?]", rewritten_text) if len(s.strip()) >= 6]
    first_sent = sentences[0] if sentences else rewritten_text[:30]
    second_sent = sentences[1] if len(sentences) > 1 else first_sent

    return [
        {
            "tier": "第一層次｜字面訊息提取（Literal）",
            "question": f"根據文章開頭，下列哪一個敘述與「{first_sent[:18]}…」的內容一致？",
            "options": [
                f"A. {first_sent}（正確事實敘述）",
                "B. 文章完全沒有提到這件事",
                "C. 這是去年在國外發生的舊新聞",
                "D. 大家都不喜歡這個做法",
            ],
            "answer": f"A. {first_sent}（正確事實敘述）",
            "explanation": "本題檢測學生是否能從文章第一句直接找出關鍵事實（建議教師可依課堂重點微調干擾選項）。",
        },
        {
            "tier": "第二層次｜文意推論與因果判斷（Inferential）",
            "question": f"從文中「{second_sent[:20]}…」可以推論出什麼結果或原因？",
            "options": [
                "A. 這件事對日常生活帶來了具體的改變",
                "B. 沒有人願意嘗試這個新方法",
                "C. 這個問題已經完全消失了",
                "D. 只有小孩子才需要關心這個問題",
            ],
            "answer": "A. 這件事對日常生活帶來了具體的改變",
            "explanation": "本題引導學生連結上下文因果關係，理解事件背後的原因與影響。",
        },
        {
            "tier": "第三層次｜語氣態度與主旨判讀（Evaluative / Tone）",
            "question": f"這篇適合 TBCL 第 {target_level} 級的短文，主要想告訴讀者什麼？",
            "options": [
                "A. 介紹一個與生活相關的新現象，並說明它的優點或注意事項",
                "B. 嚴厲批評所有人的生活習慣",
                "C. 教大家怎麼寫電腦程式",
                "D. 廣告某一家特定的餐廳",
            ],
            "answer": "A. 介紹一個與生活相關的新現象，並說明它的優點或注意事項",
            "explanation": "本題訓練學生掌握全篇核心主旨與作者客觀說明的語氣。",
        },
    ]


def call_gemini_rewriter_and_quiz(
    api_key: str, text: str, target_level: int
) -> tuple[str | None, list[dict] | None, str | None]:
    """使用 Gemini API 進行自然語氣的 TBCL 降階改寫並生成三層次閱讀題組。"""
    url = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key={api_key.strip()}"
    prompt = f"""你是一位專精於「國教院臺灣華語文能力基準（TBCL）」的對外華語教材編寫專家。
請將以下真實台灣語料改寫為適合 **TBCL 第 {target_level} 級** 華語學習者閱讀與聽力測驗的短文（生詞超綱率控制在 5% 以內，保留台灣道地用語但將艱深書面語轉為自然口語短句），並設計 3 題三層次閱讀理解選擇題。

原始語料：
{text}

請嚴格以純 JSON 格式輸出（不要加 markdown 圍欄），結構如下：
{{
  "rewritten_text": "改寫後的繁體中文短文（約 100-180 字，語氣自然流暢）",
  "quizzes": [
    {{
      "tier": "第一層次｜字面訊息提取（Literal）",
      "question": "題目內容",
      "options": ["A. 選項1", "B. 選項2", "C. 選項3", "D. 選項4"],
      "answer": "正確選項完整文字（例如 B. 選項2）",
      "explanation": "簡短解析"
    }},
    {{
      "tier": "第二層次｜文意推論與因果判斷（Inferential）",
      "question": "題目內容",
      "options": ["A. 選項1", "B. 選項2", "C. 選項3", "D. 選項4"],
      "answer": "正確選項完整文字",
      "explanation": "簡短解析"
    }},
    {{
      "tier": "第三層次｜語氣態度與主旨判讀（Evaluative / Tone）",
      "question": "題目內容",
      "options": ["A. 選項1", "B. 選項2", "C. 選項3", "D. 選項4"],
      "answer": "正確選項完整文字",
      "explanation": "簡短解析"
    }}
  ]
}}"""

    try:
        resp = requests.post(
            url,
            json={"contents": [{"parts": [{"text": prompt}]}]},
            timeout=25,
        )
        resp.raise_for_status()
        data = resp.json()
        raw_reply = data["candidates"][0]["content"]["parts"][0]["text"].strip()
        # 清理可能的 ```json 標記
        raw_reply = re.sub(r"^```(?:json)?\s*|\s*```$", "", raw_reply, flags=re.MULTILINE).strip()
        parsed = json.loads(raw_reply)
        return parsed.get("rewritten_text"), parsed.get("quizzes"), None
    except Exception as e:
        return None, None, str(e)


# ==============================================================================
# 5. TTS 台灣華語聽力音檔與 Word 學習單匯出
# ==============================================================================
@st.cache_data(show_spinner=False)
def synthesize_tw_audio(text: str, slow_mode: bool = False) -> bytes | None:
    """使用 gTTS 生成台灣國語（zh-TW）MP3 聽力音檔。"""
    clean_text = text.strip()
    if not clean_text:
        return None
    try:
        tts = gTTS(text=clean_text, lang="zh-TW", slow=slow_mode)
        fp = io.BytesIO()
        tts.write_to_fp(fp)
        fp.seek(0)
        return fp.getvalue()
    except Exception:
        return None


def set_run_font(run, font_name="Microsoft JhengHei", size_pt=11, bold=False, color_rgb=None):
    run.font.name = font_name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), font_name)
    run.font.size = Pt(size_pt)
    run.bold = bold
    if color_rgb:
        run.font.color.rgb = RGBColor(*color_rgb)


def export_quiz_docx(
    target_level: int,
    rewritten_text: str,
    vocab_list: list[str],
    quizzes: list[dict],
) -> bytes:
    doc = Document()

    h = doc.add_paragraph()
    h.alignment = WD_ALIGN_PARAGRAPH.LEFT
    set_run_font(
        h.add_run(f"華語聽力與閱讀分級測驗單（TBCL 第 {target_level} 級基準）"),
        size_pt=15,
        bold=True,
        color_rgb=(15, 23, 42),
    )

    meta = doc.add_paragraph()
    set_run_font(
        meta.add_run("姓名：________________  日期：____ 年 __ 月 __ 日  得分：________"),
        size_pt=10,
        color_rgb=(71, 85, 105),
    )

    # 一、短文閱讀
    p1 = doc.add_paragraph()
    set_run_font(p1.add_run("一、分級短文（聽力／閱讀文本）"), size_pt=12, bold=True)
    p1_body = doc.add_paragraph()
    p1_body.paragraph_format.line_spacing = 1.6
    set_run_font(p1_body.add_run(rewritten_text), size_pt=11)

    # 二、重點詞彙提示
    if vocab_list:
        p2 = doc.add_paragraph()
        set_run_font(p2.add_run("二、重點詞彙提示（Key Vocabulary）"), size_pt=12, bold=True)
        p2_body = doc.add_paragraph()
        set_run_font(p2_body.add_run("、".join(vocab_list)), size_pt=10.5)

    # 三、三層次閱讀理解選擇題
    p3 = doc.add_paragraph()
    set_run_font(p3.add_run("三、閱讀理解測驗（請選出最適合的答案）"), size_pt=12, bold=True)

    for idx, q in enumerate(quizzes, start=1):
        qp = doc.add_paragraph()
        set_run_font(qp.add_run(f"{idx}. {q['question']}"), size_pt=11, bold=True)
        op = doc.add_paragraph()
        set_run_font(op.add_run("  " + "\n  ".join(q["options"])), size_pt=10.5)

    # 分頁附教師解答與命題層次解析
    doc.add_page_break()
    ha = doc.add_paragraph()
    set_run_font(ha.add_run("【教師用解答與三層次命題解析】"), size_pt=13, bold=True)

    for idx, q in enumerate(quizzes, start=1):
        ap = doc.add_paragraph()
        set_run_font(
            ap.add_run(
                f"第 {idx} 題〔{q['tier']}〕\n"
                f"✅ 正確答案：{q['answer']}\n"
                f"💡 教學解析：{q['explanation']}\n"
            ),
            size_pt=10.5,
        )

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()


# ==============================================================================
# 6. 初始化詞表與側邊欄設定
# ==============================================================================
tbcl_lexicon = get_tbcl_lexicon()
register_all_words(tbcl_lexicon)

with st.sidebar:
    st.markdown("### 🎯 1. 國教院 TBCL 目標基準設定")
    st.caption("依據臺灣華語文能力基準（TBCL）設定學生的目標閱讀與聽力等級。")

    target_tbcl_level = st.selectbox(
        "選擇目標 TBCL 等級（第 1–5 級）",
        options=[1, 2, 3, 4, 5],
        index=1,
        format_func=lambda lvl: {
            1: "TBCL 第 1 級（基礎級前段 · Novice）",
            2: "TBCL 第 2 級（基礎級中後段 · Novice High）",
            3: "TBCL 第 3 級（進階級 · Intermediate）",
            4: "TBCL 第 4 級（高階級 · Upper-Intermediate）",
            5: "TBCL 第 5 級（流利級 · Advanced）",
        }[lvl],
    )

    st.info(
        f"**目前篩選門檻：TBCL 第 {target_tbcl_level} 級**\n\n"
        f"✅ 第 1～{target_tbcl_level} 級詞彙 → **適齡已學詞**\n\n"
        f"⚠️ 第 {target_tbcl_level + 1} 級以上（或未收錄） → **超綱詞（將自動降階替換）**"
    )

    st.divider()
    st.markdown("### ✨ 2. 改寫與出題引擎模式")
    gemini_api_key = st.text_input(
        "Gemini API Key（選填）",
        type="password",
        placeholder="留空則使用內建離線降階規則引擎",
        help="填入 Google AI Studio 免費 Gemini API Key 後，系統可進行全句流暢改寫並針對任意文章自動生成全新三層次選擇題。",
    )
    if gemini_api_key.strip():
        st.success("已啟用 Gemini AI 深度改寫與自動出題引擎")
    else:
        st.caption("目前模式：**內建離線規則降階引擎**（免金鑰直接運行）")

    st.divider()
    st.markdown("### 🔗 外部權威基準查詢")
    st.markdown("- [國教院 COCT 詞表與基準查詢 ↗](https://coct.naer.edu.tw/)")
    st.markdown("- [ToneOZ 奧茲華語拼音字型 ↗](https://toneoz.com/)")


# ==============================================================================
# 7. 主畫面與語料載入
# ==============================================================================
c_head, c_tag = st.columns([4, 1])
with c_head:
    st.title("🎧 TBCL 分級真實語料改寫與「聽讀測驗」生成器")
    st.caption(
        "TBCL Graded Text Rewriter & Audio Quiz Builder · 超綱詞診斷 × 降階改寫 × 三層次閱讀題 × TTS 聽力"
    )
with c_tag:
    st.markdown(
        '<div style="text-align:right; padding-top:0.8rem;">'
        '<span style="background:#FFE4E6; color:#FF4B4B; padding:4px 10px; border-radius:6px; font-family:monospace; font-size:0.8rem; font-weight:600;">'
        'TOOL #07 · Streamlit</span></div>',
        unsafe_allow_html=True,
    )

if "raw_corpus_text" not in st.session_state:
    default_key = "語料 1｜台灣超商與手搖飲「自備環保杯」生活新聞"
    st.session_state["raw_corpus_text"] = SAMPLE_CORPUS[default_key]["text"]
    st.session_state["active_preset_key"] = default_key

p_cols = st.columns([1.1, 1.7, 1.7, 0.8])
with p_cols[0]:
    st.markdown("**快速載入台灣真實語料：**")
with p_cols[1]:
    if st.button("載入語料 1：超商自備環保杯新聞", use_container_width=True):
        k = "語料 1｜台灣超商與手搖飲「自備環保杯」生活新聞"
        st.session_state["raw_corpus_text"] = SAMPLE_CORPUS[k]["text"]
        st.session_state["active_preset_key"] = k
        st.session_state.pop("ai_result_cache", None)
with p_cols[2]:
    if st.button("載入語料 2：年輕人用 AI 學語言", use_container_width=True):
        k = "語料 2｜年輕人使用 AI 工具學習語言的趨勢（社群討論）"
        st.session_state["raw_corpus_text"] = SAMPLE_CORPUS[k]["text"]
        st.session_state["active_preset_key"] = k
        st.session_state.pop("ai_result_cache", None)
with p_cols[3]:
    if st.button("清空", use_container_width=True):
        st.session_state["raw_corpus_text"] = ""
        st.session_state["active_preset_key"] = None
        st.session_state.pop("ai_result_cache", None)

raw_input = st.text_area(
    "貼上台灣新聞、Threads / 社群貼文或真實生活語料：",
    key="raw_corpus_text",
    height=135,
    placeholder="請在此貼上真實華語文章段落...",
)

# 若貼入自訂新文章，自動解除範例題組綁定
if (
    st.session_state.get("active_preset_key")
    and raw_input.strip() != SAMPLE_CORPUS[st.session_state["active_preset_key"]]["text"].strip()
):
    st.session_state["active_preset_key"] = None


# ==============================================================================
# 8. 分析原始語料超綱率 + 執行降階改寫
# ==============================================================================
def analyze_tbcl_coverage(text: str, threshold_lvl: int) -> tuple[str, float, list[str]]:
    tokens = list(jieba.cut(text))
    html_parts = []
    total_cn = 0
    within_cn = 0
    over_words = []

    for tok in tokens:
        if is_non_chinese(tok):
            html_parts.append(html.escape(tok).replace("\n", "<br>"))
            continue

        total_cn += 1
        lvl = tbcl_lexicon.get(tok)
        if lvl is not None and lvl <= threshold_lvl:
            within_cn += 1
            html_parts.append(
                f'<span class="tok-ok" title="TBCL 第 {lvl} 級">{html.escape(tok)}</span>'
            )
        elif lvl is not None and lvl > threshold_lvl:
            over_words.append(tok)
            html_parts.append(
                f'<span class="tok-over" title="超綱詞：TBCL 第 {lvl} 級">{html.escape(tok)}</span>'
            )
        else:
            over_words.append(tok)
            html_parts.append(
                f'<span class="tok-unlisted" title="超綱詞：TBCL 詞表外高階/專有名詞">{html.escape(tok)}</span>'
            )

    coverage = (within_cn / total_cn * 100) if total_cn > 0 else 0.0
    unique_over = list(dict.fromkeys(over_words))
    return "".join(html_parts), coverage, unique_over


if raw_input.strip():
    orig_html, orig_cov, orig_over_list = analyze_tbcl_coverage(raw_input, target_tbcl_level)

    # 執行改寫（優先使用 Gemini API；若未填 Key 則執行內建規則降階）
    rewritten_text, replacement_logs = rule_based_rewrite(raw_input, target_tbcl_level, tbcl_lexicon)
    active_quizzes = (
        SAMPLE_CORPUS[st.session_state["active_preset_key"]]["preset_quizzes"]
        if st.session_state.get("active_preset_key")
        else generate_offline_quizzes(rewritten_text, target_tbcl_level)
    )

    if gemini_api_key.strip():
        cache_key = f"{target_tbcl_level}::{raw_input.strip()}"
        if st.session_state.get("ai_cache_key") != cache_key:
            with st.spinner("正在透過 Gemini AI 進行 TBCL 分級改寫並生成三層次閱讀題組..."):
                ai_text, ai_quizzes, ai_err = call_gemini_rewriter_and_quiz(
                    gemini_api_key, raw_input, target_tbcl_level
                )
                if ai_text and ai_quizzes:
                    st.session_state["ai_cache_key"] = cache_key
                    st.session_state["ai_rewritten"] = ai_text
                    st.session_state["ai_quizzes"] = ai_quizzes
                elif ai_err:
                    st.warning(f"Gemini API 呼叫異常，已自動切換為內建離線規則改寫（錯誤訊息：{ai_err}）")

        if st.session_state.get("ai_cache_key") == cache_key:
            rewritten_text = st.session_state["ai_rewritten"]
            active_quizzes = st.session_state["ai_quizzes"]

    # 計算改寫後的 TBCL 適齡覆蓋率
    _, new_cov, remaining_over = analyze_tbcl_coverage(rewritten_text, target_tbcl_level)

    st.divider()

    # 難度對比 KPI 指標
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("原文適齡詞覆蓋率", f"{orig_cov:.1f}%", delta=f"超綱詞 {100 - orig_cov:.1f}%", delta_color="off")
    k2.metric(
        "改寫後適齡詞覆蓋率",
        f"{new_cov:.1f}%",
        delta=f"+{new_cov - orig_cov:.1f}% 難度下降" if new_cov > orig_cov else "已符合目標等級",
    )
    k3.metric("目標基準等級", f"TBCL 第 {target_tbcl_level} 級")
    k4.metric("自動出題數量", f"{len(active_quizzes)} 題（三層次）")

    # ==========================================================================
    # 9. 三大功能分頁：分級改寫對照 / 聽力音檔生成 / 三層次閱讀測驗與匯出
    # ==========================================================================
    t_rewrite, t_audio, t_quiz = st.tabs(
        [
            "1️⃣ 原文 vs. TBCL 降階改寫對照",
            "2️⃣ TTS 台灣華語聽力音檔生成",
            "3️⃣ 三層次閱讀理解題組 & 學習單匯出",
        ]
    )

    with t_rewrite:
        c_orig, c_new = st.columns(2, gap="large")
        with c_orig:
            st.subheader("原始真實語料（超綱詞高亮標示）")
            st.caption("黃底：高於目標 TBCL 等級之詞彙 ｜ 紅底：詞表外高階/專有名詞")
            st.markdown(f'<div class="reader-box">{orig_html}</div>', unsafe_allow_html=True)

        with c_new:
            st.subheader(f"TBCL 第 {target_tbcl_level} 級降階改寫版（可直接微調）")
            st.caption("已將艱深書面詞替換為目標等級常見詞，控制生詞率以降低閱讀焦慮：")
            edited_rewritten = st.text_area(
                "改寫文本編輯區（修改後將同步更新至聽力音檔與學習單）：",
                value=rewritten_text,
                height=195,
                label_visibility="collapsed",
            )
            rewritten_text = edited_rewritten

        if replacement_logs:
            st.markdown("**🔄 本次自動詞彙降階替換明細：**")
            st.dataframe(pd.DataFrame(replacement_logs), use_container_width=True, hide_index=True)

    with t_audio:
        st.subheader("台灣華語（zh-TW）即時聽力測驗音檔")
        st.caption("系統自動將改寫後的分級短文轉為自然國語發音 MP3，提供「正常語速」與「慢速教學版」供課堂播放或下載。")

        aud_col1, aud_col2 = st.columns(2, gap="large")
        with aud_col1:
            st.markdown("#### 🔊 版本 A：自然正常語速（測驗標準版）")
            normal_mp3 = synthesize_tw_audio(rewritten_text, slow_mode=False)
            if normal_mp3:
                st.audio(normal_mp3, format="audio/mp3")
                st.download_button(
                    label="📥 下載正常語速 MP3 音檔",
                    data=normal_mp3,
                    file_name=f"TBCL_L{target_tbcl_level}_聽力測驗_正常語速.mp3",
                    mime="audio/mp3",
                    use_container_width=True,
                )
            else:
                st.error("語音合成暫時無法連線，請稍後再試。")

        with aud_col2:
            st.markdown("#### 🐢 版本 B：放慢清晰語速（初學跟讀／聽寫版）")
            slow_mp3 = synthesize_tw_audio(rewritten_text, slow_mode=True)
            if slow_mp3:
                st.audio(slow_mp3, format="audio/mp3")
                st.download_button(
                    label="📥 下載慢速教學 MP3 音檔",
                    data=slow_mp3,
                    file_name=f"TBCL_L{target_tbcl_level}_聽力測驗_慢速版.mp3",
                    mime="audio/mp3",
                    use_container_width=True,
                )

    with t_quiz:
        st.subheader("三層次閱讀理解題組（字面訊息 → 文意推論 → 語氣態度）")

        # 匯出 Word 學習單按鈕
        docx_bytes = export_quiz_docx(
            target_level=target_tbcl_level,
            rewritten_text=rewritten_text,
            vocab_list=remaining_over[:10],
            quizzes=active_quizzes,
        )
        st.download_button(
            label="📥 下載完整「聽讀測驗學習單 (.docx)」— 含短文、三層次題組與教師解析",
            data=docx_bytes,
            file_name=f"TBCL_L{target_tbcl_level}_聽讀測驗學習單.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            type="primary",
        )

        st.divider()

        for idx, q in enumerate(active_quizzes, start=1):
            st.markdown(
                f"""
                <div class="quiz-card">
                  <div style="font-size:0.78rem; font-weight:700; color:#4F46E5; margin-bottom:4px;">
                    {html.escape(q['tier'])}
                  </div>
                  <div style="font-size:1.02rem; font-weight:700; color:#0F172A; margin-bottom:8px;">
                    {idx}. {html.escape(q['question'])}
                  </div>
                </div>
                """,
                unsafe_allow_html=True,
            )
            st.radio(
                f"第 {idx} 題互動試答：",
                options=q["options"],
                key=f"quiz_radio_{idx}",
                index=None,
            )
            with st.expander(f"查看第 {idx} 題正確答案與命題解析"):
                st.success(f"**正確答案：** {q['answer']}")
                st.write(f"**命題解析：** {q['explanation']}")
else:
    st.warning("請在上方輸入框貼上一段真實中文語料，系統將自動執行 TBCL 分級診斷、改寫與聽讀出題。")
