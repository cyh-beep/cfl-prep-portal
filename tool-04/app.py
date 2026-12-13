import html
import io
import re
from collections import Counter

import jieba
import pandas as pd
import streamlit as st

# ==============================================================================
# 1. 頁面基本設定與樣式微調
# ==============================================================================
st.set_page_config(
    page_title="工具 04｜教材超綱詞比對資料庫",
    page_icon="📊",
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
    .text-display-box {
        background-color: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 14px;
        padding: 1.25rem 1.4rem;
        line-height: 2.25;
        font-size: 1.08rem;
        color: #1E293B;
        box-shadow: 0 1px 3px rgba(15, 23, 42, 0.04);
    }
    .tok-known {
        display: inline-block;
        padding: 1px 4px;
        margin: 0 1px;
        border-radius: 5px;
        color: #334155;
        transition: background-color 0.15s;
    }
    .tok-known:hover {
        background-color: #F1F5F9;
    }
    .tok-oos-future {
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
    .tok-oos-external {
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
    .legend-dot {
        display: inline-block;
        width: 10px;
        height: 10px;
        border-radius: 3px;
        margin-right: 5px;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


# ==============================================================================
# 2. 內建《當代中文課程》核心分級詞庫（支援擴充上傳自訂 CSV/Excel）
# ==============================================================================
@st.cache_data
def get_builtin_vocab_df() -> pd.DataFrame:
    """
    建立《當代中文課程》第一至四冊核心教學詞彙庫（含冊、課、詞性與拼音）。
    格式：(詞彙, 冊, 課, 詞性, 拼音)
    """
    raw_entries = [
        # --- 第一冊 (Book 1) ---
        ("你", 1, 1, "Pr", "nǐ"), ("好", 1, 1, "Vs", "hǎo"), ("我", 1, 1, "Pr", "wǒ"),
        ("是", 1, 1, "V", "shì"), ("老師", 1, 1, "N", "lǎoshī"), ("學生", 1, 1, "N", "xuésheng"),
        ("嗎", 1, 1, "Ptc", "ma"), ("呢", 1, 1, "Ptc", "ne"), ("不", 1, 1, "Adv", "bù"),
        ("叫", 1, 1, "V", "jiào"), ("什麼", 1, 1, "Pr", "shénme"), ("名字", 1, 1, "N", "míngzi"),
        ("台灣", 1, 1, "N", "Táiwān"), ("臺灣", 1, 1, "N", "Táiwān"), ("人", 1, 1, "N", "rén"),
        ("美國", 1, 1, "N", "Měiguó"), ("哪", 1, 1, "Det", "nǎ"), ("國", 1, 1, "N", "guó"),
        ("他", 1, 1, "Pr", "tā"), ("她", 1, 1, "Pr", "tā"), ("也", 1, 1, "Adv", "yě"),
        ("很", 1, 1, "Adv", "hěn"), ("高興", 1, 1, "Vs", "gāoxìng"), ("認識", 1, 1, "V", "rènshi"),
        ("請問", 1, 1, "V", "qǐngwèn"), ("貴姓", 1, 1, "N", "guìxìng"), ("姓", 1, 1, "V", "xìng"),
        ("小姐", 1, 1, "N", "xiǎojiě"), ("先生", 1, 1, "N", "xiānsheng"),

        ("家", 1, 2, "N", "jiā"), ("有", 1, 2, "V", "yǒu"), ("幾", 1, 2, "Det", "jǐ"),
        ("個", 1, 2, "M", "ge"), ("口", 1, 2, "M", "kǒu"), ("爸爸", 1, 2, "N", "bàba"),
        ("媽媽", 1, 2, "N", "māma"), ("哥哥", 1, 2, "N", "gēge"), ("姐姐", 1, 2, "N", "jiějie"),
        ("弟弟", 1, 2, "N", "dìdi"), ("妹妹", 1, 2, "N", "mèimei"), ("和", 1, 2, "Conj", "hàn"),
        ("誰", 1, 2, "Pr", "shéi"), ("照片", 1, 2, "N", "zhàopiàn"), ("這", 1, 2, "Det", "zhè"),
        ("那", 1, 2, "Det", "nà"), ("的", 1, 2, "Ptc", "de"), ("男朋友", 1, 2, "N", "nánpéngyou"),
        ("女朋友", 1, 2, "N", "nǚpéngyou"), ("漂亮", 1, 2, "Vs", "piàoliang"), ("帥", 1, 2, "Vs", "shuài"),
        ("可愛", 1, 2, "Vs", "kě'ài"), ("狗", 1, 2, "N", "gǒu"), ("貓", 1, 2, "N", "māo"),
        ("兩", 1, 2, "Num", "liǎng"), ("沒", 1, 2, "Adv", "méi"), ("沒有", 1, 2, "V", "méiyǒu"),
        ("一", 1, 2, "Num", "yī"), ("二", 1, 2, "Num", "èr"), ("三", 1, 2, "Num", "sān"),
        ("四", 1, 2, "Num", "sì"), ("五", 1, 2, "Num", "wǔ"), ("六", 1, 2, "Num", "liù"),
        ("七", 1, 2, "Num", "qī"), ("八", 1, 2, "Num", "bā"), ("九", 1, 2, "Num", "jiǔ"),
        ("十", 1, 2, "Num", "shí"),

        ("週末", 1, 3, "N", "zhōumò"), ("喜歡", 1, 3, "V", "xǐhuan"), ("做", 1, 3, "V", "zuò"),
        ("看", 1, 3, "V", "kàn"), ("電影", 1, 3, "N", "diànyǐng"), ("聽", 1, 3, "V", "tīng"),
        ("音樂", 1, 3, "N", "yīnyuè"), ("運動", 1, 3, "V/N", "yùndòng"), ("打", 1, 3, "V", "dǎ"),
        ("籃球", 1, 3, "N", "lánqiú"), ("網球", 1, 3, "N", "wǎngqiú"), ("游泳", 1, 3, "V-O", "yóuyǒng"),
        ("爬山", 1, 3, "V-O", "páshān"), ("去", 1, 3, "V", "qù"), ("咖啡店", 1, 3, "N", "kāfēidiàn"),
        ("喝", 1, 3, "V", "hē"), ("咖啡", 1, 3, "N", "kāfēi"), ("茶", 1, 3, "N", "chá"),
        ("聊天", 1, 3, "V-O", "liáotiān"), ("覺得", 1, 3, "V", "juéde"), ("意思", 1, 3, "N", "yìsi"),
        ("有意思", 1, 3, "Vs", "yǒuyìsi"), ("常常", 1, 3, "Adv", "chángcháng"), ("可是", 1, 3, "Conj", "kěshì"),
        ("因為", 1, 3, "Conj", "yīnwèi"), ("所以", 1, 3, "Conj", "suǒyǐ"), ("一起", 1, 3, "Adv", "yìqǐ"),
        ("吧", 1, 3, "Ptc", "ba"), ("書", 1, 3, "N", "shū"), ("看書", 1, 3, "V-O", "kànshū"),

        ("買", 1, 4, "V", "mǎi"), ("東西", 1, 4, "N", "dōngxi"), ("多少", 1, 4, "Pr", "duōshao"),
        ("錢", 1, 4, "N", "qián"), ("塊", 1, 4, "M", "kuài"), ("百", 1, 4, "Num", "bǎi"),
        ("千", 1, 4, "Num", "qiān"), ("萬", 1, 4, "Num", "wàn"), ("一共", 1, 4, "Adv", "yígòng"),
        ("太", 1, 4, "Adv", "tài"), ("貴", 1, 4, "Vs", "guì"), ("便宜", 1, 4, "Vs", "piányi"),
        ("一點", 1, 4, "Adv", "yìdiǎn"), ("可以", 1, 4, "Vaux", "kěyǐ"), ("試穿", 1, 4, "V", "shìchuān"),
        ("件", 1, 4, "M", "jiàn"), ("衣服", 1, 4, "N", "yīfu"), ("顏色", 1, 4, "N", "yánsè"),
        ("紅色", 1, 4, "N", "hóngsè"), ("白色", 1, 4, "N", "báisè"), ("黑色", 1, 4, "N", "hēisè"),
        ("藍色", 1, 4, "N", "lánsè"), ("大", 1, 4, "Vs", "dà"), ("小", 1, 4, "Vs", "xiǎo"),
        ("剛好", 1, 4, "Vs", "gānghǎo"), ("刷卡", 1, 4, "V-O", "shuākǎ"), ("付錢", 1, 4, "V-O", "fùqián"),
        ("現金", 1, 4, "N", "xiànjīn"), ("老闆", 1, 4, "N", "lǎobǎn"), ("歡迎", 1, 4, "V", "huānyíng"),

        ("吃", 1, 5, "V", "chī"), ("飯", 1, 5, "N", "fàn"), ("吃飯", 1, 5, "V-O", "chīfàn"),
        ("菜", 1, 5, "N", "cài"), ("牛肉麵", 1, 5, "N", "niúròumiàn"), ("小籠包", 1, 5, "N", "xiǎolóngbāo"),
        ("餃子", 1, 5, "N", "jiǎozi"), ("炒飯", 1, 5, "N", "chǎofàn"), ("湯", 1, 5, "N", "tāng"),
        ("好吃", 1, 5, "Vs", "hǎochī"), ("好喝", 1, 5, "Vs", "hǎohē"), ("辣", 1, 5, "Vs", "là"),
        ("甜", 1, 5, "Vs", "tián"), ("酸", 1, 5, "Vs", "suān"), ("鹹", 1, 5, "Vs", "xián"),
        ("餓", 1, 5, "Vs", "è"), ("渴", 1, 5, "Vs", "kě"), ("點菜", 1, 5, "V-O", "diǎncài"),
        ("菜單", 1, 5, "N", "càidān"), ("碗", 1, 5, "M/N", "wǎn"), ("盤", 1, 5, "M", "pán"),
        ("杯", 1, 5, "M", "bēi"), ("服務生", 1, 5, "N", "fúwùshēng"), ("推薦", 1, 5, "V", "tuījiàn"),
        ("特色", 1, 5, "N", "tèsè"), ("素食", 1, 5, "N", "sùshí"), ("飽", 1, 5, "Vs", "bǎo"),
        ("結帳", 1, 5, "V-O", "jiézhàng"), ("水", 1, 5, "N", "shuǐ"),

        ("在", 1, 6, "V/Prep", "zài"), ("哪裡", 1, 6, "Pr", "nǎlǐ"), ("學校", 1, 6, "N", "xuéxiào"),
        ("圖書館", 1, 6, "N", "túshūguǎn"), ("宿舍", 1, 6, "N", "sùshè"), ("教室", 1, 6, "N", "jiàoshì"),
        ("辦公室", 1, 6, "N", "bàngōngshì"), ("餐廳", 1, 6, "N", "cāntīng"), ("便利商店", 1, 6, "N", "biànlì shāngdiàn"),
        ("銀行", 1, 6, "N", "yínháng"), ("郵局", 1, 6, "N", "yóujú"), ("車站", 1, 6, "N", "chēzhàn"),
        ("捷運站", 1, 6, "N", "jiéyùnzhàn"), ("前面", 1, 6, "N", "qiánmiàn"), ("後面", 1, 6, "N", "hòumiàn"),
        ("左邊", 1, 6, "N", "zuǒbiān"), ("右邊", 1, 6, "N", "yòubiān"), ("裡面", 1, 6, "N", "lǐmiàn"),
        ("外面", 1, 6, "N", "wàimiàn"), ("上面", 1, 6, "N", "shàngmiàn"), ("下面", 1, 6, "N", "xiàmiàn"),
        ("旁邊", 1, 6, "N", "pángbiān"), ("對面", 1, 6, "N", "duìmiàn"), ("中間", 1, 6, "N", "zhōngjiān"),
        ("找", 1, 6, "V", "zhǎo"), ("樓", 1, 6, "N", "lóu"), ("層", 1, 6, "M", "céng"),

        ("點", 1, 7, "M", "diǎn"), ("分", 1, 7, "M", "fēn"), ("半", 1, 7, "Num", "bàn"),
        ("現在", 1, 7, "N", "xiànzài"), ("時候", 1, 7, "N", "shíhou"), ("早上", 1, 7, "N", "zǎoshang"),
        ("上午", 1, 7, "N", "shàngwǔ"), ("中午", 1, 7, "N", "zhōngwǔ"), ("下午", 1, 7, "N", "xiàwǔ"),
        ("晚上", 1, 7, "N", "wǎnshang"), ("今天", 1, 7, "N", "jīntiān"), ("明天", 1, 7, "N", "míngtiān"),
        ("昨天", 1, 7, "N", "zuótiān"), ("星期", 1, 7, "N", "xīngqí"), ("上課", 1, 7, "V-O", "shàngkè"),
        ("下課", 1, 7, "V-O", "xiàkè"), ("起床", 1, 7, "V-O", "qǐchuáng"), ("睡覺", 1, 7, "V-O", "shuìjiào"),
        ("工作", 1, 7, "V/N", "gōngzuò"), ("忙", 1, 7, "Vs", "máng"), ("累", 1, 7, "Vs", "lèi"),
        ("方便", 1, 7, "Vs", "fāngbiàn"), ("坐", 1, 7, "V", "zuò"), ("捷運", 1, 7, "N", "jiéyùn"),
        ("公車", 1, 7, "N", "gōngchē"), ("走路", 1, 7, "V-O", "zǒulù"), ("分鐘", 1, 7, "M", "fēnzhōng"),
        ("小時", 1, 7, "N", "xiǎoshí"), ("每天", 1, 7, "Det", "měitiān"),

        ("飛機", 1, 8, "N", "fēijī"), ("高鐵", 1, 8, "N", "gāotiě"), ("火車", 1, 8, "N", "huǒchē"),
        ("計程車", 1, 8, "N", "jìchéngchē"), ("騎", 1, 8, "V", "qí"), ("腳踏車", 1, 8, "N", "jiǎotàchē"),
        ("機車", 1, 8, "N", "jīchē"), ("開車", 1, 8, "V-O", "kāichē"), ("怎麼", 1, 8, "Adv", "zěnme"),
        ("走", 1, 8, "V", "zǒu"), ("到", 1, 8, "V", "dào"), ("從", 1, 8, "Prep", "cóng"),
        ("離", 1, 8, "Prep", "lí"), ("遠", 1, 8, "Vs", "yuǎn"), ("近", 1, 8, "Vs", "jìn"),
        ("快", 1, 8, "Vs", "kuài"), ("慢", 1, 8, "Vs", "màn"), ("路", 1, 8, "N", "lù"),
        ("街", 1, 8, "N", "jiē"), ("路口", 1, 8, "N", "lùkǒu"), ("往", 1, 8, "Prep", "wǎng"),
        ("一直", 1, 8, "Adv", "yìzhí"), ("左轉", 1, 8, "V", "zuǒzhuǎn"), ("右轉", 1, 8, "V", "yòuzhuǎn"),
        ("過", 1, 8, "V", "guò"), ("馬路", 1, 8, "N", "mǎlù"), ("紅綠燈", 1, 8, "N", "hónglǜdēng"),

        ("放假", 1, 9, "V-O", "fàngjià"), ("旅行", 1, 9, "V/N", "lǚxíng"), ("計畫", 1, 9, "V/N", "jìhuà"),
        ("準備", 1, 9, "V", "zhǔnbèi"), ("護照", 1, 9, "N", "hùzhào"), ("機票", 1, 9, "N", "jīpiào"),
        ("行李", 1, 9, "N", "xíngli"), ("飯店", 1, 9, "N", "fàndiàn"), ("訂", 1, 9, "V", "dìng"),
        ("房間", 1, 9, "N", "fángjiān"), ("風景", 1, 9, "N", "fēngjǐng"), ("海邊", 1, 9, "N", "hǎibiān"),
        ("山上", 1, 9, "N", "shānshàng"), ("拍照", 1, 9, "V-O", "pāizhào"), ("手機", 1, 9, "N", "shǒujī"),
        ("網路", 1, 9, "N", "wǎnglù"), ("寄", 1, 9, "V", "jì"), ("明信片", 1, 9, "N", "míngxìnpiàn"),
        ("禮物", 1, 9, "N", "lǐwù"), ("玩", 1, 9, "V", "wán"), ("愉快", 1, 9, "Vs", "yúkuài"),
        ("希望", 1, 9, "V", "xīwàng"), ("一定", 1, 9, "Adv", "yídìng"),

        ("打算", 1, 10, "V/N", "dǎsuàn"), ("畢業", 1, 10, "V-O", "bìyè"), ("以後", 1, 10, "N", "yǐhòu"),
        ("留學", 1, 10, "V-O", "liúxué"), ("申請", 1, 10, "V", "shēnqǐng"), ("大學", 1, 10, "N", "dàxué"),
        ("研究所", 1, 10, "N", "yánjiùsuǒ"), ("專業", 1, 10, "N", "zhuānyè"), ("經濟", 1, 10, "N", "jīngjì"),
        ("法律", 1, 10, "N", "fǎlǜ"), ("資訊", 1, 10, "N", "zīxùn"), ("設計", 1, 10, "V/N", "shèjì"),
        ("歷史", 1, 10, "N", "lìshǐ"), ("文學", 1, 10, "N", "wénxué"), ("興趣", 1, 10, "N", "xìngqù"),
        ("將來", 1, 10, "N", "jiānglái"), ("當", 1, 10, "V", "dāng"), ("工程師", 1, 10, "N", "gōngchéngshī"),
        ("醫生", 1, 10, "N", "yīshēng"), ("律師", 1, 10, "N", "lǜshī"), ("記者", 1, 10, "N", "jìzhě"),
        ("決定", 1, 10, "V/N", "juédìng"), ("父母", 1, 10, "N", "fùmǔ"), ("支持", 1, 10, "V", "zhīchí"),

        ("經驗", 1, 11, "N", "jīngyàn"), ("臭豆腐", 1, 11, "N", "chòudòufu"), ("珍珠奶茶", 1, 11, "N", "zhēnzhū nǎichá"),
        ("夜市", 1, 11, "N", "yèshì"), ("傳統", 1, 11, "Vs/N", "chuántǒng"), ("文化", 1, 11, "N", "wénhuà"),
        ("書法", 1, 11, "N", "shūfǎ"), ("太極拳", 1, 11, "N", "tàijíquán"), ("參觀", 1, 11, "V", "cānguān"),
        ("故宮", 1, 11, "N", "Gùgōng"), ("博物館", 1, 11, "N", "bówùguǎn"), ("特別", 1, 11, "Adv/Vs", "tèbié"),
        ("習慣", 1, 11, "V/N", "xíguàn"), ("剛開始", 1, 11, "Adv", "gāng kāishǐ"), ("後來", 1, 11, "Adv", "hòulái"),
        ("慢慢", 1, 11, "Adv", "mànmàn"), ("適應", 1, 11, "V", "shìyìng"),

        ("生病", 1, 12, "V-O", "shēngbìng"), ("感冒", 1, 12, "V-O/N", "gǎnmào"), ("發燒", 1, 12, "V-O", "fāshāo"),
        ("頭痛", 1, 12, "Vs", "tóutòng"), ("肚子痛", 1, 12, "Vs", "dùzitòng"), ("咳嗽", 1, 12, "V", "késòu"),
        ("舒服", 1, 12, "Vs", "shūfu"), ("看醫生", 1, 12, "V-O", "kànyīshēng"), ("醫院", 1, 12, "N", "yīyuàn"),
        ("診所", 1, 12, "N", "zhěnsuǒ"), ("掛號", 1, 12, "V-O", "guàhào"), ("檢查", 1, 12, "V", "jiǎnchá"),
        ("吃藥", 1, 12, "V-O", "chīyào"), ("休息", 1, 12, "V", "xiūxi"), ("照顧", 1, 12, "V", "zhàogù"),
        ("健康", 1, 12, "Vs/N", "jiànkāng"), ("重要", 1, 12, "Vs", "zhòngyào"),

        ("天氣", 1, 13, "N", "tiānqì"), ("春天", 1, 13, "N", "chūntiān"), ("夏天", 1, 13, "N", "xiàtiān"),
        ("秋天", 1, 13, "N", "qiūtiān"), ("冬天", 1, 13, "N", "dōngtiān"), ("冷", 1, 13, "Vs", "lěng"),
        ("熱", 1, 13, "Vs", "rè"), ("涼快", 1, 13, "Vs", "liángkuai"), ("暖和", 1, 13, "Vs", "nuǎnhuo"),
        ("下雨", 1, 13, "V-O", "xiàyǔ"), ("晴天", 1, 13, "N", "qíngtiān"), ("颱風", 1, 13, "N", "táifēng"),
        ("溫度", 1, 13, "N", "wēndù"), ("傘", 1, 13, "N", "sǎn"), ("帶", 1, 13, "V", "dài"),
        ("記得", 1, 13, "V", "jìde"), ("忘記", 1, 13, "V", "wàngjì"), ("季節", 1, 13, "N", "jìjié"),

        ("搬家", 1, 14, "V-O", "bānjiā"), ("租", 1, 14, "V", "zū"), ("房子", 1, 14, "N", "fángzi"),
        ("公寓", 1, 14, "N", "gōngyù"), ("套房", 1, 14, "N", "tàofáng"), ("房東", 1, 14, "N", "fángdōng"),
        ("房租", 1, 14, "N", "fángzū"), ("客廳", 1, 14, "N", "kètīng"), ("廚房", 1, 14, "N", "chúfáng"),
        ("浴室", 1, 14, "N", "yùshì"), ("陽台", 1, 14, "N", "yángtái"), ("家具", 1, 14, "N", "jiājù"),
        ("冰箱", 1, 14, "N", "bīngxiāng"), ("洗衣機", 1, 14, "N", "xǐyījī"), ("冷氣", 1, 14, "N", "lěngqì"),
        ("簽約", 1, 14, "V-O", "qiānyuē"), ("滿意", 1, 14, "Vs", "mǎnyì"), ("鄰居", 1, 14, "N", "línjū"),

        ("過年", 1, 15, "V-O", "guònián"), ("春節", 1, 15, "N", "Chūnjié"), ("中秋節", 1, 15, "N", "Zhōngqiūjié"),
        ("端午節", 1, 15, "N", "Duānwǔjié"), ("節日", 1, 15, "N", "jiérì"), ("紅包", 1, 15, "N", "hóngbāo"),
        ("團圓飯", 1, 15, "N", "tuányuánfàn"), ("月餅", 1, 15, "N", "yuèbǐng"), ("粽子", 1, 15, "N", "zòngzi"),
        ("熱鬧", 1, 15, "Vs", "rènao"), ("祝福", 1, 15, "V/N", "zhùfú"), ("習俗", 1, 15, "N", "xísú"),

        # --- 第二冊 (Book 2) ---
        ("起來", 2, 1, "Ptc", "qǐlái"), ("社區", 2, 1, "N", "shèqū"), ("環境", 2, 1, "N", "huánjìng"),
        ("安靜", 2, 1, "Vs", "ānjìng"), ("吵", 2, 1, "Vs", "chǎo"), ("交通", 2, 1, "N", "jiāotōng"),
        ("便利", 2, 1, "Vs", "biànlì"), ("附近", 2, 1, "N", "fùjìn"), ("公園", 2, 1, "N", "gōngyuán"),
        ("超市", 2, 1, "N", "chāoshì"), ("市場", 2, 1, "N", "shìchǎng"), ("散步", 2, 1, "V-O", "sànbù"),
        ("空氣", 2, 1, "N", "kōngqì"), ("新鮮", 2, 1, "Vs", "xīnxiān"), ("適合", 2, 1, "V", "shìhé"),
        ("選擇", 2, 1, "V/N", "xuǎnzé"), ("比較", 2, 1, "Adv/V", "bǐjiào"), ("優點", 2, 1, "N", "yōudiǎn"),
        ("缺點", 2, 1, "N", "quēdiǎn"),

        ("越來越", 2, 2, "Adv", "yuèláiyuè"), ("變化", 2, 2, "V/N", "biànhuà"), ("進步", 2, 2, "V/N", "jìnbù"),
        ("努力", 2, 2, "Vs", "nǔlì"), ("複習", 2, 2, "V", "fùxí"), ("預習", 2, 2, "V", "yùxí"),
        ("練習", 2, 2, "V/N", "liànxí"), ("發音", 2, 2, "V-O/N", "fāyīn"), ("聲調", 2, 2, "N", "shēngdiào"),
        ("語法", 2, 2, "N", "yǔfǎ"), ("漢字", 2, 2, "N", "Hànzì"), ("翻譯", 2, 2, "V/N", "fānyì"),
        ("溝通", 2, 2, "V", "gōutōng"), ("流利", 2, 2, "Vs", "liúlì"), ("緊張", 2, 2, "Vs", "jǐnzhāng"),
        ("害怕", 2, 2, "V", "hàipà"), ("鼓勵", 2, 2, "V/N", "gǔlì"),

        ("被", 2, 3, "Prep", "bèi"), ("來說", 2, 3, "Ptc", "láishuō"), ("蛋糕", 2, 3, "N", "dàngāo"),
        ("草莓", 2, 3, "N", "cǎoméi"), ("發現", 2, 3, "V", "fāxiàn"), ("糟糕", 2, 3, "Vs", "zāogāo"),
        ("修理", 2, 3, "V", "xiūlǐ"), ("電腦", 2, 3, "N", "diànnǎo"), ("資料", 2, 3, "N", "zīliào"),
        ("幸好", 2, 3, "Adv", "xìnghǎo"), ("解決", 2, 3, "V", "jiějué"), ("辦法", 2, 3, "N", "bànfǎ"),

        ("把", 2, 4, "Prep", "bǎ"), ("進來", 2, 4, "V", "jìnlái"), ("出去", 2, 4, "V", "chūqù"),
        ("整理", 2, 4, "V", "zhěnglǐ"), ("乾淨", 2, 4, "Vs", "gānjìng"), ("亂", 2, 4, "Vs", "luàn"),
        ("垃圾", 2, 4, "N", "lèsè"), ("丟掉", 2, 4, "V", "diūdiào"), ("回收", 2, 4, "V", "huíshōu"),
        ("分類", 2, 4, "V/N", "fēnlèi"), ("擦", 2, 4, "V", "cā"), ("桌子", 2, 4, "N", "zhuōzi"),
        ("整齊", 2, 4, "Vs", "zhěngqí"),

        ("差一點", 2, 5, "Adv", "chàyìdiǎn"), ("摔倒", 2, 5, "V", "shuāidǎo"), ("小心", 2, 5, "Vs/V", "xiǎoxīn"),
        ("注意", 2, 5, "V", "zhùyì"), ("安全", 2, 5, "Vs/N", "ānquán"), ("危險", 2, 5, "Vs/N", "wēixiǎn"),
        ("警察", 2, 5, "N", "jǐngchá"), ("發生", 2, 5, "V", "fāshēng"), ("車禍", 2, 5, "N", "chēhuò"),
        ("受傷", 2, 5, "V-O", "shòushāng"), ("嚴重", 2, 5, "Vs", "yánzhòng"), ("平安", 2, 5, "Vs", "píng'ān"),

        ("環保", 2, 6, "Vs/N", "huánbǎo"), ("塑膠袋", 2, 6, "N", "sùjiāodài"), ("保護", 2, 6, "V", "bǎohù"),
        ("地球", 2, 6, "N", "dìqiú"), ("污染", 2, 6, "V/N", "wūrǎn"), ("節約", 2, 6, "V", "jiéyuē"),
        ("社群媒體", 2, 8, "N", "shèqún méitǐ"), ("網路購物", 2, 8, "N", "wǎnglù gòuwù"),
        ("行動支付", 2, 8, "N", "xíngdòng zhīfù"), ("信用卡", 2, 8, "N", "xìnyòngkǎ"),
        ("打折", 2, 8, "V-O", "dǎzhé"), ("道歉", 2, 10, "V-O", "dàoqiàn"), ("誤會", 2, 10, "V/N", "wùhuì"),
        ("解釋", 2, 10, "V/N", "jiěshì"), ("原諒", 2, 10, "V", "yuánliàng"), ("壓力", 2, 12, "N", "yālì"),
        ("放鬆", 2, 12, "V", "fàngsōng"), ("禮貌", 2, 14, "N", "lǐmào"), ("客氣", 2, 14, "Vs", "kèqi"),
        ("謙虛", 2, 14, "Vs", "qiānxū"),

        # --- 第三～四冊擴充示例 (Book 3-4) ---
        ("人工智慧", 3, 2, "N", "réngōng zhìhuì"), ("科技", 3, 2, "N", "kējì"), ("發展", 3, 2, "V/N", "fāzhǎn"),
        ("全球化", 3, 5, "N", "quánqiúhuà"), ("價值觀", 3, 8, "N", "jiàzhíguān"), ("永續", 4, 3, "Vs", "yǒngxù"),
    ]

    df = pd.DataFrame(raw_entries, columns=["詞彙", "冊", "課", "詞性", "拼音"])
    df = df.drop_duplicates(subset=["詞彙"], keep="first").reset_index(drop=True)
    return df


def register_jieba_words(vocab_list: list[str]):
    """將教材詞表中的所有多字詞註冊進 jieba 自訂詞典，避免斷詞被切碎。"""
    for word in vocab_list:
        w = str(word).strip()
        if len(w) >= 2:
            jieba.add_word(w, freq=10000)


def is_non_chinese_token(token: str) -> bool:
    """判斷是否為標點符號、空白、純數字或英文字母（不納入中文超綱詞計算）。"""
    return bool(re.match(r"^[\s\W_0-9a-zA-Z]+$", token))


# ==============================================================================
# 3. 側邊欄：教材門檻設定與自訂詞庫擴充
# ==============================================================================
with st.sidebar:
    st.markdown("### 📚 1. 教材超綱門檻設定")
    st.caption("設定學生「目前已學完」的進度。凡高於此冊課的詞彙，系統將判定為超綱詞。")

    selected_book = st.selectbox(
        "選擇冊別（Book）",
        options=[1, 2, 3, 4],
        index=0,
        format_func=lambda b: f"第 {b} 冊（Book {b}）",
    )

    selected_lesson = st.slider(
        "選擇課數（Lesson）",
        min_value=1,
        max_value=15,
        value=6,
        format="第 %d 課",
    )

    st.info(
        f"**目前判定基準**：《當代中文課程》**第 {selected_book} 冊第 {selected_lesson} 課**\n\n"
        f"✅ 第 {selected_book} 冊 L{selected_lesson} **及以前**出現的斷詞 → **已學詞**\n\n"
        f"⚠️ 第 {selected_book} 冊 L{selected_lesson + 1} **及以後**（或未收錄詞） → **超綱詞**"
    )

    st.divider()
    st.markdown("### 📂 2. 匯入自訂詞表（選填）")
    st.caption("若您手邊有完整版《當代》或國教院 TBCL 詞表（CSV / Excel），可在此上傳擴充比對資料庫。")

    uploaded_file = st.file_uploader(
        "上傳詞表檔案（需含欄位：詞彙、冊、課）",
        type=["csv", "xlsx"],
        help="支援 UTF-8 CSV 或 Excel (.xlsx)，欄位名稱請包含「詞彙」、「冊」、「課」。",
    )

    # 載入詞表
    vocab_df = get_builtin_vocab_df().copy()
    if uploaded_file is not None:
        try:
            if uploaded_file.name.endswith(".csv"):
                custom_df = pd.read_csv(uploaded_file)
            else:
                custom_df = pd.read_excel(uploaded_file)

            required_cols = {"詞彙", "冊", "課"}
            if required_cols.issubset(set(custom_df.columns)):
                for col in ["詞性", "拼音"]:
                    if col not in custom_df.columns:
                        custom_df[col] = ""
                custom_df = custom_df[["詞彙", "冊", "課", "詞性", "拼音"]].dropna(subset=["詞彙", "冊", "課"])
                custom_df["冊"] = custom_df["冊"].astype(int)
                custom_df["課"] = custom_df["課"].astype(int)
                # 自訂詞表優先覆蓋內建詞庫
                vocab_df = (
                    pd.concat([custom_df, vocab_df], ignore_index=True)
                    .drop_duplicates(subset=["詞彙"], keep="first")
                    .reset_index(drop=True)
                )
                st.success(f"成功載入自訂詞表！目前資料庫共 {len(vocab_df)} 筆詞彙。")
            else:
                st.error("檔案缺少必要欄位，請確認包含「詞彙」、「冊」、「課」三欄。")
        except Exception as e:
            st.error(f"讀取檔案失敗：{e}")

    # 註冊詞彙至 jieba
    register_jieba_words(vocab_df["詞彙"].tolist())

    # 提供範例詞表範本下載
    sample_csv = vocab_df.head(15).to_csv(index=False).encode("utf-8-sig")
    st.download_button(
        label="下載詞表格式範本 (CSV)",
        data=sample_csv,
        file_name="dangdai_vocab_template.csv",
        mime="text/csv",
        use_container_width=True,
    )

    st.divider()
    st.markdown("### 🔗 外部權威基準查詢")
    st.markdown("- [國教院 COCT 華語文能力基準 ↗](https://coct.naer.edu.tw/)")
    st.markdown("- [ToneOZ 奧茲華語拼音字型 ↗](https://toneoz.com/)")


# ==============================================================================
# 4. 主畫面：標題與快速範例文本
# ==============================================================================
col_title, col_badge = st.columns([4, 1])
with col_title:
    st.title("📊 教材超綱詞比對資料庫")
    st.caption(
        "Textbook Out-of-Syllabus Vocabulary Analyzer · 自動中文斷詞 × 《當代中文課程》冊課門檻過濾 × i+1 難度評估"
    )
with col_badge:
    st.markdown(
        '<div style="text-align:right; padding-top:0.8rem;">'
        '<span style="background:#FFE4E6; color:#FF4B4B; padding:4px 10px; border-radius:6px; font-family:monospace; font-size:0.8rem; font-weight:600;">'
        'TOOL #04 · Streamlit</span></div>',
        unsafe_allow_html=True,
    )

# 預設測試文本
SAMPLE_TEXTS = {
    "範例 A（初級生活對話｜適合測試 B1 L6）": (
        "今天早上我跟朋友一起去學校旁邊的咖啡店喝咖啡。"
        "我打算週末坐高鐵去台南旅行，可是我還沒訂飯店，也沒有準備行李。"
        "聽說台南的牛肉麵跟夜市小吃非常好吃，我越來越期待了！"
    ),
    "範例 B（中級社群與環境短文｜適合測試 B2 L3）": (
        "現在很多年輕人喜歡在社群媒體上分享生活照片，也習慣用行動支付買東西。"
        "對外國學生來說，剛開始可能不太適應台灣的氣候跟垃圾分類規定，"
        "但只要慢慢練習，環境就會變得越來越方便。"
    ),
}

if "input_text" not in st.session_state:
    st.session_state["input_text"] = SAMPLE_TEXTS["範例 A（初級生活對話｜適合測試 B1 L6）"]

preset_cols = st.columns([1.2, 1.5, 1.5, 1])
with preset_cols[0]:
    st.markdown("**快速載入測試語料：**")
with preset_cols[1]:
    if st.button("載入範例 A（初級對話）", use_container_width=True):
        st.session_state["input_text"] = SAMPLE_TEXTS["範例 A（初級生活對話｜適合測試 B1 L6）"]
with preset_cols[2]:
    if st.button("載入範例 B（中級短文）", use_container_width=True):
        st.session_state["input_text"] = SAMPLE_TEXTS["範例 B（中級短文｜適合測試 B2 L3）"]
with preset_cols[3]:
    if st.button("清空文本", use_container_width=True):
        st.session_state["input_text"] = ""

user_text = st.text_area(
    "請貼上要進行超綱詞比對的課文、補充閱讀或新聞段落：",
    key="input_text",
    height=145,
    placeholder="在此輸入或貼上中文段落...",
)

# ==============================================================================
# 5. 核心比對邏輯：先斷詞，再依「冊 × 100 + 課」門檻過濾
# ==============================================================================
if user_text.strip():
    # 建立詞彙查詢字典
    vocab_lookup = {}
    for _, row in vocab_df.iterrows():
        w = str(row["詞彙"]).strip()
        b = int(row["冊"])
        l = int(row["課"])
        vocab_lookup[w] = {
            "book": b,
            "lesson": l,
            "score": b * 100 + l,
            "pos": str(row.get("詞性", "")),
            "pinyin": str(row.get("拼音", "")),
        }

    threshold_score = selected_book * 100 + selected_lesson

    # 執行中文斷詞
    tokens = list(jieba.cut(user_text))

    html_fragments = []
    chinese_tokens = []
    known_tokens = []
    oos_records = []  # 記錄所有超綱詞出現細節

    for tok in tokens:
        if is_non_chinese_token(tok):
            escaped = html.escape(tok).replace("\n", "<br>")
            html_fragments.append(escaped)
            continue

        chinese_tokens.append(tok)
        info = vocab_lookup.get(tok)

        if info is not None and info["score"] <= threshold_score:
            # 1. 已學詞（在所選冊課及之前出現）
            known_tokens.append(tok)
            tooltip = f"已學詞｜第 {info['book']} 冊第 {info['lesson']} 課（{info['pos']}）"
            html_fragments.append(
                f'<span class="tok-known" title="{html.escape(tooltip)}">{html.escape(tok)}</span>'
            )
        elif info is not None and info["score"] > threshold_score:
            # 2. 超綱詞（出現在所選冊課之後）
            source_label = f"第 {info['book']} 冊第 {info['lesson']} 課"
            tooltip = f"超綱詞｜出現於 {source_label}（{info['pinyin']}）"
            html_fragments.append(
                f'<span class="tok-oos-future" title="{html.escape(tooltip)}">{html.escape(tok)}</span>'
            )
            oos_records.append(
                {
                    "超綱詞彙": tok,
                    "超綱類型": "冊課超前",
                    "詞庫歸屬冊課": source_label,
                    "排序權重": info["score"],
                    "詞性": info["pos"],
                    "拼音": info["pinyin"],
                }
            )
        else:
            # 3. 超綱詞（詞庫未收錄之課外斷詞）
            tooltip = "超綱詞｜未收錄於已學冊課詞庫（課外詞）"
            html_fragments.append(
                f'<span class="tok-oos-external" title="{tooltip}">{html.escape(tok)}</span>'
            )
            oos_records.append(
                {
                    "超綱詞彙": tok,
                    "超綱類型": "詞庫外生詞",
                    "詞庫歸屬冊課": "未收錄（課外詞）",
                    "排序權重": 9999,
                    "詞性": "-",
                    "拼音": "-",
                }
            )

    # 統計指標計算
    total_word_count = len(chinese_tokens)
    known_word_count = len(known_tokens)
    oos_word_count = len(oos_records)
    coverage_rate = (known_word_count / total_word_count * 100) if total_word_count > 0 else 0.0
    oos_rate = 100.0 - coverage_rate

    unique_oos_words = len({item["超綱詞彙"] for item in oos_records})

    st.divider()

    # KPI 數據儀表列
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("中文總斷詞數", f"{total_word_count} 詞")
    m2.metric(
        "已學詞覆蓋率",
        f"{coverage_rate:.1f}%",
        delta="適合獨立閱讀 (≥95%)" if coverage_rate >= 95 else ("適合作為 i+1 教材 (85-94%)" if coverage_rate >= 85 else "生詞偏多 (<85%)"),
        delta_color="normal" if coverage_rate >= 85 else "inverse",
    )
    m3.metric("超綱詞總詞次", f"{oos_word_count} 次", delta=f"佔比 {oos_rate:.1f}%", delta_color="off")
    m4.metric("不重複超綱生詞", f"{unique_oos_words} 個")

    # 左右雙欄：左側視覺化高亮文本 / 右側超綱生詞清單與匯出
    res_left, res_right = st.columns([1.25, 1], gap="large")

    with res_left:
        st.subheader("1. 斷詞與超綱詞視覺化診斷")
        st.markdown(
            """
            <div style="font-size:0.85rem; color:#475569; margin-bottom:0.6rem;">
                <span class="legend-dot" style="background:#CBD5E1;"></span>無底色：已學詞（≤ 第 {b} 冊 L{l}）&nbsp;&nbsp;
                <span class="legend-dot" style="background:#F59E0B;"></span>黃底：冊課超前詞（> 第 {b} 冊 L{l}）&nbsp;&nbsp;
                <span class="legend-dot" style="background:#F43F5E;"></span>紅底：詞庫外課外詞
                <br><span style="font-size:0.78rem; color:#64748B;">（滑鼠停留在高亮詞彙上可檢視該詞所屬冊課）</span>
            </div>
            """.format(b=selected_book, l=selected_lesson),
            unsafe_allow_html=True,
        )

        highlighted_html = f'<div class="text-display-box">{"".join(html_fragments)}</div>'
        st.markdown(highlighted_html, unsafe_allow_html=True)

        # 顯示完整斷詞切分檢視（方便老師檢查斷詞邊界）
        with st.expander("🔍 檢視完整中文斷詞結果（確認斷詞切分）"):
            clean_seg = " / ".join([t.strip() for t in tokens if t.strip()])
            st.code(clean_seg, language="text")

    with res_right:
        st.subheader("2. 超綱生詞清單（教學處理建議）")

        if oos_records:
            freq_counter = Counter([r["超綱詞彙"] for r in oos_records])
            dedup_rows = []
            seen = set()
            for r in oos_records:
                w = r["超綱詞彙"]
                if w not in seen:
                    seen.add(w)
                    # 判斷教學建議
                    if r["排序權重"] <= threshold_score + 5:
                        advice = "近期將學（建議列為預習詞）"
                    elif r["排序權重"] < 9999:
                        advice = "超前較多（建議加註或替換）"
                    else:
                        advice = "課外詞（依教學目標決定保留）"

                    dedup_rows.append(
                        {
                            "超綱詞彙": w,
                            "出現次數": freq_counter[w],
                            "詞庫歸屬冊課": r["詞庫歸屬冊課"],
                            "詞性": r["詞性"],
                            "拼音": r["拼音"],
                            "備課處理建議": advice,
                            "_sort": r["排序權重"],
                        }
                    )

            oos_df = (
                pd.DataFrame(dedup_rows)
                .sort_values(by=["_sort", "出現次數"], ascending=[True, False])
                .drop(columns=["_sort"])
                .reset_index(drop=True)
            )

            st.dataframe(oos_df, use_container_width=True, hide_index=True)

            # 匯出超綱詞 CSV
            csv_bytes = oos_df.to_csv(index=False).encode("utf-8-sig")
            st.download_button(
                label="📥 匯出超綱生詞表 (CSV)",
                data=csv_bytes,
                file_name=f"超綱詞清單_當代B{selected_book}L{selected_lesson}.csv",
                mime="text/csv",
                use_container_width=True,
            )

            # 一鍵複製課前預習生詞列表
            vocab_plain_list = "、".join(oos_df["超綱詞彙"].tolist())
            st.text_area(
                "課前預習生詞列表（可直接複製貼入學習單或工具 1）：",
                value=vocab_plain_list,
                height=75,
            )
        else:
            st.success(
                f"太棒了！本文所有中文斷詞皆在《當代中文課程》第 {selected_book} 冊第 {selected_lesson} 課（含）範圍內，沒有任何超綱詞。"
            )
else:
    st.warning("請在上方輸入框貼上一段中文語料，系統將自動進行斷詞與超綱詞分析。")
