
import csv
import os
from datetime import datetime, timedelta
import matplotlib.pyplot as plt
from collections import defaultdict
from openpyxl import Workbook
from decimal import Decimal, ROUND_HALF_UP, InvalidOperation
import re
import shutil
import json

import requests

FILE_NAME = "expense.csv"
INCOME_FILE = "income.csv"
BACKUP_DIR = "backups"
DELETED_FILE = "deleted_records.csv"
SMART_CATEGORY_FILE = "smart_category_map.json"

# 日元→人民币汇率
RATE = 0.043

# 消费分类关键词
CATEGORY = {
    "餐饮": [
        "拉面", "咖啡", "饭", "寿司", "奶茶", "早餐", "午饭", "晚饭", "夜宵",
        "牛肉", "鸡肉", "猪肉", "羊肉", "鱼", "海鲜", "烤肉", "火锅",
        "便当", "面包", "甜品", "蛋糕", "冰淇淋", "饮料", "啤酒", "红酒",
        # 让关键词更口语一些：语音“买菜”常不会识别成“蔬菜”
        "零食", "水果", "蔬菜", "买菜", "菜", "青菜", "餐厅", "外卖",
    ],
    "交通": [
        "地铁", "电车", "公交", "巴士", "出租", "出租车", "计程车", "打车", "打的",
        "坐车", "乘车", "车票", "车费", "交通费", "路费", "通行费", "过路费", "过桥费",
        "高铁", "新干线", "机票", "航班", "火车", "租车",
        "加油", "停车", "自行车", "共享单车", "轮渡",
    ],
    "购物": [
        "衣服", "鞋", "裤", "外套", "包", "帽", "饰品",
        "超市", "便利店", "药妆", "化妆品", "护肤", "香水",
        "电子", "手机", "电脑", "耳机", "充电器",
        "书", "教材", "文具", "礼物",
        # 更贴近口语
        "网购", "线上", "逛街", "买东西",
    ],
    "日用品": [
        "日用品", "洗漱", "牙刷", "牙膏", "纸巾", "卫生纸", "卷纸", "洗发", "护发",
        "沐浴", "沐浴露", "洗澡", "洗头", "洗衣液", "洗衣粉", "衣物清洁",
        "厨具", "清洁", "垃圾袋", "收纳", "拖把", "毛巾", "梳子",
        "剃须", "剃须刀", "润肤", "防晒",
    ],
    "家居": [
        "家具", "家电", "电器", "空调", "冰箱", "洗衣机", "微波炉",
        "灯", "电灯", "照明", "床", "枕头", "被子", "桌", "椅",
        "窗帘", "床单", "被褥",
        "装修", "维修", "水管维修",
    ],
    "娱乐": [
        "电影", "游戏", "酒吧", "KTV", "K歌", "唱歌", "演唱会", "展览", "门票", "音乐",
        "健身", "运动", "会员", "订阅",
        "聚会", "看剧", "剧场",
    ],
    "通讯": [
        "话费", "话费充值", "电话费", "手机卡", "流量", "上网", "宽带", "宽带费",
        "网费", "WiFi", "短信", "通话",
    ],
    "医疗": [
        "牙医", "牙科", "牙痛", "看牙", "医院", "诊所", "看病", "挂号", "药", "药费",
        "药店", "体检", "眼镜", "检查", "复诊", "挂水",
    ],
    "学习": [
        "学费", "课程", "上课", "培训", "补课", "网课", "辅导", "考试", "报名",
        "教材", "资料", "练习册", "题库",
    ],
    "旅行": [
        "民宿", "酒店", "旅馆", "景点", "旅游", "出游", "签证", "行李", "保险",
        "机票", "车票", "船票", "自驾", "出差",
    ],
    "房租": ["房租", "租金", "押金", "中介费"],
    "水电煤网": [
        "水费", "水电", "电费", "电", "燃气", "燃气费", "煤气", "网费", "物业", "物业费",
        "暖气",
    ],
    "生活": [
        "理发", "剪发", "剪头", "美发", "发廊", "烫发", "染发",
        "干洗", "投币洗衣", "洗衣店", "洗衣服",
        "快递", "邮费", "寄件", "寄包裹", "取件", "邮局",
        "修表", "修车", "修自行车",
        "澡堂", "温泉", "大浴场", "泡澡",
        "宠物", "猫粮", "狗粮", "猫砂",
        "打印", "复印", "扫描",
    ],
}


INCOME_CATEGORY = {
    "工资/薪资": ["工资", "薪资", "薪水", "月薪", "底薪", "工钱"],
    "兼职":     ["兼职", "打工", "副业", "外快", "临时工"],
    "奖金":     ["奖金", "年终奖", "绩效", "提成", "bonus"],
    "补贴":     ["补贴", "餐补", "报销", "津贴", "住房补贴"],
    "转账":     ["转账", "还款", "收款", "到账", "汇款"],
    "理财":     ["理财", "利息", "分红", "投资"],
    "其他收入": [],
}


def init_file():
    if not os.path.exists(FILE_NAME):
        with open(FILE_NAME, "w", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)
            writer.writerow(["time", "item", "category", "yen", "rmb"])

    if not os.path.exists(INCOME_FILE):
        with open(INCOME_FILE, "w", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)
            writer.writerow(["time", "item", "category", "yen", "rmb"])

    if not os.path.exists(DELETED_FILE):
        with open(DELETED_FILE, "w", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)
            writer.writerow(["backup_file", "deleted_at", "time", "item", "category", "yen", "rmb"])

    os.makedirs(BACKUP_DIR, exist_ok=True)

def input_edit_after_voice(default_text: str) -> str:
    """
    语音识别后允许修改整句再记账。
    在 macOS/Linux 终端下尽量用 readline 预填识别文字，便于直接改。
    直接回车 = 使用识别结果（未改动或预填内容即为最终内容）。
    """
    default_text = (default_text or "").strip()
    print("\n请在下面对识别内容修改后按回车记账（直接回车=确认当前内容）")
    line = None
    try:
        import readline

        def _hook():
            readline.insert_text(default_text)
            readline.redisplay()

        readline.set_pre_input_hook(_hook)
        try:
            line = input("记账内容> ").rstrip("\n")
        finally:
            readline.set_pre_input_hook(None)
    except Exception:
        line = None

    if line is None:
        print(f"识别文字（可复制修改后粘贴回车）：\n{default_text}")
        line = input("记账内容> ").strip()
    else:
        line = line.strip()

    return line if line else default_text


def compute_rmb(yen: float) -> float:
    return float(
        (Decimal(str(yen)) * Decimal(str(RATE))).quantize(
            Decimal("0.01"),
            rounding=ROUND_HALF_UP,
        )
    )

def spending_totals_today_week_month():
    """
    读取账单，返回：
    今日、本周、本月、近7日（从今天往前共7个自然日，含今天）。
    """
    today = datetime.now().date()
    iso_year, iso_week, _ = today.isocalendar()
    month = today.month
    year = today.year
    day_start_7 = today - timedelta(days=6)

    day_yen = day_rmb = 0.0
    week_yen = week_rmb = 0.0
    month_yen = month_rmb = 0.0
    last7_yen = last7_rmb = 0.0
    last7_daily_yen = defaultdict(float)
    last7_daily_rmb = defaultdict(float)
    category_week_total = defaultdict(float)   # key: category -> yen
    category_month_total = defaultdict(float)  # key: category -> yen

    with open(FILE_NAME, "r", encoding="utf-8") as f:
        reader = csv.DictReader(f)
        for row in reader:
            t = datetime.strptime(row["time"], "%Y-%m-%d %H:%M:%S")
            yen = float(row["yen"])
            category = (row.get("category") or "未知").strip() or "未知"
            try:
                rmb = float(row["rmb"])
            except (KeyError, ValueError, TypeError):
                rmb = compute_rmb(yen)

            d = t.date()
            if d == today:
                day_yen += yen
                day_rmb += rmb

            ty, tw, _ = d.isocalendar()
            if ty == iso_year and tw == iso_week:
                week_yen += yen
                week_rmb += rmb
                category_week_total[category] += yen

            if t.year == year and t.month == month:
                month_yen += yen
                month_rmb += rmb
                category_month_total[category] += yen

            if day_start_7 <= d <= today:
                last7_yen += yen
                last7_rmb += rmb
                ds = str(d)
                last7_daily_yen[ds] += yen
                last7_daily_rmb[ds] += rmb

    return (
        day_yen,
        day_rmb,
        week_yen,
        week_rmb,
        month_yen,
        month_rmb,
        last7_yen,
        last7_rmb,
        last7_daily_yen,
        last7_daily_rmb,
        category_week_total,
        category_month_total,
    )


def print_spending_summary_after_save():
    (
        dy,
        dr,
        wy,
        wr,
        my,
        mr,
        l7y,
        l7r,
        last7_daily_yen,
        last7_daily_rmb,
        category_week_total,
        category_month_total,
    ) = spending_totals_today_week_month()
    today = datetime.now().date()
    day_start_7 = today - timedelta(days=6)

    print("\n--- 记账后汇总 ---")
    print(f"今日: {dy:.2f}日元  ({dr:.2f}人民币)")
    print(f"本周: {wy:.2f}日元  ({wr:.2f}人民币)")
    print(f"本月: {my:.2f}日元  ({mr:.2f}人民币)")
    print(f"近7日(含今天)合计: {l7y:.2f}日元  ({l7r:.2f}人民币)")

    def _print_category_share(title: str, totals: dict, denom: float):
        if denom <= 0:
            return
        print(f"\n{title}（日元 / 占比）")
        for cat, total in sorted(totals.items(), key=lambda x: x[1], reverse=True):
            pct = total / denom * 100
            print(f"{cat}: {total:.2f}日元  ({pct:.1f}%)")

    _print_category_share("本周按分类占比", category_week_total, wy)
    _print_category_share("本月按分类占比", category_month_total, my)

    print("近7日每日:")
    for i in range(7):
        d = day_start_7 + timedelta(days=i)
        ds = str(d)
        y = last7_daily_yen.get(ds, 0.0)
        r = last7_daily_rmb.get(ds, 0.0)
        print(f"  {ds}: {y:.2f}日元  ({r:.2f}人民币)")


def save_expense(time: str, item: str, yen: float):
    category = classify(item)
    rmb = compute_rmb(yen)

    with open(FILE_NAME, "a", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow([time, item, category, yen, rmb])

    print("\n记录成功")
    print("时间:", time)
    print("项目:", item)
    print("分类:", category)
    print("日元:", yen)
    print("人民币:", f"{rmb:.2f}")
    print_spending_summary_after_save()

def extract_item_from_text(text: str) -> str:
    # 优先从分类关键词里找“最像项目”的词（取最长匹配）
    best = ""
    for keywords in CATEGORY.values():
        for k in keywords:
            if k and k in text and len(k) > len(best):
                best = k
    if best:
        return best

    # 否则尽量从句子里剔除常见时间/金额词后返回
    cleaned = re.sub(r"\d+(\.\d+)?", " ", text)
    cleaned = re.sub(r"(今天|昨日|昨天|前天|刚刚|现在|日元|円|元|块|花了|花费|消费|买了|吃了|喝了)", " ", cleaned)
    cleaned = re.sub(r"\s+", " ", cleaned).strip()
    return cleaned if cleaned else "其他"

def _parse_spoken_yen_amount(s: str) -> float | None:
    """
    语音识别常把阿拉伯数字吃掉，补充常见中文口语金额（日元场景）。
    按最长匹配优先。
    """
    spoken = (
        "一千五百",
        "两千",
        "三千",
        "一千",
        "五百",
        "六百",
        "七百",
        "八百",
        "九百",
        "一百",
        "两百",
        "三百",
        "四百",
        "九十",
        "八十",
        "七十",
        "六十",
        "五十",
        "四十",
        "三十",
        "二十",
        "十一",
        "十二",
        "十三",
        "十四",
        "十五",
        "十六",
        "十七",
        "十八",
        "十九",
        "十块",
        "十",
        "一块",
        "二元",
        "一元",
        "两块",
        "三块",
        "四块",
        "五块",
        "六块",
        "七块",
        "八块",
        "九块",
    )
    values = {
        "一千五百": 1500,
        "两千": 2000,
        "三千": 3000,
        "一千": 1000,
        "五百": 500,
        "六百": 600,
        "七百": 700,
        "八百": 800,
        "九百": 900,
        "一百": 100,
        "两百": 200,
        "三百": 300,
        "四百": 400,
        "九十": 90,
        "八十": 80,
        "七十": 70,
        "六十": 60,
        "五十": 50,
        "四十": 40,
        "三十": 30,
        "二十": 20,
        "十一": 11,
        "十二": 12,
        "十三": 13,
        "十四": 14,
        "十五": 15,
        "十六": 16,
        "十七": 17,
        "十八": 18,
        "十九": 19,
        "十块": 10,
        "十": 10,
        "一块": 1,
        "二元": 2,
        "一元": 1,
        "两块": 2,
        "三块": 3,
        "四块": 4,
        "五块": 5,
        "六块": 6,
        "七块": 7,
        "八块": 8,
        "九块": 9,
    }
    for key in sorted(spoken, key=len, reverse=True):
        if key in s:
            return float(values[key])
    return None


def parse_sentence_expense(text: str):
    """
    解析一句话记账：返回 (time_str, item, yen_float) 或 None
    支持示例：
    - 今天吃了拉面花了900
    - 昨天买衣服 5280
    - 2026-03-16 地铁 520
    - 3月16日 咖啡 450
    - 今天买饭花了五百（中文口语金额）
    """
    if not text or not text.strip():
        return None
    s = text.strip()
    now = datetime.now()

    # 1) 金额：优先阿拉伯数字（取最后一个）；否则尝试中文口语金额
    nums = re.findall(r"(\d+(?:\.\d+)?)", s)
    if nums:
        yen = float(nums[-1])
    else:
        spoken_yen = _parse_spoken_yen_amount(s)
        if spoken_yen is None:
            return None
        yen = spoken_yen
    if yen <= 0:
        return None

    # 2) 时间：优先识别明确日期，其次相对周几(上周日/本周三)，再今天/昨天/前天；默认现在
    t = now

    m = re.search(r"\b(\d{4})-(\d{1,2})-(\d{1,2})\b", s)
    if m:
        y, mo, d = map(int, m.groups())
        t = datetime(y, mo, d, 0, 0, 0)
    else:
        # 相对周几：上周/上个星期/本周/这个星期 + 星期X/周X
        # 例如：上个星期天、上周日、这个星期三、本周五
        weekday_map = {
            "一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6,
            "天": 7, "日": 7,
        }
        m_rel = re.search(r"(上周|上个星期|这个星期|本周)\s*(?:星期|周)\s*([一二三四五六天日])", s)
        if m_rel:
            prefix, wd_cn = m_rel.groups()
            wd = weekday_map.get(wd_cn)
            if wd:
                cur_iso_year, cur_iso_week, _ = now.date().isocalendar()
                target_iso_year, target_iso_week = cur_iso_year, cur_iso_week
                if prefix in ("上周", "上个星期"):
                    # 用本周周一回退 7 天来定位“上周”
                    this_monday = now.date().fromisocalendar(cur_iso_year, cur_iso_week, 1)
                    last_week_day = this_monday.fromordinal(this_monday.toordinal() - 7)
                    target_iso_year, target_iso_week, _ = last_week_day.isocalendar()

                target_date = now.date().fromisocalendar(target_iso_year, target_iso_week, wd)
                t = datetime(
                    target_date.year,
                    target_date.month,
                    target_date.day,
                    now.hour,
                    now.minute,
                    now.second,
                )
        else:
            m2 = re.search(r"(?:(\d{4})\s*年\s*)?(\d{1,2})\s*月\s*(\d{1,2})\s*日", s)
            if m2:
                y_str, mo_str, d_str = m2.groups()
                y = int(y_str) if y_str else now.year
                t = datetime(y, int(mo_str), int(d_str), 0, 0, 0)
            elif "前天" in s:
                d = now.date().toordinal() - 2
                dt = datetime.fromordinal(d)
                t = dt.replace(hour=now.hour, minute=now.minute, second=now.second)
            elif "昨天" in s or "昨日" in s:
                d = now.date().toordinal() - 1
                dt = datetime.fromordinal(d)
                t = dt.replace(hour=now.hour, minute=now.minute, second=now.second)
            elif "今天" in s:
                t = now

    time_str = t.strftime("%Y-%m-%d %H:%M:%S")

    # 3) 项目：尽量从关键词里抽；否则清洗文本
    item = extract_item_from_text(s)
    return time_str, item, yen

def _pick_best_google_transcript(result) -> str | None:
    """
    Google 返回 show_all 时含多个候选；优先选「带阿拉伯数字」的句子（金额常被落在备选里）。
    """
    if not result:
        return None
    if isinstance(result, str):
        return result.strip() or None
    alts = None
    if isinstance(result, dict) and "alternative" in result:
        alts = result["alternative"]
    if not alts:
        return None

    def score_one(item) -> tuple:
        if isinstance(item, dict):
            t = (item.get("transcript") or "").strip()
            conf = float(item.get("confidence") or 0.0)
        else:
            t = str(item).strip()
            conf = 0.0
        has_digit = bool(re.search(r"\d", t))
        # 数字越多越好；其次置信度；其次更长（更完整）
        digit_count = len(re.findall(r"\d", t))
        return (1 if has_digit else 0, digit_count, conf, len(t))

    best = max(alts, key=lambda x: score_one(x))
    if isinstance(best, dict):
        return (best.get("transcript") or "").strip() or None
    return str(best).strip() or None


def voice_to_text_zh_cn(timeout_s: int = 12, phrase_time_limit_s: int = 20) -> str | None:
    """
    语音转文字（中文）：需要 SpeechRecognition + PyAudio。
    使用 Google 多候选结果，优先保留含数字的识别（缓解「花了」后面金额被吃掉的问题）。
    """
    try:
        import speech_recognition as sr
    except Exception:
        return None

    r = sr.Recognizer()
    # 略放宽停顿判定，避免在「花了」与数字之间换气时被提前截断
    r.pause_threshold = 1.2
    r.dynamic_energy_threshold = True

    try:
        with sr.Microphone() as source:
            print("\n请开始说话（尽量把数字说清楚，例如：今天买饭花了五百 或 花了1000）...")
            r.adjust_for_ambient_noise(source, duration=0.8)
            audio = r.listen(source, timeout=timeout_s, phrase_time_limit=phrase_time_limit_s)
    except Exception:
        return None

    try:
        # 1) 多候选，优先含数字
        result = r.recognize_google(audio, language="zh-CN", show_all=True)
        picked = _pick_best_google_transcript(result)
        if picked:
            return picked
        # 2) 兜底：单条识别
        return r.recognize_google(audio, language="zh-CN")
    except Exception:
        return None


def classify(item):
    item = (item or "").strip()
    if not item:
        return "其他"

    # ===== 1. AI分类 =====
    try:
        api_key = os.environ.get("OPENAI_API_KEY", "")
        if not api_key:
            raise Exception("未设置 OPENAI_API_KEY 环境变量")

        url = "https://api.openai.com/v1/chat/completions"

        headers = {
            "Authorization": f"Bearer {api_key}",
            "Content-Type": "application/json"
        }

        prompt = f"""请把下面的消费项目分类，只返回一个词（必须从列表中选）：
餐饮, 交通, 购物, 日用品, 家居, 娱乐, 通讯, 医疗, 学习, 旅行, 房租, 水电煤网, 生活, 其他

消费项目：{item}"""

        data = {
            "model": "gpt-4o-mini",
            "messages": [{"role": "user", "content": prompt}]
        }

        response = requests.post(url, headers=headers, json=data, timeout=10)
        response.encoding = 'utf-8'

        result = response.json()
        category = result["choices"][0]["message"]["content"].strip()

        print("🤖 AI分类:", category)

        if category in CATEGORY:
            return category

    except Exception as e:
        print("❌ AI调用失败:", e)

    # ===== 2. 本地兜底 =====
    for category, keywords in CATEGORY.items():
        for k in keywords:
            if k in item:
                return category

    mapped = _get_mapped_category(item)
    if mapped:
        return mapped

    return "其他"


def voice_bookkeeping_with_edit():
    """仅语音录入 → 显示识别文字 → 可修改整句 → 回车记账。"""
    text = voice_to_text_zh_cn()
    if not text:
        print("语音识别不可用或识别失败。")
        print("如需启用：pip3 install SpeechRecognition pyaudio")
        print("macOS 可能需要：brew install portaudio")
        return

    print("\n识别结果：", text)
    final_text = input_edit_after_voice(text)
    parsed = parse_sentence_expense(final_text)
    if not parsed:
        # 仍无金额时允许只补数字（语音识别常漏掉末尾金额）
        tip = input(
            "句子里没有识别到金额。请只输入日元数字（如 1000），或回车放弃："
        ).strip()
        if tip and re.fullmatch(r"\d+(?:\.\d+)?", tip):
            merged = (final_text.rstrip() + " " + tip).strip()
            parsed = parse_sentence_expense(merged)
    if not parsed:
        print("无法解析。可改成：今天买饭花了1000；或说「花了五百」这类中文金额。")
        return
    time_str, item, yen = parsed
    save_expense(time_str, item, yen)

def _load_smart_category_map() -> dict:
    if not os.path.exists(SMART_CATEGORY_FILE):
        return {"keyword_to_category": {}}
    try:
        with open(SMART_CATEGORY_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
        if "keyword_to_category" not in data or not isinstance(
            data["keyword_to_category"], dict
        ):
            data["keyword_to_category"] = {}
        return data
    except Exception:
        return {"keyword_to_category": {}}

def _save_smart_category_map(data: dict) -> None:
    with open(SMART_CATEGORY_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

def _normalize_item_for_map(item: str) -> str:
    item = (item or "").strip()
    # 去掉语音/口语里常见的前缀（避免“在优衣库”存进去后，下次匹配不到“优衣库”）
    item = re.sub(r"^(在|去|到|于)", "", item).strip()
    item = re.sub(r"\s+", " ", item)
    return item

def _get_mapped_category(item: str) -> str | None:
    data = _load_smart_category_map()
    kw_to_cat = data.get("keyword_to_category", {})
    item = _normalize_item_for_map(item)
    if not item:
        return None
    if item in kw_to_cat:
        return kw_to_cat[item]

    # 退一步：关键词包含关系匹配（更适合“优衣库/优衣库店/优衣库门店”这类）
    for kw, cat in kw_to_cat.items():
        kw = (kw or "").strip()
        if not kw:
            continue
        if kw in item:
            return cat
    return None

def _choose_category_when_unmatched() -> str:
    options = ["餐饮", "交通", "购物", "娱乐", "其他"]
    print("\n未匹配到分类，请选择：")
    for i, opt in enumerate(options, start=1):
        print(f"{i} {opt}")
    while True:
        raw = input("输入编号（1-5）：").strip()
        if raw in {"1", "2", "3", "4", "5"}:
            return options[int(raw) - 1]
        print("输入无效，请输入 1-5。")

def save_expense_with_category(time: str, item: str, yen: float, category: str):
    # 复用你已有的保存逻辑，只是允许外部指定分类
    rmb = compute_rmb(yen)
    with open(FILE_NAME, "a", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow([time, item, category, yen, rmb])

    print("\n记录成功")
    print("时间:", time)
    print("项目:", item)
    print("分类:", category)
    print("日元:", yen)
    print("人民币:", f"{rmb:.2f}")
    print_spending_summary_after_save()

def ai_bookkeeping(prefilled: str = None):
    if prefilled is not None:
        sentence = prefilled.strip()
        print(f"\n记账内容：{sentence}")
    else:
        sentence = input("\n请输入一句话记账（如：今天吃拉面花了900；打车120；在优衣库花了3000）：").strip()
    if not sentence:
        return

    parsed = parse_sentence_expense(sentence)
    if not parsed:
        print("无法解析这句话。请包含金额（数字），并尽量包含消费时间/项目。")
        return

    time_str, item, yen = parsed
    item = _normalize_item_for_map(item)
    if not item or item == "其他":
        extra = input("识别到的消费项目不明确，请手动输入项目名：").strip()
        if extra:
            item = _normalize_item_for_map(extra)
        else:
            print("项目为空，已取消。")
            return

    # AI自动分类（无需手动选择）
    category = classify(item)

    # 如果仍然无法判断，再让用户介入一次，并记忆
    if category == "其他":
        category = _choose_category_when_unmatched()
        data = _load_smart_category_map()
        data["keyword_to_category"][_normalize_item_for_map(item)] = category
        _save_smart_category_map(data)

    save_expense_with_category(time_str, item, yen, category)


def classify_income(item: str) -> str:
    item = (item or "").strip()
    for category, keywords in INCOME_CATEGORY.items():
        for k in keywords:
            if k and k in item:
                return category
    return "其他收入"


def save_income(time: str, item: str, category: str, yen: float):
    rmb = compute_rmb(yen)
    with open(INCOME_FILE, "a", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow([time, item, category, yen, rmb])
    print("\n收入记录成功")
    print("时间:", time)
    print("项目:", item)
    print("分类:", category)
    print("日元:", yen)
    print("人民币:", f"{rmb:.2f}")


def ai_income_bookkeeping(prefilled: str = None):
    if prefilled is not None:
        sentence = prefilled.strip()
        if not sentence:
            sentence = input("\n请输入收入记账（如：工资35000；兼职3000；今天打工收入2000）：").strip()
        else:
            print(f"\n收入内容：{sentence}")
    else:
        sentence = input("\n请输入收入记账（如：工资35000；兼职3000；今天打工收入2000）：").strip()
    if not sentence:
        return

    parsed = parse_sentence_expense(sentence)
    if not parsed:
        print("无法解析。请包含金额数字，例如：工资35000 或 今天打工收入2000。")
        return

    time_str, item, yen = parsed
    item = _normalize_item_for_map(item) or sentence.strip()

    category = classify_income(item)
    if category == "其他收入":
        options = list(INCOME_CATEGORY.keys())
        print("\n请选择收入分类：")
        for i, opt in enumerate(options, start=1):
            print(f"{i} {opt}")
        raw = input(f"输入编号（直接回车=其他收入）：").strip()
        if raw.isdigit() and 1 <= int(raw) <= len(options):
            category = options[int(raw) - 1]

    save_income(time_str, item, category, yen)


def show_income_records():
    if not os.path.exists(INCOME_FILE):
        print("暂无收入记录。")
        return
    print("\n所有收入记录：\n")
    with open(INCOME_FILE, "r", encoding="utf-8") as f:
        reader = csv.DictReader(f)
        total_yen = 0.0
        total_rmb = 0.0
        for i, row in enumerate(reader, start=1):
            try:
                yen = float(row["yen"])
                yen_text = f"{yen:.2f}日元"
                total_yen += yen
            except (KeyError, ValueError):
                yen_text = row.get("yen", "") + "日元"
            try:
                rmb = float(row["rmb"])
                rmb_text = f"{rmb:.2f}人民币"
                total_rmb += rmb
            except (KeyError, ValueError):
                rmb_text = row.get("rmb", "") + "人民币"
            print(i, row["time"], row["item"], row.get("category", ""), yen_text, rmb_text)
        print(f"\n合计: {total_yen:.2f}日元  ({total_rmb:.2f}人民币)")


def show_records():
    print("\n所有账单：\n")

    with open(FILE_NAME, "r", encoding="utf-8") as f:
        reader = csv.DictReader(f)

        for i, row in enumerate(reader, start=1):

            if "category" not in row:
                category = "未知"
            else:
                category = row["category"]

            try:
                yen_text = f'{float(row["yen"]):.2f}日元'
            except (KeyError, ValueError, TypeError):
                yen_text = (row.get("yen") or "") + "日元"

            try:
                rmb_text = f'{float(row["rmb"]):.2f}人民币'
            except (KeyError, ValueError, TypeError):
                rmb_text = (row.get("rmb") or "") + "人民币"

            print(
                i,
                row["time"],
                row["item"],
                category,
                yen_text,
                rmb_text,
            )


def search_item():
    keyword = input("输入要搜索的项目关键词：")

    print("\n搜索结果：\n")

    with open(FILE_NAME, "r", encoding="utf-8") as f:
        reader = csv.DictReader(f)

        for row in reader:
            if keyword in row["item"]:
                print(row)


def show_stats():
    today = datetime.now().date()
    iso_year, iso_week, _ = today.isocalendar()
    month = today.month
    year = today.year

    day_total = 0
    week_total = 0
    month_total = 0
    year_total = 0
    all_total = 0
    category_total = defaultdict(float)
    month_week_total = defaultdict(float)   # key: (iso_year, iso_week)
    year_month_total = defaultdict(float)   # key: month int 1-12
    category_month_total = defaultdict(float)
    category_year_total = defaultdict(float)
    week_day_total = defaultdict(float)     # key: YYYY-MM-DD

    with open(FILE_NAME, "r", encoding="utf-8") as f:
        reader = csv.DictReader(f)

        for row in reader:
            t = datetime.strptime(row["time"], "%Y-%m-%d %H:%M:%S")
            yen = float(row["yen"])
            category = (row.get("category") or "未知").strip() or "未知"

            all_total += yen
            category_total[category] += yen

            if t.date() == today:
                day_total += yen

            t_iso_year, t_iso_week, _ = t.date().isocalendar()
            if t_iso_year == iso_year and t_iso_week == iso_week:
                week_total += yen
                week_day_total[str(t.date())] += yen

            if t.year == year and t.month == month:
                month_total += yen
                # 本月按周（按 ISO 年+周号，避免跨年混算）
                month_week_total[(t_iso_year, t_iso_week)] += yen
                category_month_total[category] += yen

            if t.year == year:
                year_total += yen
                year_month_total[t.month] += yen
                category_year_total[category] += yen

    print("\n消费统计（日元）")
    print("今日:", day_total)
    print("本周:", week_total)
    print("本月:", month_total)
    print("今年:", year_total)
    print("总计:", all_total)

    if week_total > 0:
        print("\n本周每天消费（日元）")
        monday = today.fromisocalendar(iso_year, iso_week, 1)
        for i in range(7):
            d = monday.fromordinal(monday.toordinal() + i)
            key = str(d)
            print(f"{key}: {week_day_total.get(key, 0.0):.2f}")

    if month_total > 0:
        print("\n本月每周消费（日元）")
        for (wy, ww), total in sorted(month_week_total.items(), key=lambda x: (x[0][0], x[0][1])):
            print(f"{wy}-W{ww:02d}: {total:.2f}")

    if year_total > 0:
        print("\n本年每月消费（日元）")
        for m in range(1, 13):
            if m in year_month_total:
                print(f"{year}-{m:02d}: {year_month_total[m]:.2f}")

    def _print_category_share(title: str, totals: dict, denom: float):
        if denom <= 0:
            return
        print(f"\n{title}（日元 / 占比）")
        for cat, total in sorted(totals.items(), key=lambda x: x[1], reverse=True):
            pct = total / denom * 100
            print(f"{cat}: {total:.2f}日元  ({pct:.1f}%)")

    _print_category_share("总计按分类汇总", category_total, all_total)
    _print_category_share("本月按分类汇总", category_month_total, month_total)
    _print_category_share("本年按分类汇总", category_year_total, year_total)

    # 收入统计与收支对比
    income_month = income_year = income_all = 0.0
    if os.path.exists(INCOME_FILE):
        with open(INCOME_FILE, "r", encoding="utf-8") as f:
            for row in csv.DictReader(f):
                try:
                    t = datetime.strptime(row["time"], "%Y-%m-%d %H:%M:%S")
                    yen = float(row["yen"])
                except (ValueError, KeyError):
                    continue
                income_all += yen
                if t.year == year and t.month == month:
                    income_month += yen
                if t.year == year:
                    income_year += yen

    print("\n收入统计（日元）")
    print(f"本月收入: {income_month:.2f}")
    print(f"今年收入: {income_year:.2f}")
    print(f"总收入:   {income_all:.2f}")
    print("\n--- 收支对比 ---")
    print(f"本月收入 {income_month:.2f}  -  支出 {month_total:.2f}  =  净收入 {income_month - month_total:.2f}")
    print(f"今年收入 {income_year:.2f}  -  支出 {year_total:.2f}  =  净收入 {income_year - year_total:.2f}")



def show_chart():

    category_total = defaultdict(float)
    day_total = defaultdict(float)

    with open(FILE_NAME, "r", encoding="utf-8") as f:
        reader = csv.DictReader(f)

        for row in reader:
            category = (row.get("category") or "未知").strip() or "未知"
            yen = float(row["yen"])
            time = datetime.strptime(row["time"], "%Y-%m-%d %H:%M:%S")

            category_total[category] += yen
            day_total[str(time.date())] += yen

    # 分类饼图
    plt.figure()
    plt.pie(
        category_total.values(),
        labels=category_total.keys(),
        autopct="%1.1f%%"
    )
    plt.title("消费分类占比")

    # 每日消费柱状图
    plt.figure()
    plt.bar(day_total.keys(), day_total.values())

    plt.title("每日消费")
    plt.xlabel("日期")
    plt.ylabel("日元")
    plt.xticks(rotation=45)

    plt.show()

def export_excel():

    wb = Workbook()
    ws = wb.active
    ws.title = "消费记录"

    ws.append(["时间", "项目", "分类", "日元", "人民币"])

    with open(FILE_NAME, "r", encoding="utf-8") as f:
        reader = csv.DictReader(f)

        for row in reader:
            ws.append([
                row["time"],
                row["item"],
                row["category"],
                float(row["yen"]),
                float(row["rmb"])
            ])

    file_name = "expense_report.xlsx"
    wb.save(file_name)

    print("Excel 报告已生成：", file_name)

def delete_record():

    records = []

    with open(FILE_NAME, "r", encoding="utf-8") as f:
        reader = csv.DictReader(f)

        for row in reader:
            records.append(row)

    if len(records) == 0:
        print("没有记录可以删除")
        return

    print("\n当前账单：\n")

    for i, r in enumerate(records):
        print(i + 1, r["time"], r["item"], r["category"], r["yen"] + "日元")

    raw = input("\n输入要删除的记录编号（回车/0=取消）：").strip()
    if raw == "" or raw == "0":
        print("已取消删除")
        return

    try:
        index = int(raw)
    except ValueError:
        print("编号无效")
        return

    if index < 1 or index > len(records):
        print("编号无效")
        return

    # 删除前先备份（支持多次撤回）
    backup_name = f"expense_backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"
    backup_path = os.path.join(BACKUP_DIR, backup_name)
    try:
        shutil.copyfile(FILE_NAME, backup_path)
    except Exception as e:
        print("备份失败，已取消删除。错误：", e)
        return

    deleted = records[index - 1]
    del records[index - 1]

    with open(FILE_NAME, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)

        writer.writerow(["time", "item", "category", "yen", "rmb"])

        for r in records:
            writer.writerow([
                r["time"],
                r["item"],
                r["category"],
                r["yen"],
                r["rmb"]
            ])

    # 保存被删除条目到“回收站”文件
    try:
        with open(DELETED_FILE, "a", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)
            writer.writerow([
                os.path.basename(backup_path),
                datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                deleted.get("time", ""),
                deleted.get("item", ""),
                deleted.get("category", ""),
                deleted.get("yen", ""),
                deleted.get("rmb", ""),
            ])
    except Exception as e:
        print("已删除，但保存删除记录失败。错误：", e)

    print("删除成功")

def undo_delete():
    if not os.path.isdir(BACKUP_DIR):
        print("没有可撤回的备份记录。")
        return

    backups = [
        os.path.join(BACKUP_DIR, name)
        for name in os.listdir(BACKUP_DIR)
        if name.startswith("expense_backup_") and name.endswith(".csv")
    ]
    if not backups:
        print("没有可撤回的备份记录。")
        return

    backups.sort(key=lambda p: os.path.getmtime(p), reverse=True)

    # 读取回收站日志，用于更友好的展示（日期/金额/分类）
    meta_by_backup = {}
    try:
        with open(DELETED_FILE, "r", encoding="utf-8") as f:
            reader = csv.DictReader(f)
            for row in reader:
                b = (row.get("backup_file") or "").strip()
                if not b:
                    continue
                meta_by_backup[b] = row
    except Exception:
        meta_by_backup = {}

    def _fmt_line(p: str) -> str:
        name = os.path.basename(p)
        row = meta_by_backup.get(name)
        if not row:
            return name
        t = (row.get("time") or "").strip()
        day = t.split(" ")[0] if t else "未知日期"
        item = (row.get("item") or "其他").strip() or "其他"
        cat = (row.get("category") or "未知").strip() or "未知"
        try:
            yen = float(row.get("yen") or 0)
            yen_text = f"{yen:.2f}日元"
        except Exception:
            yen_text = (row.get("yen") or "") + "日元"
        return f"{day} {item} {cat} {yen_text}  (备份:{name})"

    print("\n可撤回的删除记录（最新在前）：")
    for i, p in enumerate(backups[:20]):
        print(i + 1, _fmt_line(p))
    if len(backups) > 20:
        print(f"... 还有 {len(backups) - 20} 个备份未显示")

    raw = input("\n输入要恢复的备份编号（回车=恢复最新；0=取消）：").strip()
    if raw == "" or raw == "1":
        target = backups[0]
    elif raw == "0":
        print("已取消撤回")
        return
    else:
        try:
            idx = int(raw)
        except ValueError:
            print("编号无效")
            return
        if idx < 1 or idx > len(backups):
            print("编号无效")
            return
        target = backups[idx - 1]

    try:
        shutil.copyfile(target, FILE_NAME)
        print("已撤回删除：账单已从备份恢复。")
        print("使用备份：", os.path.basename(target))
    except Exception as e:
        print("撤回失败。错误：", e)

def show_category_detail():
    """按分类查看消费明细（可选时间范围）。"""
    if not os.path.exists(FILE_NAME):
        print("暂无账单记录。")
        return

    # 读取全部记录
    records = []
    with open(FILE_NAME, "r", encoding="utf-8") as f:
        reader = csv.DictReader(f)
        for row in reader:
            try:
                t = datetime.strptime(row["time"], "%Y-%m-%d %H:%M:%S")
            except (ValueError, KeyError):
                continue
            records.append({
                "time": t,
                "item": row.get("item", ""),
                "category": (row.get("category") or "未知").strip() or "未知",
                "yen": float(row.get("yen", 0) or 0),
                "rmb": float(row.get("rmb", 0) or 0),
            })

    if not records:
        print("暂无账单记录。")
        return

    # 选择时间范围
    today = datetime.now().date()
    print("\n时间范围：")
    print("1 全部")
    print("2 本月")
    print("3 本年")
    range_choice = input("请选择（默认1）：").strip() or "1"

    if range_choice == "2":
        records = [r for r in records if r["time"].year == today.year and r["time"].month == today.month]
        range_label = f"{today.year}-{today.month:02d}"
    elif range_choice == "3":
        records = [r for r in records if r["time"].year == today.year]
        range_label = str(today.year)
    else:
        range_label = "全部"

    if not records:
        print(f"该时间范围（{range_label}）内没有记录。")
        return

    # 统计各分类
    cat_map = defaultdict(list)
    for r in records:
        cat_map[r["category"]].append(r)

    categories = sorted(cat_map.keys(), key=lambda c: sum(r["yen"] for r in cat_map[c]), reverse=True)

    print(f"\n【{range_label}】各分类消费概览：")
    for i, cat in enumerate(categories, start=1):
        total_yen = sum(r["yen"] for r in cat_map[cat])
        print(f"{i:>2}  {cat}  —  {total_yen:.0f}日元  ({len(cat_map[cat])}笔)")

    raw = input("\n输入分类编号查看明细（回车=全部展开）：").strip()

    if raw == "":
        selected = categories
    else:
        try:
            idx = int(raw)
        except ValueError:
            print("编号无效")
            return
        if idx < 1 or idx > len(categories):
            print("编号无效")
            return
        selected = [categories[idx - 1]]

    for cat in selected:
        rows = sorted(cat_map[cat], key=lambda r: r["time"])
        total_yen = sum(r["yen"] for r in rows)
        total_rmb = sum(r["rmb"] for r in rows)
        print(f"\n{'='*40}")
        print(f"  {cat}  共 {len(rows)} 笔  合计 {total_yen:.0f}日元 / {total_rmb:.2f}人民币")
        print(f"{'='*40}")
        for r in rows:
            print(f"  {r['time'].strftime('%Y-%m-%d %H:%M')}  {r['item']:<12}  {r['yen']:.0f}日元")
        print(f"  {'小计':>28}  {total_yen:.0f}日元")


def main():

    init_file()

    global RATE
    rate_input = input(f"当前汇率(日元→人民币)={RATE}，回车保持不变，或输入新汇率：").strip()
    if rate_input:
        try:
            new_rate = float(Decimal(rate_input))
            if new_rate > 0:
                RATE = new_rate
                print("已更新汇率为:", RATE)
            else:
                print("汇率必须大于0，已保持原汇率:", RATE)
        except (ValueError, InvalidOperation):
            print("汇率输入无效，已保持原汇率:", RATE)

    while True:
        print("\n回车=记支出  |  +=记收入  |  1=功能菜单  |  0=退出")
        choice = input("请选择：").strip()

        if choice == "":
            ai_bookkeeping()

        elif choice == "0":
            break

        elif choice == "+":
            ai_income_bookkeeping()

        elif choice == "1":
            while True:
                print("\n支出")
                print("1 语音记账")
                print("2 查看支出记录")
                print("3 搜索账单")
                print("4 消费统计（含收支对比）")
                print("5 消费图表")
                print("6 导出Excel")
                print("7 删除记录")
                print("8 AI记账（支出）")
                print("9 撤回删除")
                print("10 分类消费明细")
                print("\n收入")
                print("11 记录收入")
                print("12 查看收入记录")
                print("\n0 返回上级 / 退出")

                c = input("请选择：").strip()

                if c == "1":
                    voice_bookkeeping_with_edit()

                elif c == "2":
                    show_records()

                elif c == "3":
                    search_item()

                elif c == "4":
                    show_stats()

                elif c == "5":
                    show_chart()

                elif c == "6":
                    export_excel()

                elif c == "7":
                    delete_record()

                elif c == "8":
                    ai_bookkeeping()

                elif c == "9":
                    undo_delete()

                elif c == "10":
                    show_category_detail()

                elif c == "11":
                    ai_income_bookkeeping()

                elif c == "12":
                    show_income_records()

                elif c == "0" or c == "":
                    break

                else:
                    print("输入错误，请输入 0～12")

        elif choice.startswith("+"):
            ai_income_bookkeeping(prefilled=choice[1:].strip())

        else:
            ai_bookkeeping(prefilled=choice)


if __name__ == "__main__":
    main()