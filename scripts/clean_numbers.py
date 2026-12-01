"""
号码池清洗脚本 —— 数字外呼公司专用
功能：去重、格式标准化、黑名单匹配、历史意向预分类、通话有效性预判
用法：python clean_numbers.py 输入.xlsx [-b 黑名单.xlsx] [-H 历史通话.xlsx] [-o 输出.xlsx]
"""

import argparse
import re
import os
import sys
from datetime import datetime

try:
    import pandas as pd
    from openpyxl import load_workbook
except ImportError as e:
    print(f"❌ 缺少依赖：{e}")
    print("请先 pip install pandas openpyxl")
    sys.exit(1)


# ── 号码列名智能匹配 ──

COLUMN_HINTS = [
    "电话", "手机", "手机号", "号码", "电话号", "电话号码",
    "phone", "Phone", "PHONE", "tel", "Tel", "TEL",
    "mobile", "Mobile", "MOBILE",
]


def find_number_column(df):
    """从所有列里找最像号码的那一列"""
    for col in df.columns:
        col_lower = str(col).lower()
        for hint in COLUMN_HINTS:
            if hint.lower() in col_lower:
                return col
    # 没找到关键词，扫描值的内容——哪列最像手机号
    for col in df.columns:
        sample = df[col].dropna().astype(str).head(20)
        hits = sum(1 for v in sample if is_like_phone(v))
        if hits >= max(3, len(sample) * 0.4):
            return col
    return None


def is_like_phone(s):
    """判断一个字符串是不是像手机号"""
    s = str(s).strip()
    # 去掉常见分隔符后，纯数字应该有 11 位或带 +86/86 前缀
    digits = re.sub(r"[^\d]", "", s)
    if digits.startswith("86") and len(digits) >= 13:
        digits = digits[2:]
    return len(digits) == 11 and digits.startswith(("13", "14", "15", "16", "17", "18", "19"))


# ── 号码格式化 ──

def normalize_phone(raw):
    """把各种乱七八糟格式的号码统一成 '13800138000' 这样的纯 11 位数字"""
    if pd.isna(raw):
        return None
    s = str(raw).strip()
    # 去掉所有非数字字符
    digits = re.sub(r"[^\d]", "", s)
    # 处理国家码
    if digits.startswith("86") and len(digits) >= 13:
        digits = digits[2:]
    elif digits.startswith("0086") and len(digits) >= 15:
        digits = digits[4:]
    # 处理 0 开头的区号前缀（比如 013800138000）
    if digits.startswith("0") and len(digits) >= 12:
        digits = digits[1:]
    # 校验：11 位 + 正确的号段
    if len(digits) == 11 and digits.startswith(("13", "14", "15", "16", "17", "18", "19")):
        return digits
    # 短号或无效
    return None


# ── 黑名单匹配 ──

def load_blacklist(path):
    """加载黑名单 Excel，返回归一化后的号码集合"""
    df = pd.read_excel(path)
    col = find_number_column(df)
    if not col:
        raise ValueError(f"黑名单文件 {path} 里没找到号码列")
    phones = df[col].apply(normalize_phone).dropna().unique().tolist()
    print(f"  📋 黑名单加载：{len(phones)} 条")
    return set(phones)


# ── 通话结果列智能识别 + 有效性预判 ──

STATUS_COL_HINTS = [
    "通话结果", "呼叫结果", "呼叫状态", "通话状态", "接通状态", "呼叫结果",
    "disposition", "Disposition", "status", "Status", "result", "Result",
    "call_status", "call_result", "outcome",
]

# 关键词 → 预判标签（精确匹配，区分"死亡"和"暂时未接"）
INVALID_PATTERNS = {
    # 确定无效（基本可以放心过滤）
    "无效": [
        "空号", "空号码", "号码不存在", "停机", "已停机", "销号", "已销号", "拆机", "已拆机",
        "out of service", "invalid number", "not exist", "disconnected", "deactivated",
    ],
    # 不确定无效（多次未接可能只是对方忙）
    "注意": [
        "关机", "已关机", "不在服务区", "无法接通", "联系不上",
        "拒接", "用户正忙", "忙音", "占线",
        "未接", "无人接听", "no answer", "busy", "rejected", "unreachable",
        "power off", "not reachable",
    ],
}


def find_status_column(df):
    """从历史通话表里找"呼叫结果/通话状态"那一列"""
    for col in df.columns:
        cl = str(col).lower()
        for hint in STATUS_COL_HINTS:
            if hint.lower() == cl or hint.lower() in cl:
                return col
    return None


def predict_validity(status_text):
    """
    根据单条通话结果文本判断有效性预判。
    返回："" / "⚠️历史无效" / "⚠️历史多次未接" / "⚠️历史拒接"
    """
    if not status_text or pd.isna(status_text):
        return ""
    s = str(status_text).strip().lower()

    # 1. 确定无效
    for kw in INVALID_PATTERNS["无效"]:
        if kw.lower() in s:
            return "⚠️历史无效"

    # 2. 不确定（未接/拒接/关机）——标记给人工看，不自动过滤
    for kw in ["未接", "无人接听", "no answer"]:
        if kw.lower() in s:
            return "⚠️历史未接"
    for kw in ["拒接", "rejected"]:
        if kw.lower() in s:
            return "⚠️历史拒接"
    for kw in ["关机", "不在服务区", "无法接通", "power off", "not reachable", "unreachable"]:
        if kw.lower() in s:
            return "⚠️历史无法接通"

    return ""


def load_history(path):
    """
    加载历史通话 Excel，返回 (意向标签字典, 有效性预判字典)。
    同时识别"意向列"和"通话结果列"。
    """
    df = pd.read_excel(path)
    phone_col = find_number_column(df)
    if not phone_col:
        raise ValueError(f"历史文件 {path} 里没找到号码列")

    # 找意向/标签列
    label_col = None
    for col in df.columns:
        cl = str(col).lower()
        if any(h in cl for h in ["意向", "标签", "等级", "分类", "结果", "label", "tag", "intent", "level"]):
            # 别把通话结果列当成意向列
            if find_status_column(df) and col == find_status_column(df):
                continue
            label_col = col
            break

    # 找通话结果列
    status_col = find_status_column(df)

    intent_map = {}    # {phone: 意向标签}
    validity_map = {}  # {phone: 有效性预判}

    if label_col:
        for _, row in df.iterrows():
            phone = normalize_phone(row[phone_col])
            if phone and phone not in intent_map:
                label = str(row[label_col]).strip() if pd.notna(row[label_col]) else ""
                if label:
                    intent_map[phone] = label
    else:
        # 没意向列，只做号码匹配
        all_phones = df[phone_col].apply(normalize_phone).dropna().unique().tolist()
        intent_map = {p: "曾出现" for p in all_phones}

    if status_col:
        # 同一号码如果多次外呼，取"最差"状态
        for _, row in df.iterrows():
            phone = normalize_phone(row[phone_col])
            if not phone:
                continue
            status = predict_validity(row[status_col])
            if not status:
                continue
            # 优先级：历史无效 > 拒接 > 未接 > 无法接通
            priority = {"⚠️历史无效": 4, "⚠️历史拒接": 3, "⚠️历史未接": 2, "⚠️历史无法接通": 1}
            old = validity_map.get(phone, "")
            if not old or priority.get(status, 0) > priority.get(old, 0):
                validity_map[phone] = status
        print(f"  📋 通话结果列：「{status_col}」")

    print(f"  📋 历史加载：{len(intent_map)} 条意向 / {len(validity_map)} 条有效性预判")
    return intent_map, validity_map


# ── 主流程 ──

def main():
    parser = argparse.ArgumentParser(description="外呼号码池清洗工具")
    parser.add_argument("input", help="输入 Excel（待清洗号码池）")
    parser.add_argument("-b", "--blacklist", help="黑名单 Excel（可选）")
    parser.add_argument("-H", "--history", help="历史通话 Excel（可选，用于预分类）")
    parser.add_argument("-o", "--output", help="输出路径（可选，默认自动生成）")
    args = parser.parse_args()

    # 1. 读输入
    print(f"\n📂 读取：{args.input}")
    df = pd.read_excel(args.input)
    print(f"  原始行数：{len(df)}")

    # 2. 找号码列
    phone_col = find_number_column(df)
    if not phone_col:
        print("❌ 没找到号码列，请确认 Excel 里有「电话/手机/phone」相关列")
        print(f"  当前列：{list(df.columns)}")
        sys.exit(1)
    print(f"  识别号码列：「{phone_col}」")

    # 3. 格式化号码
    df["_clean_phone"] = df[phone_col].apply(normalize_phone)
    invalid_count = df["_clean_phone"].isna().sum()
    print(f"  格式化有效：{df['_clean_phone'].notna().sum()} / {len(df)}")
    if invalid_count:
        print(f"  ⚠️ 无效号码（已标记）：{invalid_count} 条")

    # 4. 去重
    dup_count = df["_clean_phone"].duplicated().sum()
    df_dedup = df.drop_duplicates(subset=["_clean_phone"], keep="first").copy()
    # 但要把无效号码也保留（让用户看到哪些是无效的）
    print(f"  去重：删除 {dup_count} 条重复，剩余 {len(df_dedup)} 行")

    # 5. 黑名单匹配
    blacklist = set()
    if args.blacklist:
        print(f"\n🚫 加载黑名单：{args.blacklist}")
        blacklist = load_blacklist(args.blacklist)
        df_dedup["_黑名单"] = df_dedup["_clean_phone"].apply(
            lambda p: "🚫黑名单" if p and p in blacklist else ""
        )
        hit = (df_dedup["_黑名单"] != "").sum()
        print(f"  命中黑名单：{hit} 条")
    else:
        df_dedup["_黑名单"] = ""

    # 6. 历史意向预分类 + 有效性预判
    intent_map = {}
    validity_map = {}
    if args.history:
        print(f"\n📊 加载历史：{args.history}")
        intent_map, validity_map = load_history(args.history)
        df_dedup["_历史意向"] = df_dedup["_clean_phone"].apply(
            lambda p: intent_map.get(p, "") if p else ""
        )
        df_dedup["_有效性预判"] = df_dedup["_clean_phone"].apply(
            lambda p: validity_map.get(p, "") if p else ""
        )
        intent_hit = df_dedup["_历史意向"].astype(bool).sum()
        validity_hit = df_dedup["_有效性预判"].astype(bool).sum()
        print(f"  匹配到历史记录：{intent_hit} 条")
        print(f"  有效性预判命中：{validity_hit} 条")

        # 如果有"历史无效"的，也过滤掉（和黑名单同等对待）
        invalid_hit = df_dedup["_有效性预判"].str.contains("历史无效", na=False).sum()
        if invalid_hit:
            print(f"  🚫 历史无效号（自动过滤）：{invalid_hit} 条")
            df_dedup.loc[df_dedup["_有效性预判"].str.contains("历史无效", na=False), "_黑名单"] = "🚫历史无效"
    else:
        df_dedup["_历史意向"] = ""
        df_dedup["_有效性预判"] = ""

    # 7. 最终有效池
    # 排除黑名单 + 号码有效的
    final_mask = (df_dedup["_clean_phone"].notna()) & (df_dedup["_黑名单"] == "")
    df_final = df_dedup[final_mask].copy()

    # 8. 输出
    if args.output:
        out_path = args.output
    else:
        base = os.path.splitext(args.input)[0]
        ts = datetime.now().strftime("%H%M%S")
        out_path = f"{base}_已清洗_{ts}.xlsx"

    # 调整列顺序：号码列移到最前，清洗标记放最后
    cols = [phone_col] + [c for c in df_final.columns if c != phone_col]
    # 把内部标记列移到末尾
    marker_cols = ["_clean_phone", "_黑名单", "_历史意向", "_有效性预判"]
    cols = [c for c in cols if c not in marker_cols] + [c for c in marker_cols if c in cols]
    df_final = df_final[cols]

    df_final.to_excel(out_path, index=False)

    # 9. 统计汇总
    blacklist_hit = (df_dedup["_黑名单"] != "").sum()
    intent_hit_total = df_dedup["_历史意向"].astype(bool).sum()
    validity_hit_total = df_dedup["_有效性预判"].astype(bool).sum()

    print(f"\n✅ 清洗完成")
    print(f"  最终有效号码：{len(df_final)} 条")
    print(f"  无效号码（格式）：{invalid_count} 条")
    print(f"  重复删除：{dup_count} 条")
    if blacklist or (history if 'history' in locals() else False):
        print(f"  黑名单+历史无效过滤：{blacklist_hit} 条")
    if intent_map:
        print(f"  历史意向匹配：{intent_hit_total} 条")
    if validity_map:
        print(f"  有效性预判命中：{validity_hit_total} 条")
        # 显示各预判类型分布
        for label, cnt in df_final["_有效性预判"].value_counts().items():
            if label:
                print(f"    {label}: {cnt}")

    print(f"\n📄 输出文件：{out_path}")

    # 统计报告 txt
    if intent_map or blacklist or validity_map:
        summary_path = out_path.replace(".xlsx", "_统计.txt")
        with open(summary_path, "w", encoding="utf-8") as f:
            f.write(f"号码池清洗报告 — {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
            f.write(f"{'='*50}\n")
            f.write(f"原始行数：{len(df)}\n")
            f.write(f"格式化有效：{df['_clean_phone'].notna().sum()}\n")
            f.write(f"无效号码（格式）：{invalid_count}\n")
            f.write(f"重复删除：{dup_count}\n")
            f.write(f"黑名单+历史无效过滤：{blacklist_hit}\n")
            f.write(f"最终有效：{len(df_final)}\n")
            if intent_map:
                f.write(f"\n历史意向分布：\n")
                for label, cnt in df_final["_历史意向"].value_counts().items():
                    if label:
                        f.write(f"  {label}: {cnt}\n")
            if validity_map:
                f.write(f"\n有效性预判分布：\n")
                for label, cnt in df_final["_有效性预判"].value_counts().items():
                    if label:
                        f.write(f"  {label}: {cnt} ({cnt/len(df_final)*100:.1f}%)\n")
        print(f"📄 统计报告：{summary_path}")


if __name__ == "__main__":
    main()
