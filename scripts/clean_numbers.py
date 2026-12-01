"""
号码池清洗脚本 —— 数字外呼公司专用
功能：去重、格式标准化、黑名单匹配、历史意向预分类
用法：python clean_numbers.py 输入.xlsx [-b 黑名单.xlsx] [-h 历史通话.xlsx] [-o 输出.xlsx]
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


# ── 历史意向预分类 ──

def load_history(path):
    """加载历史通话 Excel，返回 {号码: 意向标签} 字典"""
    df = pd.read_excel(path)
    phone_col = find_number_column(df)
    if not phone_col:
        raise ValueError(f"历史文件 {path} 里没找到号码列")

    # 找意向/标签列
    label_col = None
    for col in df.columns:
        cl = str(col).lower()
        if any(h in cl for h in ["意向", "标签", "等级", "分类", "结果", "label", "tag", "intent", "level"]):
            label_col = col
            break

    if not label_col:
        print(f"  ⚠️ 历史文件里没找到意向标签列，只做号码匹配")
        phones = df[phone_col].apply(normalize_phone).dropna().unique().tolist()
        return {p: "曾出现" for p in phones}

    result = {}
    for _, row in df.iterrows():
        phone = normalize_phone(row[phone_col])
        if phone:
            label = str(row[label_col]).strip() if pd.notna(row[label_col]) else "未知"
            result[phone] = label

    print(f"  📋 历史加载：{len(result)} 条（含意向标签）")
    return result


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

    # 6. 历史意向预分类
    history = {}
    if args.history:
        print(f"\n📊 加载历史：{args.history}")
        history = load_history(args.history)
        df_dedup["_历史意向"] = df_dedup["_clean_phone"].apply(
            lambda p: history.get(p, "") if p else ""
        )
        hit = df_dedup["_历史意向"].astype(bool).sum()
        print(f"  匹配到历史记录：{hit} 条")
    else:
        df_dedup["_历史意向"] = ""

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
    marker_cols = ["_clean_phone", "_黑名单", "_历史意向"]
    cols = [c for c in cols if c not in marker_cols] + [c for c in marker_cols if c in cols]
    df_final = df_final[cols]

    df_final.to_excel(out_path, index=False)

    # 9. 统计汇总
    print(f"\n✅ 清洗完成")
    print(f"  最终有效号码：{len(df_final)} 条")
    print(f"  无效号码：{invalid_count} 条")
    print(f"  重复删除：{dup_count} 条")
    if blacklist:
        print(f"  黑名单过滤：{hit if 'hit' in dir() else 0} 条")
    if history:
        print(f"  历史匹配：{sum(1 for v in df_final['_历史意向'] if v)} 条")
    print(f"\n📄 输出文件：{out_path}")

    # 打印输出目录里的完整统计（包括被过滤的，方便用户核对）
    if history or blacklist:
        summary_path = out_path.replace(".xlsx", "_统计.txt")
        with open(summary_path, "w", encoding="utf-8") as f:
            f.write(f"号码池清洗报告 — {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
            f.write(f"{'='*50}\n")
            f.write(f"原始行数：{len(df)}\n")
            f.write(f"格式化有效：{df['_clean_phone'].notna().sum()}\n")
            f.write(f"无效号码：{invalid_count}\n")
            f.write(f"重复删除：{dup_count}\n")
            f.write(f"黑名单过滤：{(df_dedup['_黑名单'] != '').sum()}\n")
            f.write(f"最终有效：{len(df_final)}\n")
            if history:
                f.write(f"\n历史意向分布：\n")
                for label, cnt in df_final["_历史意向"].value_counts().items():
                    if label:
                        f.write(f"  {label}: {cnt}\n")
        print(f"📄 统计报告：{summary_path}")


if __name__ == "__main__":
    main()
