"""OmniView 代码视图示例：数据清洗小工具。"""
import csv
import sys
from collections import Counter

def load_rows(path: str):
    """读取 CSV，返回字典列表。"""
    with open(path, newline="", encoding="utf-8") as fh:
        return [row for row in csv.DictReader(fh) if row.get("amount")]

def top_cities(rows, n=5):
    # 统计订单最多的城市
    counter = Counter(r["city"] for r in rows)
    return counter.most_common(n)

if __name__ == "__main__":
    data = load_rows(sys.argv[1])
    for city, cnt in top_cities(data):
        print(f"{city}: {cnt}")
