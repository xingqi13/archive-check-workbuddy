from pathlib import Path
from openpyxl import Workbook

root = Path("demo")
files = root / "交付副本"
files.mkdir(parents=True)
for name, body in [
    ("设计说明.txt", "教学样例甲"),
    ("现场照片清单.txt", "教学样例乙"),
    ("现场照片清单_副本.txt", "教学样例乙"),
    ("竣工图_草稿.txt", "样例草稿"),
    ("一版/会审纪要.txt", "纪要原版"),
    ("二版/会审纪要.txt", "纪要修订版"),
]:
    item = files / name
    item.parent.mkdir(exist_ok=True)
    with item.open("x", encoding="utf-8") as f:
        f.write(body)
book = Workbook()
sheet = book.active
sheet.append(["分组", "资料项", "关键词", "最少份数", "排除词"])
for item, count in [("设计说明", 1), ("现场照片清单", 2), ("竣工图", 1), ("会审纪要", 1)]:
    sheet.append(["虚构项目", item, item, count, "草稿"])
with (root / "清单.xlsx").open("xb") as f:
    book.save(f)
