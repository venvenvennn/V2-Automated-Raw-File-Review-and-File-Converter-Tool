"""Creates test_data_2M.txt and layout_2M.xlsx."""
import random
import openpyxl

TOTAL, DUPS, SPECIAL, SHORT, LONG = 2_000_000, 500, 300, 200, 100
random.seed(42)

# ---------- layout (xlsx) ----------
layout = [("CustomerID", 10), ("FirstName", 15), ("LastName", 15), ("BirthDate", 8),
          ("City", 15), ("AccountNo", 12), ("Amount", 12), ("Status", 1)]
wb = openpyxl.Workbook()
ws = wb.active
ws.append(["Field Name", "Start Position", "End Position", "Length"])
start = 1
for name, size in layout:
    ws.append([name, start, start + size - 1, size])
    start += size
wb.save("layout_2M.xlsx")

# ---------- data (txt) ----------
first = ["JUAN", "MARIA", "JOSE", "ANA", "PEDRO", "LIZA", "WEI", "JOHN", "GRACE", "MARK"]
last = ["SANTOS", "REYES", "CRUZ", "LIM", "GARCIA", "TAN", "CHEN", "SMITH", "RAMOS", "UY"]
city = ["MANILA", "CEBU", "DAVAO", "PASIG", "TAGUIG", "MAKATI", "BAGUIO", "ILOILO"]

# Each planted error goes on its own line, so the counts do not overlap.
picked = random.sample(range(1, TOTAL), DUPS * 2 + SPECIAL + SHORT + LONG)
src, dst = picked[:DUPS], picked[DUPS:DUPS * 2]
rest = picked[DUPS * 2:]
special = set(rest[:SPECIAL])
short = set(rest[SPECIAL:SPECIAL + SHORT])
long_ = set(rest[SPECIAL + SHORT:])
copy_of = {max(a, b): min(a, b) for a, b in zip(src, dst)}
originals, saved = set(copy_of.values()), {}

with open("test_data_2M.txt", "w", encoding="utf-8", newline="\r\n") as f:
    for i in range(TOTAL):
        if i in copy_of:
            f.write(saved[copy_of[i]] + "\n")
            continue
        name = random.choice(first)
        if i in special:
            name = name[:-1] + random.choice("!,.&*#@")
        line = (f"{i + 1:010d}{name:<15}{random.choice(last):<15}"
                f"{random.randint(1950, 2005)}{random.randint(1, 12):02d}{random.randint(1, 28):02d}"
                f"{random.choice(city):<15}{random.randrange(10**12):012d}"
                f"{random.randrange(10**7):012d}{random.choice('AI')}")
        if i in short:
            line = line[:-3]
        if i in long_:
            line += "XX"
        if i in originals:
            saved[i] = line
        f.write(line + "\n")
print("Done")