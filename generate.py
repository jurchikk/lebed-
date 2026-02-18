#!/usr/bin/env python3
"""
Генератор HTML-страницы из Excel-файла.

Столбцы Excel:
  Title, Description, h1, sl1, sl2, sl3,
  text1, text2, text3, slots_label, pay, footer1, footer2

Использование:
  python generate.py data.xlsx
  python generate.py data.xlsx -o output.html
"""

import argparse
import sys

try:
    import openpyxl
except ImportError:
    print("Установите openpyxl:  pip install openpyxl")
    sys.exit(1)


TEMPLATE = """\
<!DOCTYPE html>
<html lang="ru">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>{title}</title>
<meta name="description" content="{description}">
<style>
*,*::before,*::after{{box-sizing:border-box;margin:0;padding:0}}
:root{{
  --bg:#1a1a2e;
  --bg-card:#16213e;
  --bg-dark:#0f0f23;
  --accent:#e63946;
  --accent-hover:#ff1744;
  --gold:#ffd700;
  --gold-dim:#c7a600;
  --text:#eaeaea;
  --text-muted:#a0a0b8;
  --radius:12px;
}}
body{{
  font-family:'Segoe UI',Roboto,Arial,sans-serif;
  background:var(--bg);
  color:var(--text);
  line-height:1.6;
  min-height:100vh;
}}
a{{color:var(--gold);text-decoration:none}}
a:hover{{color:var(--accent-hover)}}

/* ---------- header ---------- */
.header{{
  background:linear-gradient(135deg,var(--bg-dark) 0%,#1b1040 50%,var(--bg-dark) 100%);
  border-bottom:2px solid var(--accent);
  padding:32px 24px;
  text-align:center;
}}
.header h1{{
  font-size:clamp(1.8rem,5vw,3rem);
  background:linear-gradient(90deg,var(--gold),var(--accent));
  -webkit-background-clip:text;
  -webkit-text-fill-color:transparent;
  background-clip:text;
  margin-bottom:8px;
}}

/* ---------- slots ---------- */
.slots{{
  display:grid;
  grid-template-columns:repeat(auto-fit,minmax(280px,1fr));
  gap:24px;
  max-width:1100px;
  margin:40px auto;
  padding:0 24px;
}}
.slots-title{{
  text-align:center;
  font-size:1.6rem;
  color:var(--gold);
  margin:40px 0 0;
  text-transform:uppercase;
  letter-spacing:2px;
}}
.slot-card{{
  background:var(--bg-card);
  border:1px solid rgba(255,215,0,.15);
  border-radius:var(--radius);
  padding:28px 24px;
  text-align:center;
  transition:transform .2s,box-shadow .2s;
}}
.slot-card:hover{{
  transform:translateY(-4px);
  box-shadow:0 8px 32px rgba(230,57,70,.25);
}}
.slot-card h3{{
  font-size:1.25rem;
  color:var(--gold);
  margin-bottom:12px;
}}
.slot-card p{{
  color:var(--text-muted);
  font-size:.95rem;
}}

/* ---------- pay ---------- */
.pay{{
  max-width:900px;
  margin:48px auto;
  padding:32px 24px;
  background:var(--bg-card);
  border-radius:var(--radius);
  border-left:4px solid var(--accent);
  text-align:center;
}}
.pay h2{{
  color:var(--gold);
  margin-bottom:12px;
  font-size:1.4rem;
}}
.pay p{{color:var(--text-muted)}}

/* ---------- cta ---------- */
.cta{{
  text-align:center;
  margin:40px 0;
}}
.cta a{{
  display:inline-block;
  padding:16px 48px;
  background:linear-gradient(135deg,var(--accent),#b71c1c);
  color:#fff;
  font-size:1.1rem;
  font-weight:700;
  border-radius:50px;
  text-transform:uppercase;
  letter-spacing:1px;
  transition:background .3s,transform .15s;
}}
.cta a:hover{{
  background:linear-gradient(135deg,var(--accent-hover),var(--accent));
  transform:scale(1.04);
}}

/* ---------- footer ---------- */
.footer{{
  background:var(--bg-dark);
  border-top:2px solid var(--accent);
  padding:32px 24px;
  text-align:center;
  color:var(--text-muted);
  font-size:.85rem;
}}
.footer p+p{{margin-top:8px}}

/* ---------- responsive ---------- */
@media(max-width:600px){{
  .slots{{grid-template-columns:1fr}}
  .header{{padding:24px 16px}}
}}
</style>
</head>
<body>

<header class="header">
  <h1>{h1}</h1>
</header>

<p class="slots-title">{slots_label}</p>

<section class="slots">
  <div class="slot-card">
    <h3>{sl1}</h3>
    <p>{text1}</p>
  </div>
  <div class="slot-card">
    <h3>{sl2}</h3>
    <p>{text2}</p>
  </div>
  <div class="slot-card">
    <h3>{sl3}</h3>
    <p>{text3}</p>
  </div>
</section>

<section class="pay">
  <h2>Платежи</h2>
  <p>{pay}</p>
</section>

<footer class="footer">
  <p>{footer1}</p>
  <p>{footer2}</p>
</footer>

</body>
</html>
"""

EXPECTED_COLUMNS = [
    "Title", "Description", "h1",
    "sl1", "sl2", "sl3",
    "text1", "text2", "text3",
    "slots_label", "pay",
    "footer1", "footer2",
]


def read_excel(path: str) -> list[dict]:
    """Читает xlsx и возвращает список словарей (по строке на каждую страницу)."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.active

    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        sys.exit("Excel-файл пуст.")

    header = [str(c).strip() if c else "" for c in rows[0]]

    # Проверяем наличие нужных столбцов
    missing = [col for col in EXPECTED_COLUMNS if col not in header]
    if missing:
        sys.exit(f"В Excel не хватает столбцов: {', '.join(missing)}\nНайденные: {header}")

    col_idx = {name: header.index(name) for name in EXPECTED_COLUMNS}

    results = []
    for row in rows[1:]:
        if all(c is None for c in row):
            continue
        data = {}
        for name in EXPECTED_COLUMNS:
            val = row[col_idx[name]] if col_idx[name] < len(row) else ""
            data[name] = str(val).strip() if val else ""
        results.append(data)

    wb.close()
    return results


def escape(text: str) -> str:
    """Минимальный HTML-escape."""
    return (
        text.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def generate_html(data: dict) -> str:
    safe = {k: escape(v) for k, v in data.items()}
    return TEMPLATE.format(**safe)


def main():
    parser = argparse.ArgumentParser(description="Генерация HTML из Excel")
    parser.add_argument("excel", help="Путь к .xlsx файлу")
    parser.add_argument("-o", "--output", help="Имя выходного файла (по умолчанию: index.html или <title>.html)")
    args = parser.parse_args()

    rows = read_excel(args.excel)
    if not rows:
        sys.exit("В Excel нет данных (только заголовок).")

    for i, data in enumerate(rows):
        if args.output and len(rows) == 1:
            out_name = args.output
        elif args.output:
            base, ext = args.output.rsplit(".", 1) if "." in args.output else (args.output, "html")
            out_name = f"{base}_{i+1}.{ext}"
        else:
            slug = data.get("Title", "").replace(" ", "_")[:40] or f"page_{i+1}"
            out_name = f"{slug}.html"

        html = generate_html(data)
        with open(out_name, "w", encoding="utf-8") as f:
            f.write(html)
        print(f"✔ {out_name}")

    print(f"\nГотово: {len(rows)} файл(ов)")


if __name__ == "__main__":
    main()
