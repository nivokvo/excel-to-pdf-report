"""Папка Excel-выгрузок -> один PDF-отчёт.

Собирает все .xlsx/.csv из папки (например, продажи по филиалам), сама находит нужные
колонки по похожим названиям («Дата», «дата продажи», «Сумма, BYN»...), склеивает,
проверяет данные и делает PDF: итоги по филиалам, динамика по неделям, топ товаров,
список проблем в данных (пустые суммы, дубли, кривые даты).

Запуск:  python3 report.py папка_с_выгрузками [отчёт.pdf]
Windows: перетащить папку на report.bat
"""
import os, re, sys, datetime as dt
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib import colors
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image

ALIASES = {
    "date": ["дата", "дата продажи", "дата документа", "date", "период"],
    "product": ["товар", "наименование", "номенклатура", "product", "позиция", "услуга"],
    "qty": ["количество", "кол-во", "кол", "qty", "шт"],
    "amount": ["сумма", "выручка", "сумма byn", "итого", "amount", "стоимость"],
}


def norm(s):
    return re.sub(r"[^a-zа-яё0-9 -]", "", str(s).lower().replace("ё", "е")).strip()


def map_columns(cols):
    """Ищет колонку под каждое поле: сначала точное имя, потом начало названия."""
    found = {}
    names = {c: norm(c) for c in cols}
    for field, al in ALIASES.items():
        for c, n in names.items():
            if n in al or any(n.startswith(a) for a in al):
                found.setdefault(field, c)
    return found


def read_one(path):
    if path.lower().endswith(".csv"):
        df = pd.read_csv(path, sep=None, engine="python", encoding="utf-8-sig")
    else:
        df = pd.read_excel(path)
    m = map_columns(df.columns)
    missing = [f for f in ("date", "amount") if f not in m]
    if missing:
        return None, f"{os.path.basename(path)}: нет колонок {', '.join(missing)}"
    out = pd.DataFrame({f: df[c] for f, c in m.items()})
    out["source"] = os.path.splitext(os.path.basename(path))[0]
    return out, None


def load(folder):
    frames, problems = [], []
    files = sorted(f for f in os.listdir(folder) if f.lower().endswith((".xlsx", ".xls", ".csv")) and not f.startswith("~$"))
    for f in files:
        df, err = read_one(os.path.join(folder, f))
        if err:
            problems.append(err)
        else:
            frames.append(df)
    if not frames:
        sys.exit("в папке нет подходящих выгрузок")
    return pd.concat(frames, ignore_index=True), problems, len(files)


def clean(df, problems):
    """Приводит типы и записывает, что пришлось выкинуть."""
    df = df.copy()
    df["amount"] = pd.to_numeric(df["amount"].astype(str).str.replace(" ", "").str.replace("\u00a0", "").str.replace(",", "."), errors="coerce")
    df["date"] = pd.to_datetime(df["date"], errors="coerce", dayfirst=True)
    for col, what in (("amount", "пустая или нечисловая сумма"), ("date", "непонятная дата")):
        bad = df[df[col].isna()]
        for src, n in bad.groupby("source").size().items():
            problems.append(f"{src}: {what}, строк: {n}")
    df = df.dropna(subset=["amount", "date"])
    dup = df.duplicated(keep="first")
    for src, n in df[dup].groupby("source").size().items():
        problems.append(f"{src}: убрано дублей: {n}")
    return df[~dup]


def font():
    for p in ("/System/Library/Fonts/Supplemental/Arial Unicode.ttf", "/System/Library/Fonts/Supplemental/Arial.ttf",
              "C:/Windows/Fonts/arial.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"):
        if os.path.exists(p):
            pdfmetrics.registerFont(TTFont("U", p))
            return "U"
    return "Helvetica"


def money(x):
    return f"{x:,.0f}".replace(",", " ")


def table(rows, widths, f):
    t = Table(rows, colWidths=widths)
    t.setStyle(TableStyle([("FONT", (0, 0), (-1, -1), f, 9), ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#e8eef5")),
                           ("GRID", (0, 0), (-1, -1), 0.3, colors.grey), ("ALIGN", (1, 1), (-1, -1), "RIGHT")]))
    return t


def build_pdf(df, problems, nfiles, out):
    f = font()
    st = getSampleStyleSheet()
    for s in st.byName.values():
        s.fontName = f
    story = [Paragraph("Сводный отчёт по выгрузкам", st["Title"]),
             Paragraph(f"Файлов: {nfiles}. Строк в отчёте: {len(df)}. Период: {df.date.min():%d.%m.%Y} — {df.date.max():%d.%m.%Y}. "
                       f"Выручка: {money(df.amount.sum())}.", st["Normal"]), Spacer(1, 6 * mm)]

    by_src = df.groupby("source").amount.agg(["sum", "count"]).sort_values("sum", ascending=False)
    rows = [["Источник", "Выручка", "Строк", "Доля"]] + [[s, money(r["sum"]), int(r["count"]), f"{r['sum'] / df.amount.sum():.0%}"] for s, r in by_src.iterrows()]
    story += [Paragraph("Итоги по источникам", st["Heading2"]), table(rows, [70 * mm, 35 * mm, 25 * mm, 25 * mm], f), Spacer(1, 6 * mm)]

    weekly = df.set_index("date").groupby("source").amount.resample("W-MON").sum().unstack(0).fillna(0)
    fig, ax = plt.subplots(figsize=(7, 3))
    weekly.sum(axis=1).plot(ax=ax, marker="o")
    ax.set_title("Выручка по неделям"); ax.set_xlabel(""); ax.grid(alpha=.3)
    ax.set_xticks(weekly.index); ax.set_xticklabels([d.strftime("%d.%m") for d in weekly.index], rotation=45, fontsize=8)
    png = out + ".week.png"
    fig.tight_layout(); fig.savefig(png, dpi=150); plt.close(fig)
    story += [Image(png, width=170 * mm, height=73 * mm), Spacer(1, 4 * mm)]

    if "product" in df:
        top = df.groupby("product").amount.sum().sort_values(ascending=False).head(10)
        rows = [["Товар", "Выручка"]] + [[str(p)[:60], money(v)] for p, v in top.items()]
        story += [Paragraph("Топ-10 товаров", st["Heading2"]), table(rows, [120 * mm, 35 * mm], f), Spacer(1, 6 * mm)]

    story.append(Paragraph("Проблемы в данных", st["Heading2"]))
    story += [Paragraph("• " + p, st["Normal"]) for p in problems] or [Paragraph("Не найдено.", st["Normal"])]
    SimpleDocTemplate(out, pagesize=A4, leftMargin=18 * mm, rightMargin=18 * mm).build(story)
    os.remove(png)


def main():
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    folder = sys.argv[1]
    out = sys.argv[2] if len(sys.argv) > 2 else os.path.join(folder, f"отчёт-{dt.date.today():%Y-%m-%d}.pdf")
    df, problems, n = load(folder)
    df = clean(df, problems)
    build_pdf(df, problems, n, out)
    print(f"готово: {out} ({len(df)} строк из {n} файлов, проблем {len(problems)})")


if __name__ == "__main__":
    main()
