"""Генерирует 20 тестовых выгрузок с разными названиями колонок и типичными ошибками."""
import random, datetime as dt, pandas as pd
random.seed(3)
goods = ["Кофе зерновой 1 кг", "Чай чёрный", "Сироп ванильный", "Стаканы 300 мл", "Молоко 3,2%", "Круассан", "Капсулы", "Шоколад горький"]
heads = [("Дата", "Товар", "Количество", "Сумма"), ("Дата продажи", "Наименование", "Кол-во", "Выручка"),
         ("date", "product", "qty", "amount"), ("Дата документа", "Номенклатура", "Шт", "Сумма, BYN")]
for i in range(1, 21):
    h = heads[i % 4]; rows = []
    for _ in range(random.randint(60, 140)):
        d = dt.date(2026, 10, 1) + dt.timedelta(days=random.randint(0, 74))
        q = random.randint(1, 12); s = round(q * random.uniform(3, 40), 2)
        rows.append([d.strftime("%d.%m.%Y"), random.choice(goods), q, s])
    rows += [rows[0], [rows[1][0], "Круассан", 2, ""], ["31.02.2026", "Чай чёрный", 1, 5]] if i % 5 == 0 else []
    pd.DataFrame(rows, columns=h).to_excel(f"sample/филиал-{i:02d}.xlsx", index=False)
