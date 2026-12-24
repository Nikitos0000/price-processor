"""
Генератор демонстрационных 'грязных' прайс-листов.

Создаёт в папке `data/` два Excel-файла от разных поставщиков:
- разные названия колонок;
- дубли артикулов;
- пустые строки;
- цены с текстом, пробелами и символами валют.
"""

from pathlib import Path

import pandas as pd


def make_supplier1() -> pd.DataFrame:
    """Поставщик №1 — колонки: 'Код товара' / 'Наименование' / 'Стоимость, руб'."""
    data = {
        "Код товара": [
            "SKU-001", "SKU-002", "SKU-003", "SKU-004", "SKU-005",
            "SKU-006", "SKU-002", "", "SKU-007", "SKU-008",
        ],
        "Наименование": [
            "Кроссовки Nike Air", "Футболка Adidas", "Джинсы Levi's 501",
            "Кепка Puma", "Носки H&M (5 пар)", "Куртка Columbia зимняя",
            "Футболка Adidas (дубль)", None, "Шорты Reebok", "Свитер Zara",
        ],
        "Стоимость, руб": [
            "1 250", "850 руб.", "2 990", "450", "99,00",
            "5 490", "899 руб", "", "1 190 ₽", "2 100",
        ],
    }
    return pd.DataFrame(data)


def make_supplier2() -> pd.DataFrame:
    """Поставщик №2 — колонки: 'Артикул' / 'Name' / 'Цена закупки'."""
    data = {
        "Артикул": [
            "SKU-001", "SKU-009", "SKU-010", "SKU-011",
            "SKU-012", "SKU-002", None, "SKU-013",
        ],
        "Name": [
            "Кроссовки Nike Air (опт)", "Платье Zara летнее",
            "Ремень Guess кожаный", "Сумка Coach",
            "Очки Ray-Ban Aviator", "Футболка Adidas",
            "Пустая строка", "Худи Puma",
        ],
        "Цена закупки": [
            "1 200 р.", "3 500 ₽", "890", "4 200",
            "5 900", "820 руб", "", "1 990",
        ],
    }
    return pd.DataFrame(data)


def main() -> None:
    out_dir = Path("data")
    out_dir.mkdir(exist_ok=True)

    s1 = make_supplier1()
    s2 = make_supplier2()

    s1.to_excel(out_dir / "supplier1_pricelist.xlsx", index=False)
    s2.to_excel(out_dir / "supplier2_pricelist.xlsx", index=False)

    print("✅ Демо-файлы успешно созданы:")
    print(f"   • {out_dir / 'supplier1_pricelist.xlsx'}  ({len(s1)} строк)")
    print(f"   • {out_dir / 'supplier2_pricelist.xlsx'}  ({len(s2)} строк)")
    print("\nℹ️  Что внутри:")
    print("   - разные названия колонок у двух поставщиков")
    print("   - дубли артикулов SKU-001 и SKU-002")
    print("   - пустые строки и пустые цены")
    print("   - цены с пробелами, 'руб.', '₽', запятыми")
    print("\n🚀 Теперь запустите:  streamlit run app.py")
    print("   и загрузите оба файла из папки data/")


if __name__ == "__main__":
    main()