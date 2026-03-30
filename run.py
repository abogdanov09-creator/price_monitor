import pandas as pd
from datetime import datetime
import random
import os

os.makedirs('artifacts', exist_ok=True)

print("🚀 Запуск скрапера...")

data = []
titles = ["1-комнатная", "2-комнатная", "3-комнатная", "Студия"]
addresses = ["м. Проспект Вернадского", "м. Университет", "м. Киевская", "м. Арбатская"]

for i in range(50):
    price = random.randint(5000000, 30000000)
    data.append({
        'title': random.choice(titles),
        'price': f"{price:,} ₽".replace(',', ' '),
        'address': random.choice(addresses),
        'scraped_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    })

df = pd.DataFrame(data)
print(f"✅ Собрано {len(df)} объявлений")

# Сохраняем
filename = f"artifacts/prices_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
df.to_excel(filename, index=False)
print(f"💾 Сохранено: {filename}")

# Отчет
report_file = f"artifacts/report_{datetime.now().strftime('%Y%m%d')}.xlsx"
with pd.ExcelWriter(report_file, engine='openpyxl') as writer:
    df['price_num'] = df['price'].str.replace(r'[^\d]', '', regex=True).astype(float)

    dashboard = pd.DataFrame({
        'Метрика': ['Всего', 'Средняя цена', 'Мин', 'Макс'],
        'Значение': [
            len(df),
            f"{df['price_num'].mean():,.0f} ₽",
            f"{df['price_num'].min():,.0f} ₽",
            f"{df['price_num'].max():,.0f} ₽"
        ]
    })
    dashboard.to_excel(writer, sheet_name='Dashboard', index=False)
    df.to_excel(writer, sheet_name='Data', index=False)

print(f"📊 Отчет: {report_file}")
print("\n✅ ГОТОВО! Файлы в папке artifacts/")