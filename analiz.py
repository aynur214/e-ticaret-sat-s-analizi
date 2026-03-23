import pandas as pd
import sqlite3

df = pd.read_csv("veri/train.csv", encoding="latin1")

print(df.columns.tolist())
print(df.head())

conn = sqlite3.connect("satis.db")
df.to_sql("satislar", conn, if_exists="replace", index=False)

# Sorgu çalıştır
query = """
SELECT Category, ROUND(SUM(Sales), 2) as Toplam_Satis
FROM satislar
GROUP BY Category
ORDER BY Toplam_Satis DESC
"""

sonuc = pd.read_sql(query, conn)
print("\n--- KATEGORİYE GÖRE TOPLAM SATIŞ ---")
print(sonuc)

conn.close()

import matplotlib.pyplot as plt

plt.figure(figsize=(8,5))
plt.bar(sonuc["Category"], sonuc["Toplam_Satis"], color=["#2196F3", "#FF9800", "#4CAF50"])
plt.title("Kategoriye Göre Toplam Satış")
plt.xlabel("Kategori")
plt.ylabel("Toplam Satış ($)")
plt.tight_layout()
plt.savefig("satis_grafik.png")
plt.show()
print("Grafik kaydedildi!")


with pd.ExcelWriter("satis_raporu.xlsx", engine="openpyxl") as writer:
    # Kategori analizi
    sonuc.to_excel(writer, sheet_name="Kategori Analizi", index=False)
    
    # Ham veri
    df.to_excel(writer, sheet_name="Ham Veri", index=False)

print("Excel dosyası oluşturuldu: satis_raporu.xlsx")



df["Order Date"] = pd.to_datetime(df["Order Date"], dayfirst=True)
df["Month"] = df["Order Date"].dt.to_period("M")
aylik = df.groupby("Month")["Sales"].sum().reset_index()
aylik["Month"] = aylik["Month"].astype(str)

plt.figure(figsize=(12,5))
plt.plot(aylik["Month"], aylik["Sales"], color="#2196F3", marker="o", linewidth=2)
plt.title("Aylık Satış Trendi")
plt.xlabel("Ay")
plt.ylabel("Toplam Satış ($)")
plt.xticks(rotation=45)
plt.tight_layout()
plt.savefig("aylik_trend.png")
plt.show()
print("Aylık trend grafiği kaydedildi!")


segment = df.groupby("Segment")["Sales"].sum().reset_index()
segment.columns = ["Segment", "Toplam_Satis"]

plt.figure(figsize=(7,7))
plt.pie(segment["Toplam_Satis"], labels=segment["Segment"], autopct="%1.1f%%",
        colors=["#2196F3", "#FF9800", "#4CAF50"])
plt.title("Müşteri Segmentine Göre Satış Dağılımı")
plt.tight_layout()
plt.savefig("segment_analizi.png")
plt.show()
print("Segment grafiği kaydedildi!")



kargo = df.groupby("Ship Mode")["Sales"].sum().reset_index()
kargo.columns = ["Kargo_Modu", "Toplam_Satis"]

plt.figure(figsize=(8,5))
plt.barh(kargo["Kargo_Modu"], kargo["Toplam_Satis"], color="#9C27B0")
plt.title("Kargo Moduna Göre Satış")
plt.xlabel("Toplam Satış ($)")
plt.tight_layout()
plt.savefig("kargo_analizi.png")
plt.show()
print("Kargo grafiği kaydedildi!")


sehir = df.groupby("City")["Sales"].sum().reset_index()
sehir = sehir.sort_values("Sales", ascending=False).head(10)

plt.figure(figsize=(10,6))
plt.bar(sehir["City"], sehir["Sales"], color="#F44336")
plt.title("En Çok Satış Yapılan 10 Şehir")
plt.xlabel("Şehir")
plt.ylabel("Toplam Satış ($)")
plt.xticks(rotation=45)
plt.tight_layout()
plt.savefig("sehir_analizi.png")
plt.show()
print("Şehir grafiği kaydedildi!")

with pd.ExcelWriter("satis_raporu.xlsx", engine="openpyxl") as writer:
    sonuc.to_excel(writer, sheet_name="Kategori Analizi", index=False)
    segment.to_excel(writer, sheet_name="Segment Analizi", index=False)
    kargo.to_excel(writer, sheet_name="Kargo Analizi", index=False)
    sehir.to_excel(writer, sheet_name="Sehir Analizi", index=False)
    df.to_excel(writer, sheet_name="Ham Veri", index=False)

print("\nTüm analizler tamamlandı ve Excel'e kaydedildi!")