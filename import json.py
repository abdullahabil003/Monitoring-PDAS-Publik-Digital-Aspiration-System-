import json
import pandas as pd

# === 1. Baca file JSON ===
with open("Abdullah A_V3925001.json", "r", encoding="utf-8") as f:
    data = json.load(f)

# === 2. Ambil setiap dataset sesuai key JSON ===
data_kependudukan = data["Data_Kependudukan(Dukcapil)"]
data_media_sosial = data["Media_Sosial(API_Twitter/X,Facebook,TikTok)"]
data_aksi_demo   = data["Data_Aksi_Demonstrasi(Kepolisian)"]
data_kerumunan   = data["Data_Kerumunan(CCTV_berbasis_AI)"]  

# === 3. Konversi ke DataFrame pandas ===
df_kependudukan = pd.DataFrame(data_kependudukan)
df_media_sosial = pd.DataFrame(data_media_sosial)
df_aksi_demo    = pd.DataFrame(data_aksi_demo)
df_kerumunan    = pd.DataFrame(data_kerumunan)

# === 4. Simpan ke Excel dengan 4 Sheet ===
with pd.ExcelWriter("Output_Data_Abdullah_A.xlsx", engine="openpyxl") as writer:
    df_kependudukan.to_excel(writer, sheet_name="Data_Kependudukan", index=False)
    df_media_sosial.to_excel(writer, sheet_name="Media_Sosial", index=False)
    df_aksi_demo.to_excel(writer,    sheet_name="Data_Aksi_Demo", index=False)
    df_kerumunan.to_excel(writer,    sheet_name="Data_Kerumunan", index=False)

print("File Excel berhasil dibuat: Output_Data_Abdullah_A.xlsx")
