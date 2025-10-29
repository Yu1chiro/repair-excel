import xml.etree.ElementTree as ET
import pandas as pd
import time # Kita gunakan untuk mengukur waktu
import sys  # Kita gunakan untuk keluar jika ada error

# --- Konfigurasi ---
file_path = "file.xml"  # Ganti dengan nama file kamu
output_file = "output_repaired.xlsx"

print(f"--- Memulai Proses Ekstraksi ---")
print(f"Membaca file XML: {file_path}")

# --- Tahap 1: Parsing XML (Bisa lama jika file besar) ---
try:
    start_parse = time.time()
    tree = ET.parse(file_path)
    root = tree.getroot()
    end_parse = time.time()
    print(f"✅ File XML berhasil di-parse (dalam {end_parse - start_parse:.2f} detik)")

except FileNotFoundError:
    print(f"❌ ERROR: File tidak ditemukan di lokasi: {file_path}")
    sys.exit() # Menghentikan skrip
except ET.ParseError:
    print(f"❌ ERROR: File XML sepertinya rusak atau formatnya salah.")
    sys.exit() # Menghentikan skrip


# Namespace bawaan SpreadsheetML
ns = {"ss": "urn:schemas-microsoft-com:office:spreadsheet"}

all_sheets = {}
worksheets = root.findall(".//ss:Worksheet", ns)

if not worksheets:
    print("⚠️ Peringatan: Tidak ada data (Worksheet) yang ditemukan di dalam file XML.")
else:
    print(f"Menemukan {len(worksheets)} sheet. Mulai mengekstrak data...")

# --- Tahap 2: Memproses Data per Sheet ---
sheet_count = 0
for ws in worksheets:
    sheet_count += 1
    sheet_name = ws.attrib.get("{urn:schemas-microsoft-com:office:spreadsheet}Name", f"Sheet_{sheet_count}")
    
    # Ini adalah indikator loading Anda
    print(f"  -> Memproses Sheet {sheet_count}/{len(worksheets)}: {sheet_name}...")

    rows = []
    for row in ws.findall(".//ss:Row", ns):
        cells = []
        for cell in row.findall(".//ss:Cell", ns):
            data_elem = cell.find(".//ss:Data", ns)
            if data_elem is not None:
                cells.append(data_elem.text)
            else:
                cells.append(None)
        rows.append(cells)
    
    if rows:
        df = pd.DataFrame(rows)
        new_header = df.iloc[0]
        df.columns = new_header
        df = df.iloc[1:].reset_index(drop=True)
        all_sheets[sheet_name] = df
    else:
        print(f"     (Info: Sheet '{sheet_name}' kosong, akan tetap dibuat)")
        all_sheets[sheet_name] = pd.DataFrame()

print(f"\n✅ Ekstraksi data selesai.")

# --- Tahap 3: Menyimpan ke File Excel ---
print(f"Menyimpan semua data ke file: {output_file}...")
try:
    start_write = time.time()
    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        for name, df in all_sheets.items():
            df.to_excel(writer, sheet_name=name[:31], index=False)
    end_write = time.time()
    
    # --- Notifikasi Sukses ---
    print("\n" + "="*40)
    print("🎉 S E L E S A I! 🎉")
    print(f"Data berhasil diekstrak ke: {output_file}")
    print(f"Total waktu penyimpanan: {end_write - start_write:.2f} detik")
    print("="*40)

except Exception as e:
    print(f"❌ ERROR: Terjadi masalah saat menyimpan file Excel.")
    print(f"Detail Error: {e}")