
import streamlit as st
import csv
import os
import html
import io
import re
import math
from calendar import monthrange
from datetime import datetime, date
from collections import defaultdict
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment


# =========================================================
# 1. KONFIGURASI
# =========================================================

st.set_page_config(
    page_title="Project Kecerdasan Buatan PT. X",
    page_icon="🤖",
    layout="wide"
)


# =========================================================
# TAMBAHAN: NOTIFIKASI HASIL IMPORT
# =========================================================

def tampilkan_notifikasi_import_tersimpan():
    notifikasi = st.session_state.pop("_notifikasi_hasil_import", None)
    if notifikasi:
        jenis, pesan = notifikasi
        if jenis == "success":
            st.success(pesan)
        else:
            st.error(pesan)


def jalankan_import_dengan_batas(fungsi_import, *args, **kwargs):
    """Jalankan proses import dan simpan notifikasi hasilnya tanpa batas waktu."""
    try:
        hasil = fungsi_import(*args, **kwargs)
        sukses, pesan, jumlah = hasil
        pesan_notifikasi = (
            f"{pesan} Jumlah baris: {jumlah}" if sukses else pesan
        )
        if sukses:
            st.session_state["_notifikasi_hasil_import"] = (
                "success",
                pesan_notifikasi
            )
        return sukses, pesan, jumlah
    except Exception as e:
        pesan = f"Import gagal: {e}"
        return False, pesan, 0


tampilkan_notifikasi_import_tersimpan()

FOLDER_DATA = "data"

FILE_PRODUK = os.path.join(FOLDER_DATA, "data_produk.csv")
FILE_MUTASI = os.path.join(FOLDER_DATA, "data_mutasi_stok.csv")
FILE_MUTASI_CANCEL = os.path.join(FOLDER_DATA, "riwayat_mutasi_cancel.csv")
FILE_RIWAYAT_IMPORT = os.path.join(FOLDER_DATA, "riwayat_import.csv")
FILE_CUSTOMER = os.path.join(FOLDER_DATA, "data_customers.csv")
FILE_VENDOR = os.path.join(FOLDER_DATA, "data_vendor.csv")
FILE_KATEGORI = os.path.join(FOLDER_DATA, "data_kategori.csv")
FILE_FORECASTING = os.path.join(FOLDER_DATA, "data_forecasting_stock.csv")

KOLOM_PRODUK = ["SKU", "Nama Barang", "Kategori", "Stok", "Barcode", "Ukuran Produk", "Satuan per Karton"]

KOLOM_MUTASI = [
    "Tanggal",
    "No Surat Jalan",
    "Jenis Mutasi",
    "SKU",
    "Qty",
    "Nama Vendor",
    "Nama Customer",
    "Keterangan",
    "No SJ Referensi",
    "Alasan Retur"
]

KOLOM_CUSTOMER = [
    "Kode Customer",
    "Nama Customer",
    "Alamat"
]

KOLOM_VENDOR = [
    "Kode Vendor",
    "Nama Vendor",
    "Alamat"
]

KOLOM_KATEGORI = ["Kategori"]

KOLOM_FORECASTING = [
    "ID Forecast",
    "Tanggal Submit",
    "Estimasi Barang Tiba",
    "SKU",
    "Nama Barang",
    "Stok Saat Submit",
    "Total Keluar Bersih 6 Bulan",
    "Rata-rata Keluar per Bulan",
    "Estimasi Keluar Saat Menunggu",
    "Estimasi Stok Saat Tiba",
    "Target Stok 3 Bulan",
    "Rekomendasi Qty Order",
    "Hasil Forward Chaining"
]

KOLOM_RIWAYAT_IMPORT = [
    "Tanggal Import",
    "Jenis Data",
    "Nama File",
    "Jumlah Baris"
]

os.makedirs(FOLDER_DATA, exist_ok=True)


# =========================================================
# 2. FUNGSI DASAR CSV
# =========================================================

def buat_file_csv(path, kolom):
    if not os.path.exists(path):
        with open(path, "w", newline="", encoding="utf-8-sig") as file:
            writer = csv.DictWriter(file, fieldnames=kolom)
            writer.writeheader()


def baca_csv(path):
    if not os.path.exists(path):
        return []

    try:
        with open(path, "r", newline="", encoding="utf-8-sig") as file:
            return list(csv.DictReader(file))
    except Exception:
        return []


def simpan_csv(path, kolom, data):
    with open(path, "w", newline="", encoding="utf-8-sig") as file:
        writer = csv.DictWriter(
            file,
            fieldnames=kolom,
            extrasaction="ignore"
        )
        writer.writeheader()

        for item in data:
            writer.writerow({
                kolom_item: item.get(kolom_item, "")
                for kolom_item in kolom
            })


def tambah_csv(path, kolom, data):
    buat_file_csv(path, kolom)

    with open(path, "a", newline="", encoding="utf-8-sig") as file:
        writer = csv.DictWriter(file, fieldnames=kolom)
        writer.writerow(data)


buat_file_csv(FILE_PRODUK, KOLOM_PRODUK)
buat_file_csv(FILE_MUTASI, KOLOM_MUTASI)
buat_file_csv(FILE_RIWAYAT_IMPORT, KOLOM_RIWAYAT_IMPORT)
buat_file_csv(FILE_CUSTOMER, KOLOM_CUSTOMER)
buat_file_csv(FILE_VENDOR, KOLOM_VENDOR)
buat_file_csv(FILE_KATEGORI, KOLOM_KATEGORI)
buat_file_csv(FILE_FORECASTING, KOLOM_FORECASTING)


# =========================================================
# RESET SELURUH DATA APLIKASI
# =========================================================

PIN_RESET_DATA = "0000"


def reset_seluruh_data():
    """Kosongkan seluruh data aplikasi, tetapi pertahankan file dan header CSV."""
    daftar_file = [
        (FILE_PRODUK, KOLOM_PRODUK),
        (FILE_MUTASI, KOLOM_MUTASI),
        (FILE_RIWAYAT_IMPORT, KOLOM_RIWAYAT_IMPORT),
        (FILE_CUSTOMER, KOLOM_CUSTOMER),
        (FILE_VENDOR, KOLOM_VENDOR),
        (FILE_KATEGORI, KOLOM_KATEGORI),
        (FILE_FORECASTING, KOLOM_FORECASTING),
    ]

    for path, kolom in daftar_file:
        simpan_csv(path, kolom, [])

    return True, "Seluruh data aplikasi berhasil direset."


# =========================================================
# 3. FUNGSI UMUM
# =========================================================

def normalisasi_teks(nilai):
    return str(nilai or "").strip()


def angka(nilai):
    try:
        if nilai is None or str(nilai).strip() == "":
            return 0

        nilai = str(nilai).strip().replace(",", ".")
        return int(float(nilai))
    except (ValueError, TypeError):
        return 0


def format_angka(nilai):
    return f"{angka(nilai):,}".replace(",", ".")


def tanggal_string(nilai):
    if isinstance(nilai, datetime):
        return nilai.strftime("%Y-%m-%d")

    if isinstance(nilai, date):
        return nilai.strftime("%Y-%m-%d")

    return str(nilai or "").strip()


def tanggal_dari_teks(nilai):
    try:
        return datetime.strptime(
            str(nilai)[:10],
            "%Y-%m-%d"
        ).date()
    except Exception:
        return None


def format_template(sheet):
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(
            start_color="1769AA",
            end_color="1769AA",
            fill_type="solid"
        )
        cell.alignment = Alignment(horizontal="center")

    for kolom in sheet.columns:
        sheet.column_dimensions[
            kolom[0].column_letter
        ].width = 24


def catat_import(jenis, nama_file, jumlah):
    tambah_csv(
        FILE_RIWAYAT_IMPORT,
        KOLOM_RIWAYAT_IMPORT,
        {
            "Tanggal Import": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "Jenis Data": jenis,
            "Nama File": nama_file,
            "Jumlah Baris": jumlah
        }
    )


# =========================================================
# 4. TAMPILAN TABEL HTML
# =========================================================

def tampilkan_tabel(data, kolom, compact=False):
    if not data:
        st.info("Belum ada data.")
        return

    padding_header = "5px 7px" if compact else "12px"
    padding_cell = "4px 7px" if compact else "10px 12px"
    ukuran_font = "12px" if compact else "14px"
    radius = "6px" if compact else "10px"

    html_tabel = f"""
    <div style="
        width:100%; overflow-x:auto; background:white;
        border-radius:{radius}; border:1px solid #dce8f5;
        margin-bottom:10px;
    ">
    <table style="
        width:100%; border-collapse:collapse;
        font-size:{ukuran_font}; line-height:1.2; color:#243b53;
    ">
    <thead><tr style="background:#1769aa;color:white;">
    """

    for nama_kolom in kolom:
        html_tabel += f"""
        <th style="padding:{padding_header};text-align:left;
            border:1px solid #dce8f5;white-space:nowrap;">
            {html.escape(str(nama_kolom))}</th>
        """

    html_tabel += "</tr></thead><tbody>"
    for baris in data:
        html_tabel += "<tr>"
        for nama_kolom in kolom:
            nilai = baris.get(nama_kolom, "")
            html_tabel += f"""
            <td style="padding:{padding_cell};border:1px solid #dce8f5;
                white-space:nowrap;">{html.escape(str(nilai))}</td>
            """
        html_tabel += "</tr>"
    html_tabel += "</tbody></table></div>"
    st.html(html_tabel)


# =========================================================
# 5. EXPORT EXCEL
# =========================================================

def export_excel(data, nama_sheet="Data"):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = nama_sheet[:31]

    if not data:
        sheet.append(["Tidak ada data"])
    else:
        kolom = list(data[0].keys())
        sheet.append(kolom)

        for baris in data:
            sheet.append([
                baris.get(nama, "")
                for nama in kolom
            ])

    format_template(sheet)

    output = io.BytesIO()
    workbook.save(output)
    output.seek(0)

    return output


def tombol_export(data, nama_file, nama_sheet):
    st.download_button(
        "Download Excel",
        data=export_excel(data, nama_sheet),
        file_name=nama_file,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )


# =========================================================
# 6. DATA MASTER PRODUK
# =========================================================

def ambil_produk():
    data = baca_csv(FILE_PRODUK)
    hasil = []

    for item in data:
        hasil.append({
            "SKU": normalisasi_teks(item.get("SKU")).upper(),
            "Nama Barang": normalisasi_teks(item.get("Nama Barang")),
            "Kategori": normalisasi_teks(item.get("Kategori")),
            "Stok": angka(item.get("Stok")),
            "Barcode": normalisasi_teks(item.get("Barcode")),
            "Ukuran Produk": normalisasi_teks(item.get("Ukuran Produk")),
            "Satuan per Karton": angka(item.get("Satuan per Karton"))
        })

    return hasil


def simpan_produk(data):
    simpan_csv(FILE_PRODUK, KOLOM_PRODUK, data)


def cari_produk(sku):
    sku = normalisasi_teks(sku).upper()

    for produk in ambil_produk():
        if produk["SKU"] == sku:
            return produk

    return None


def tambah_produk(sku, nama, kategori, stok, barcode="", ukuran="", satuan_karton=0):
    sku = normalisasi_teks(sku).upper()
    nama = normalisasi_teks(nama)
    kategori = normalisasi_teks(kategori)

    if not sku or not nama:
        return False, "SKU dan nama barang wajib diisi."

    if angka(stok) < 0:
        return False, "Stok awal tidak boleh negatif."

    data = ambil_produk()

    if any(p["SKU"].casefold() == sku.casefold() for p in data):
        return False, "SKU sudah terdaftar."
    if any(p["Nama Barang"].strip().casefold() == nama.casefold() for p in data):
        return False, "Nama produk sudah terdaftar."

    data.append({
        "SKU": sku,
        "Nama Barang": nama,
        "Kategori": kategori,
        "Stok": angka(stok),
        "Barcode": normalisasi_teks(barcode),
        "Ukuran Produk": normalisasi_teks(ukuran),
        "Satuan per Karton": angka(satuan_karton)
    })

    simpan_produk(data)

    if kategori:
        tambah_kategori_otomatis(kategori)

    return True, "Produk berhasil ditambahkan."



def simpan_perubahan_produk(sku_lama, sku_baru, nama, kategori, barcode, ukuran, satuan_karton):
    sku_lama = normalisasi_teks(sku_lama).upper()
    sku_baru = normalisasi_teks(sku_baru).upper()
    if not sku_baru or not normalisasi_teks(nama):
        return False, "SKU dan nama produk wajib diisi."
    if angka(satuan_karton) < 0:
        return False, "Satuan per karton tidak boleh negatif."
    data = ambil_produk()
    nama = normalisasi_teks(nama)
    if any(x["SKU"].casefold() == sku_baru.casefold() and x["SKU"].casefold() != sku_lama.casefold() for x in data):
        return False, "SKU baru sudah digunakan."
    if any(x["Nama Barang"].strip().casefold() == nama.casefold() and x["SKU"].casefold() != sku_lama.casefold() for x in data):
        return False, "Nama produk sudah digunakan."
    ditemukan = False
    for item in data:
        if item["SKU"] == sku_lama:
            item.update({
                "SKU": sku_baru,
                "Nama Barang": normalisasi_teks(nama),
                "Kategori": normalisasi_teks(kategori),
                "Barcode": normalisasi_teks(barcode),
                "Ukuran Produk": normalisasi_teks(ukuran),
                "Satuan per Karton": angka(satuan_karton)
            })
            ditemukan = True
    if not ditemukan:
        return False, "Produk tidak ditemukan."
    # Keep historical transactions connected when SKU is changed.
    if sku_baru != sku_lama:
        mutasi = ambil_mutasi()
        for row in mutasi:
            if row["SKU"] == sku_lama:
                row["SKU"] = sku_baru
        simpan_mutasi(mutasi)
    simpan_produk(data)
    if kategori:
        tambah_kategori_otomatis(kategori)
    return True, "Data produk berhasil diperbarui."


def hapus_produk(sku):
    data = [x for x in ambil_produk() if x["SKU"] != normalisasi_teks(sku).upper()]
    if len(data) == len(ambil_produk()):
        return False, "Produk tidak ditemukan."
    simpan_produk(data)
    return True, "Produk berhasil dihapus. Riwayat mutasi lama tetap disimpan."


def ubah_master(path, kolom, key_col, key_value, values):
    data = baca_csv(path)
    found = False
    for row in data:
        if normalisasi_teks(row.get(key_col)) == normalisasi_teks(key_value):
            row.update(values)
            found = True
            break
    if not found:
        return False, "Data tidak ditemukan."
    simpan_csv(path, kolom, data)
    return True, "Data berhasil diperbarui."


def hapus_master(path, kolom, key_col, key_value):
    data = baca_csv(path)
    baru = [x for x in data if normalisasi_teks(x.get(key_col)) != normalisasi_teks(key_value)]
    if len(baru) == len(data):
        return False, "Data tidak ditemukan."
    simpan_csv(path, kolom, baru)
    return True, "Data berhasil dihapus."


def filter_semua_kolom(data, kolom, prefix, tampilkan_judul=True):
    if not data:
        return []
    hasil = list(data)
    if tampilkan_judul:
        st.markdown("#### Filter per Kolom")
    jumlah = 3
    for awal in range(0, len(kolom), jumlah):
        cols = st.columns(jumlah)
        for idx, nama_kolom in enumerate(kolom[awal:awal + jumlah]):
            nilai = sorted({str(x.get(nama_kolom, "")) for x in hasil if str(x.get(nama_kolom, "")).strip()})
            with cols[idx]:
                if len(nilai) > 1:
                    pilihan = st.multiselect(
                        f"{nama_kolom}", nilai,
                        key=f"{prefix}_{nama_kolom}"
                    )
                    if pilihan:
                        hasil = [x for x in hasil if str(x.get(nama_kolom, "")) in pilihan]
                else:
                    st.caption(f"{nama_kolom}: {nilai[0]}" if nilai else f"{nama_kolom}: -")
    return hasil


def filter_stock_ledger(data, kolom, prefix):
    """Filter Stock Ledger dengan dropdown yang dapat diketik untuk mencari nilai."""
    if not data:
        return []

    hasil = list(data)
    jumlah = 3
    for awal in range(0, len(kolom), jumlah):
        cols = st.columns(jumlah, gap="small")
        for idx, nama_kolom in enumerate(kolom[awal:awal + jumlah]):
            nilai = sorted({
                str(x.get(nama_kolom, ""))
                for x in data
                if str(x.get(nama_kolom, "")).strip()
            })
            with cols[idx]:
                pilihan = st.selectbox(
                    nama_kolom,
                    options=nilai,
                    index=None,
                    key=f"{prefix}_{nama_kolom}",
                    placeholder=nama_kolom,
                    label_visibility="collapsed",
                )
                if pilihan is not None:
                    hasil = [
                        x for x in hasil
                        if str(x.get(nama_kolom, "")) == pilihan
                    ]
    return hasil


def konfirmasi_aksi(kunci, pesan):
    """Tampilkan konfirmasi dalam pop-up sebelum tindakan dijalankan."""
    kunci_hasil = f"_hasil_popup_{kunci}"
    hasil = st.session_state.pop(kunci_hasil, None)
    if hasil is not None:
        return hasil == "ya", hasil == "tidak"

    @st.dialog("Konfirmasi Tindakan")
    def _popup_konfirmasi():
        st.write(pesan)
        c1, c2 = st.columns(2)
        with c1:
            if st.button("Ya, lanjutkan", key=f"{kunci}_ya", type="primary", use_container_width=True):
                st.session_state[kunci_hasil] = "ya"
                st.rerun()
        with c2:
            if st.button("Tidak", key=f"{kunci}_tidak", use_container_width=True):
                st.session_state[kunci_hasil] = "tidak"
                st.rerun()

    _popup_konfirmasi()
    return False, False


def proses_import_produk(file):
    """Import produk dengan validasi SKU dan nama yang tidak peka kapitalisasi."""
    try:
        workbook = load_workbook(file, data_only=True)
        sheet = workbook.active
        header = None
        indeks = {}
        for nomor, row in enumerate(sheet.iter_rows(values_only=True), 1):
            nilai = [normalisasi_teks(x).casefold() for x in row]
            if "sku" in nilai and "nama barang" in nilai:
                header = nomor
                for nama in ["sku", "nama barang", "kategori", "stok", "barcode", "ukuran produk", "satuan per karton"]:
                    if nama in nilai:
                        indeks[nama] = nilai.index(nama)
                break
        if header is None:
            return False, "Header SKU dan Nama Barang tidak ditemukan.", 0

        data_lama = ambil_produk()
        by_sku = {x["SKU"].casefold(): x for x in data_lama}
        by_name = {x["Nama Barang"].strip().casefold(): x for x in data_lama}
        rows = []
        seen_sku, seen_name = set(), set()
        for row in sheet.iter_rows(min_row=header + 1, values_only=True):
            def ambil(nama):
                pos = indeks.get(nama)
                return row[pos] if pos is not None and pos < len(row) else ""
            sku = normalisasi_teks(ambil("sku")).upper()
            nama = normalisasi_teks(ambil("nama barang"))
            if not sku and not nama:
                continue
            if not sku or not nama:
                return False, "Import dibatalkan: setiap baris produk wajib memiliki SKU dan Nama Barang.", 0
            sk, nm = sku.casefold(), nama.casefold()
            if sk in seen_sku:
                return False, f"Import dibatalkan: SKU duplikat dalam Excel ({sku}).", 0
            if nm in seen_name:
                return False, f"Import dibatalkan: nama produk duplikat dalam Excel ({nama}).", 0
            seen_sku.add(sk); seen_name.add(nm)
            existing_sku = by_sku.get(sk)
            existing_name = by_name.get(nm)
            if existing_sku and existing_sku is not existing_name and existing_name is not None:
                return False, f"Import dibatalkan: SKU {sku} dan nama {nama} merujuk ke produk berbeda.", 0
            if existing_sku is None and existing_name is not None:
                return False, f"Import dibatalkan: nama produk '{nama}' sudah digunakan oleh SKU {existing_name['SKU']}.", 0
            stok = angka(ambil("stok")); satuan = angka(ambil("satuan per karton"))
            if stok < 0 or satuan < 0:
                return False, f"Import dibatalkan: stok/satuan tidak boleh negatif untuk {sku}.", 0
            rows.append({
                "SKU": sku, "Nama Barang": nama,
                "Kategori": kategori_resmi(ambil("kategori")),
                "Stok": stok,
                "Barcode": normalisasi_teks(ambil("barcode")),
                "Ukuran Produk": normalisasi_teks(ambil("ukuran produk")),
                "Satuan per Karton": satuan
            })
        if not rows:
            return False, "Tidak ada produk yang dapat diimport.", 0

        # Validasi seluruh file dilakukan sebelum data ditulis.
        for item in rows:
            sk, nm = item["SKU"].casefold(), item["Nama Barang"].casefold()
            old = by_sku.get(sk)
            if old:
                old_name = old["Nama Barang"].casefold()
                if nm != old_name and nm in by_name and by_name[nm] is not old:
                    return False, f"Import dibatalkan: nama produk '{item['Nama Barang']}' sudah digunakan.", 0
                old.update({k: v for k, v in item.items() if k != "Stok"})
                if item["Stok"]:
                    old["Stok"] = item["Stok"]
            else:
                data_lama.append(item)
                by_sku[sk] = item
                by_name[nm] = item
        simpan_produk(data_lama)
        catat_import("Produk", file.name, len(rows))
        return True, "Import produk berhasil.", len(rows)
    except Exception as e:
        return False, f"Gagal membaca file: {e}", 0


# =========================================================
# 7. DATA CUSTOMER DAN VENDOR
# =========================================================

def ambil_customers():
    return baca_csv(FILE_CUSTOMER)


def ambil_vendors():
    return baca_csv(FILE_VENDOR)


def customer_terdaftar(nama):
    nama = normalisasi_teks(nama).casefold()
    return any(
        normalisasi_teks(x.get("Nama Customer")).casefold() == nama
        for x in ambil_customers()
    )


def vendor_terdaftar(nama):
    nama = normalisasi_teks(nama).casefold()
    return any(
        normalisasi_teks(x.get("Nama Vendor")).casefold() == nama
        for x in ambil_vendors()
    )


def kategori_resmi(nama):
    """Kembalikan ejaan kategori dari master; daftarkan jika belum ada."""
    nama = normalisasi_teks(nama)
    if not nama:
        return ""
    for kategori_lama in ambil_kategori():
        if kategori_lama.casefold() == nama.casefold():
            return kategori_lama
    tambah_kategori_otomatis(nama)
    return nama


def kode_otomatis(data, kolom, awalan):
    nomor_terbesar = 0

    for item in data:
        kode = normalisasi_teks(item.get(kolom))
        cocok = re.search(r"(\d+)$", kode)

        if cocok:
            nomor_terbesar = max(
                nomor_terbesar,
                int(cocok.group(1))
            )

    return f"{awalan}-{nomor_terbesar + 1:04d}"


def tambah_customer(nama, alamat):
    nama = normalisasi_teks(nama)
    alamat = normalisasi_teks(alamat)

    if not nama:
        return False, "Nama customer wajib diisi."

    data = ambil_customers()

    if any(
        normalisasi_teks(x.get("Nama Customer")).lower() == nama.lower()
        for x in data
    ):
        return False, "Nama customer sudah terdaftar."

    kode = kode_otomatis(data, "Kode Customer", "CST")

    data.append({
        "Kode Customer": kode,
        "Nama Customer": nama,
        "Alamat": alamat
    })

    simpan_csv(FILE_CUSTOMER, KOLOM_CUSTOMER, data)

    return True, f"Customer berhasil ditambahkan dengan kode {kode}."


def tambah_vendor(nama, alamat):
    nama = normalisasi_teks(nama)
    alamat = normalisasi_teks(alamat)

    if not nama:
        return False, "Nama vendor wajib diisi."

    data = ambil_vendors()

    if any(
        normalisasi_teks(x.get("Nama Vendor")).lower() == nama.lower()
        for x in data
    ):
        return False, "Nama vendor sudah terdaftar."

    kode = kode_otomatis(data, "Kode Vendor", "VND")

    data.append({
        "Kode Vendor": kode,
        "Nama Vendor": nama,
        "Alamat": alamat
    })

    simpan_csv(FILE_VENDOR, KOLOM_VENDOR, data)

    return True, f"Vendor berhasil ditambahkan dengan kode {kode}."


# ---------------------------------------------------------
# IMPORT DATA MASTER CUSTOMER DAN VENDOR
# ---------------------------------------------------------

def buat_template_customer():
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Data Customers"
    sheet.append(KOLOM_CUSTOMER)
    sheet.append(["", "PT Customer Contoh", "Jl. Contoh No. 1"])
    format_template(sheet)
    output = io.BytesIO()
    workbook.save(output)
    output.seek(0)
    return output


def buat_template_vendor():
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Data Vendor"
    sheet.append(KOLOM_VENDOR)
    sheet.append(["", "PT Vendor Contoh", "Jl. Contoh No. 1"])
    format_template(sheet)
    output = io.BytesIO()
    workbook.save(output)
    output.seek(0)
    return output


def proses_import_customer_vendor(file, jenis):
    """Import customer/vendor dari Excel tanpa menghapus data yang sudah ada.

    Baris dengan nama yang sudah terdaftar akan memperbarui alamat.
    Kode kosong akan dibuat otomatis untuk data baru.
    """
    try:
        jenis = normalisasi_teks(jenis).lower()
        if jenis == "customer":
            kolom_kode = "Kode Customer"
            kolom_nama = "Nama Customer"
            awalan = "CST"
            data_lama = ambil_customers()
            path = FILE_CUSTOMER
            jenis_riwayat = "Customer"
        elif jenis == "vendor":
            kolom_kode = "Kode Vendor"
            kolom_nama = "Nama Vendor"
            awalan = "VND"
            data_lama = ambil_vendors()
            path = FILE_VENDOR
            jenis_riwayat = "Vendor"
        else:
            return False, "Jenis data tidak dikenal.", 0

        workbook = load_workbook(file, data_only=True)
        sheet = workbook.active
        header = None
        indeks = {}

        for nomor, row in enumerate(sheet.iter_rows(values_only=True), 1):
            nilai = [normalisasi_teks(x).lower() for x in row]
            if kolom_nama.lower() in nilai:
                header = nomor
                for nama_kolom in [kolom_kode.lower(), kolom_nama.lower(), "alamat"]:
                    if nama_kolom in nilai:
                        indeks[nama_kolom] = nilai.index(nama_kolom)
                break

        if header is None:
            return False, f"Kolom {kolom_nama} tidak ditemukan pada template.", 0

        # Indeks data lama agar import berikutnya tidak membuat duplikat.
        berdasarkan_nama = {
            normalisasi_teks(item.get(kolom_nama)).lower(): item
            for item in data_lama
            if normalisasi_teks(item.get(kolom_nama))
        }
        berdasarkan_kode = {
            normalisasi_teks(item.get(kolom_kode)).lower(): item
            for item in data_lama
            if normalisasi_teks(item.get(kolom_kode))
        }
        jumlah = 0

        for row in sheet.iter_rows(min_row=header + 1, values_only=True):
            def ambil(nama):
                posisi = indeks.get(nama)
                if posisi is None or posisi >= len(row):
                    return ""
                return row[posisi]

            kode = normalisasi_teks(ambil(kolom_kode.lower()))
            nama = normalisasi_teks(ambil(kolom_nama.lower()))
            alamat = normalisasi_teks(ambil("alamat"))

            if not nama:
                continue

            data_ada = berdasarkan_nama.get(nama.lower())
            if not data_ada and kode:
                data_ada = berdasarkan_kode.get(kode.lower())

            if data_ada:
                # Kode yang sudah ada dipertahankan jika file tidak mengisinya.
                kode_lama = normalisasi_teks(data_ada.get(kolom_kode))
                if kode and kode.lower() in berdasarkan_kode and berdasarkan_kode[kode.lower()] is not data_ada:
                    continue
                data_ada[kolom_kode] = kode or kode_lama
                data_ada[kolom_nama] = nama
                data_ada["Alamat"] = alamat
                if kode_lama:
                    berdasarkan_kode.pop(kode_lama.lower(), None)
                berdasarkan_kode[normalisasi_teks(data_ada.get(kolom_kode)).lower()] = data_ada
                berdasarkan_nama[nama.lower()] = data_ada
            else:
                if kode and kode.lower() in berdasarkan_kode:
                    continue
                kode_baru = kode or kode_otomatis(data_lama, kolom_kode, awalan)
                baru = {
                    kolom_kode: kode_baru,
                    kolom_nama: nama,
                    "Alamat": alamat
                }
                data_lama.append(baru)
                berdasarkan_nama[nama.lower()] = baru
                berdasarkan_kode[kode_baru.lower()] = baru

            jumlah += 1

        if jumlah == 0:
            return False, "Tidak ada data customer/vendor yang dapat diimport. Periksa nama dan kode pada Excel.", 0

        simpan_csv(path, KOLOM_CUSTOMER if jenis == "customer" else KOLOM_VENDOR, data_lama)
        catat_import(jenis_riwayat, file.name, jumlah)
        return True, f"Import {jenis_riwayat.lower()} berhasil. Jumlah baris diproses: {jumlah}.", jumlah

    except Exception as e:
        return False, f"Gagal membaca file: {e}", 0


def simpan_vendor_jika_baru(nama):
    nama = normalisasi_teks(nama)

    if not nama:
        return

    data = ambil_vendors()

    sudah_ada = any(
        normalisasi_teks(x.get("Nama Vendor")).lower() == nama.lower()
        for x in data
    )

    if not sudah_ada:
        tambah_vendor(nama, "")


def simpan_customer_jika_baru(nama):
    nama = normalisasi_teks(nama)

    if not nama:
        return

    data = ambil_customers()

    sudah_ada = any(
        normalisasi_teks(x.get("Nama Customer")).lower() == nama.lower()
        for x in data
    )

    if not sudah_ada:
        tambah_customer(nama, "")


# =========================================================
# 8. KATEGORI PRODUK
# =========================================================

def ambil_kategori():
    data = baca_csv(FILE_KATEGORI)

    return [
        normalisasi_teks(x.get("Kategori"))
        for x in data
        if normalisasi_teks(x.get("Kategori"))
    ]


def tambah_kategori_otomatis(nama):
    nama = normalisasi_teks(nama)

    if not nama:
        return

    data = ambil_kategori()

    if nama.lower() not in [x.lower() for x in data]:
        tambah_csv(
            FILE_KATEGORI,
            KOLOM_KATEGORI,
            {"Kategori": nama}
        )


def tambah_kategori(nama):
    nama = normalisasi_teks(nama)

    if not nama:
        return False, "Nama kategori wajib diisi."

    data = ambil_kategori()

    if nama.lower() in [x.lower() for x in data]:
        return False, "Kategori sudah terdaftar."

    tambah_csv(
        FILE_KATEGORI,
        KOLOM_KATEGORI,
        {"Kategori": nama}
    )

    return True, "Kategori berhasil ditambahkan."


# =========================================================
# 9. DATA MUTASI STOK
# =========================================================

def ambil_mutasi():
    data = baca_csv(FILE_MUTASI)
    hasil = []

    for item in data:
        hasil.append({
            "Tanggal": tanggal_string(item.get("Tanggal")),
            "No Surat Jalan": normalisasi_teks(item.get("No Surat Jalan")),
            "Jenis Mutasi": normalisasi_teks(item.get("Jenis Mutasi")),
            "SKU": normalisasi_teks(item.get("SKU")).upper(),
            "Qty": angka(item.get("Qty")),
            "Nama Vendor": normalisasi_teks(item.get("Nama Vendor")),
            "Nama Customer": normalisasi_teks(item.get("Nama Customer")),
            "Keterangan": normalisasi_teks(item.get("Keterangan")),
            "No SJ Referensi": normalisasi_teks(item.get("No SJ Referensi")),
            "Alasan Retur": normalisasi_teks(item.get("Alasan Retur"))
        })

    return hasil


def simpan_mutasi(data):
    simpan_csv(FILE_MUTASI, KOLOM_MUTASI, data)


def ambil_mutasi_cancel():
    """Ambil arsip transaksi yang dicancel; arsip tetap tersimpan lintas sesi."""
    data = baca_csv(FILE_MUTASI_CANCEL)
    hasil = []
    for item in data:
        hasil.append({
            "Tanggal": tanggal_string(item.get("Tanggal")),
            "No Surat Jalan": normalisasi_teks(item.get("No Surat Jalan")),
            "Jenis Mutasi": normalisasi_teks(item.get("Jenis Mutasi")),
            "SKU": normalisasi_teks(item.get("SKU")).upper(),
            "Qty": angka(item.get("Qty")),
            "Nama Vendor": normalisasi_teks(item.get("Nama Vendor")),
            "Nama Customer": normalisasi_teks(item.get("Nama Customer")),
            "Keterangan": normalisasi_teks(item.get("Keterangan")),
            "No SJ Referensi": normalisasi_teks(item.get("No SJ Referensi")),
            "Alasan Retur": normalisasi_teks(item.get("Alasan Retur"))
        })
    return hasil

def status_dokumen(no_sj, jenis):
    if any(x["No Surat Jalan"] == no_sj and x["Jenis Mutasi"].lower() == jenis.lower() for x in ambil_mutasi_cancel()):
        return "Cancel"
    return "Complete"


def hitung_stok_semua(data_mutasi=None):
    if data_mutasi is None:
        data_mutasi = ambil_mutasi()

    stok = {
        p["SKU"]: angka(p["Stok"])
        for p in ambil_produk()
    }

    for item in data_mutasi:
        sku = item["SKU"]

        if sku not in stok:
            continue

        qty = angka(item["Qty"])
        jenis = item["Jenis Mutasi"].lower()

        if jenis in ["masuk", "retur", "return in"]:
            stok[sku] += qty

        elif jenis in ["keluar", "return out"]:
            stok[sku] -= qty

    return stok


def hitung_stok_sku(sku, data_mutasi=None):
    produk = cari_produk(sku)

    if not produk:
        return 0

    if data_mutasi is None:
        data_mutasi = ambil_mutasi()

    stok = angka(produk["Stok"])

    for item in data_mutasi:
        if item["SKU"] != sku:
            continue

        jenis = item["Jenis Mutasi"].lower()
        qty = angka(item["Qty"])

        if jenis in ["masuk", "retur", "return in"]:
            stok += qty

        elif jenis in ["keluar", "return out"]:
            stok -= qty

    return stok


# =========================================================
# 10. NOMOR SURAT JALAN OTOMATIS
# =========================================================

def nomor_sj_otomatis(jenis, tanggal_transaksi):
    """Nomor otomatis transaksi: INV/YY/0000 untuk masuk, SJ/YY/000 untuk keluar."""
    tahun = tanggal_transaksi.strftime("%y")
    if jenis == "Masuk":
        awalan, jumlah_digit = f"INV/{tahun}/", 4
    elif jenis == "Keluar":
        awalan, jumlah_digit = f"SJ/{tahun}/", 3
    else:
        # Pola lama dipertahankan untuk proses retur yang memakai fungsi ini.
        awalan, jumlah_digit = f"R-SJ/{tanggal_transaksi.year}/", 4

    nomor_terbesar = 0
    for item in ambil_mutasi():
        no_sj = item["No Surat Jalan"]
        if no_sj.startswith(awalan):
            try:
                nomor_terbesar = max(nomor_terbesar, int(no_sj[len(awalan):]))
            except (ValueError, TypeError):
                pass
    return f"{awalan}{nomor_terbesar + 1:0{jumlah_digit}d}"


# =========================================================
# 11. VALIDASI DAN SIMPAN MUTASI
# =========================================================

def validasi_mutasi(sku, qty, jenis, data_simulasi):
    sku = normalisasi_teks(sku).upper()
    qty = angka(qty)

    if not cari_produk(sku):
        return False, f"SKU {sku} tidak ditemukan."

    if qty <= 0:
        return False, f"Qty SKU {sku} harus lebih dari 0."

    if jenis == "Keluar":
        stok = hitung_stok_sku(sku, data_simulasi)

        if qty > stok:
            return False, (
                f"Item {(cari_produk(sku) or {}).get('Nama Barang', sku)} tidak bisa diproses karena melebihi stock saat ini. "
                f"Stock tersedia: {format_angka(stok)} PCS."
            )

    return True, "Valid."


def simpan_transaksi(
    tanggal_transaksi,
    jenis,
    daftar_barang,
    nama_vendor="",
    nama_customer="",
    no_sj=""
):
    if jenis not in ["Masuk", "Keluar"]:
        return False, "Jenis transaksi tidak valid."

    if jenis == "Masuk":
        if not normalisasi_teks(nama_vendor):
            return False, "Nama vendor wajib diisi."
        if not vendor_terdaftar(nama_vendor):
            return False, (
                f"Vendor '{normalisasi_teks(nama_vendor)}' belum terdaftar. "
                "Daftarkan terlebih dahulu di Data Customers dan Vendor."
            )

    if jenis == "Keluar":
        if not normalisasi_teks(nama_customer):
            return False, "Nama customer wajib diisi."
        if not customer_terdaftar(nama_customer):
            return False, (
                f"Customer '{normalisasi_teks(nama_customer)}' belum terdaftar. "
                "Daftarkan terlebih dahulu di Data Customers dan Vendor."
            )

    # Nomor surat jalan dibuat otomatis untuk transaksi masuk dan keluar.
    no_sj = nomor_sj_otomatis(jenis, tanggal_transaksi)

    data_lama = ambil_mutasi()
    simulasi = list(data_lama)
    data_baru = []
    # Cegah SKU atau nama item yang sama lebih dari sekali dalam satu transaksi.
    sku_sudah_dipilih = {}
    nama_item_sudah_dipilih = {}

    for nomor_baris, barang in enumerate(daftar_barang, start=1):
        sku = normalisasi_teks(barang.get("SKU")).upper()
        qty = angka(barang.get("Qty"))

        if not sku:
            if qty > 0:
                return False, f"Baris barang ke-{nomor_baris}: pilih Nama Item / SKU terlebih dahulu."
            continue

        produk_dipilih = cari_produk(sku)
        nama_item_normal = normalisasi_teks((produk_dipilih or {}).get("Nama Barang")).casefold()
        if sku in sku_sudah_dipilih:
            return False, (
                f"Baris barang ke-{nomor_baris}: SKU {sku} duplikat. "
                f"SKU tersebut sudah dipilih pada baris ke-{sku_sudah_dipilih[sku]}. "
                "Setiap SKU hanya boleh diinput satu kali dalam satu transaksi."
            )
        if nama_item_normal and nama_item_normal in nama_item_sudah_dipilih:
            return False, (
                f"Baris barang ke-{nomor_baris}: nama item '{normalisasi_teks((produk_dipilih or {}).get('Nama Barang'))}' duplikat. "
                f"Nama item tersebut sudah dipilih pada baris ke-{nama_item_sudah_dipilih[nama_item_normal]}. "
                "Setiap nama item hanya boleh diinput satu kali dalam satu transaksi."
            )
        sku_sudah_dipilih[sku] = nomor_baris
        if nama_item_normal:
            nama_item_sudah_dipilih[nama_item_normal] = nomor_baris

        valid, pesan = validasi_mutasi(
            sku,
            qty,
            jenis,
            simulasi
        )

        if not valid:
            return False, pesan

        baris = {
            "Tanggal": tanggal_string(tanggal_transaksi),
            "No Surat Jalan": no_sj,
            "Jenis Mutasi": jenis,
            "SKU": sku,
            "Qty": qty,
            "Nama Vendor": nama_vendor if jenis == "Masuk" else "",
            "Nama Customer": nama_customer if jenis == "Keluar" else "",
            "Keterangan": "",
            "No SJ Referensi": "",
            "Alasan Retur": ""
        }

        simulasi.append(baris)
        data_baru.append(baris)

    if not data_baru:
        return False, "Masukkan minimal satu SKU."

    try:
        simpan_mutasi(data_lama + data_baru)
    except Exception as e:
        return False, f"Gagal menyimpan data transaksi: {e}"

    return True, (
        f"Transaksi {jenis.lower()} berhasil disimpan. "
        f"No SJ: {no_sj}. Jumlah SKU: {len(data_baru)}."
    )


def simpan_perubahan_transaksi(no_sj, jenis, tanggal_transaksi, nama_pihak, daftar_barang):
    mutasi = ambil_mutasi()
    lama = [x for x in mutasi if x["No Surat Jalan"] == no_sj and x["Jenis Mutasi"].lower() == jenis.lower()]
    if not lama:
        return False, "Transaksi tidak ditemukan."
    if jenis == "Masuk" and not vendor_terdaftar(nama_pihak):
        return False, "Vendor tidak terdaftar."
    if jenis == "Keluar" and not customer_terdaftar(nama_pihak):
        return False, "Customer tidak terdaftar."
    mutasi_lain = [x for x in mutasi if not (x["No Surat Jalan"] == no_sj and x["Jenis Mutasi"].lower() == jenis.lower())]
    baru, sku_seen = [], set()
    for item in daftar_barang:
        sku, qty = normalisasi_teks(item.get("SKU")).upper(), angka(item.get("Qty"))
        if not sku and qty == 0: continue
        if not sku: return False, "Pilih SKU untuk setiap baris yang memiliki Qty."
        if sku in sku_seen: return False, f"SKU {sku} dipilih lebih dari satu kali."
        sku_seen.add(sku)
        if not cari_produk(sku): return False, f"SKU {sku} tidak ditemukan."
        if qty <= 0: return False, f"Qty SKU {sku} harus lebih dari 0."
        if jenis == "Keluar":
            stok = hitung_stok_sku(sku, mutasi_lain)
            if qty > stok:
                nama = (cari_produk(sku) or {}).get("Nama Barang", sku)
                return False, f"Item {nama} tidak bisa diproses karena melebihi stock saat ini. Stock tersedia: {format_angka(stok)} PCS."
        baru.append({"Tanggal": tanggal_string(tanggal_transaksi), "No Surat Jalan": no_sj,
            "Jenis Mutasi": jenis, "SKU": sku, "Qty": qty,
            "Nama Vendor": nama_pihak if jenis == "Masuk" else "",
            "Nama Customer": nama_pihak if jenis == "Keluar" else "",
            "Keterangan": "", "No SJ Referensi": "", "Alasan Retur": ""})
    if not baru: return False, "Masukkan minimal satu SKU."
    simpan_mutasi(mutasi_lain + baru)
    return True, f"Perubahan transaksi {no_sj} berhasil disimpan."


def batalkan_transaksi(no_sj, jenis):
    mutasi = ambil_mutasi()
    target = [x for x in mutasi if x["No Surat Jalan"] == no_sj and x["Jenis Mutasi"].lower() == jenis.lower()]
    if not target:
        return False, "Transaksi tidak ditemukan atau sudah dibatalkan."
    arsip = ambil_mutasi_cancel()
    arsip = [x for x in arsip if not (x["No Surat Jalan"] == no_sj and x["Jenis Mutasi"].lower() == jenis.lower())]
    arsip.extend(target)
    simpan_csv(FILE_MUTASI_CANCEL, KOLOM_MUTASI, arsip)
    simpan_mutasi([x for x in mutasi if x not in target])
    return True, f"Transaksi {no_sj} berhasil dicancel dan disimpan dalam riwayat."


# =========================================================
# 12. RETUR BARANG
# =========================================================

def simpan_retur_supplier(tanggal_retur, nama_vendor, daftar_barang):
    """Catat barang yang dikembalikan ke supplier sebagai Return Out."""
    nama_vendor = normalisasi_teks(nama_vendor)
    if not nama_vendor or not vendor_terdaftar(nama_vendor):
        return False, "Pilih vendor yang sudah terdaftar."
    if not daftar_barang:
        return False, "Masukkan minimal satu barang retur supplier."
    mutasi = ambil_mutasi()
    simulasi = list(mutasi)
    baru = []
    for barang in daftar_barang:
        sku = normalisasi_teks(barang.get("SKU")).upper()
        qty = angka(barang.get("Qty"))
        if not sku:
            continue
        if qty <= 0:
            return False, f"Qty Return Out SKU {sku} harus lebih dari 0."
        stok_tersedia = hitung_stok_sku(sku, simulasi)
        if qty > stok_tersedia:
            return False, f"Stok SKU {sku} tidak cukup. Tersedia: {format_angka(stok_tersedia)}."
        baris = {
            "Tanggal": tanggal_string(tanggal_retur),
            "No Surat Jalan": nomor_sj_otomatis("Retur", tanggal_retur),
            "Jenis Mutasi": "Return Out", "SKU": sku, "Qty": qty,
            "Nama Vendor": nama_vendor, "Nama Customer": "",
            "Keterangan": normalisasi_teks(barang.get("Alasan Retur")) or "Retur ke supplier",
            "No SJ Referensi": normalisasi_teks(barang.get("No SJ Referensi")),
            "Alasan Retur": normalisasi_teks(barang.get("Alasan Retur"))
        }
        baru.append(baris); simulasi.append(baris)
    if not baru:
        return False, "Masukkan minimal satu SKU."
    simpan_mutasi(mutasi + baru)
    return True, f"Return Out berhasil disimpan. Jumlah SKU: {len(baru)}."


def daftar_sisa_retur():
    mutasi = ambil_mutasi()
    keluar = defaultdict(int)
    retur = defaultdict(int)

    for item in mutasi:
        jenis = item["Jenis Mutasi"].lower()
        sku = item["SKU"]
        no_sj = item["No Surat Jalan"]

        if jenis == "keluar":
            keluar[(sku, no_sj)] += angka(item["Qty"])

        elif jenis == "retur":
            referensi = item["No SJ Referensi"]
            retur[(sku, referensi)] += angka(item["Qty"])

    hasil = []

    for (sku, no_sj), qty_keluar in keluar.items():
        sisa = qty_keluar - retur[(sku, no_sj)]

        if sisa > 0:
            hasil.append({
                "SKU": sku,
                "No SJ": no_sj,
                "Sisa": sisa
            })

    return hasil


def simpan_retur(
    tanggal_retur,
    nama_customer,
    daftar_barang
):
    if not normalisasi_teks(nama_customer):
        return False, "Nama customer wajib diisi."

    if not daftar_barang:
        return False, "Masukkan minimal satu barang retur."

    data_lama = ambil_mutasi()
    simulasi = list(data_lama)
    sisa_data = daftar_sisa_retur()
    data_baru = []

    no_sj_retur = nomor_sj_otomatis("Retur", tanggal_retur)

    for barang in daftar_barang:
        sku = normalisasi_teks(barang.get("SKU")).upper()
        qty = angka(barang.get("Qty"))
        alasan = normalisasi_teks(barang.get("Alasan Retur"))

        if not sku:
            continue

        if qty <= 0:
            return False, f"Qty retur SKU {sku} harus lebih dari 0."

        sisa_sku = [
            x for x in sisa_data
            if x["SKU"] == sku and x["Sisa"] > 0
        ]

        total_sisa = sum(x["Sisa"] for x in sisa_sku)

        if qty > total_sisa:
            return False, (
                f"Qty retur SKU {sku} melebihi jumlah yang pernah keluar. "
                f"Maksimal retur: {format_angka(total_sisa)} PCS."
            )

        sisa_input = qty

        for item_sisa in sisa_sku:
            if sisa_input <= 0:
                break

            alokasi = min(
                sisa_input,
                item_sisa["Sisa"]
            )

            baris = {
                "Tanggal": tanggal_string(tanggal_retur),
                "No Surat Jalan": no_sj_retur,
                "Jenis Mutasi": "Return In",
                "SKU": sku,
                "Qty": alokasi,
                "Nama Vendor": "",
                "Nama Customer": nama_customer,
                "Keterangan": alasan,
                "No SJ Referensi": item_sisa["No SJ"],
                "Alasan Retur": alasan
            }

            data_baru.append(baris)
            simulasi.append(baris)

            item_sisa["Sisa"] -= alokasi
            sisa_input -= alokasi

    if not data_baru:
        return False, "Tidak ada barang retur yang dapat disimpan."

    simpan_customer_jika_baru(nama_customer)
    try:
        simpan_mutasi(data_lama + data_baru)
    except Exception as e:
        return False, f"Gagal menyimpan data transaksi: {e}"

    return True, (
        f"Retur berhasil disimpan. Nomor retur: {no_sj_retur}."
    )


# =========================================================
# 13. TEMPLATE EXCEL
# =========================================================

def buat_template_produk():
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Data Produk"

    sheet.append(KOLOM_PRODUK)
    sheet.append(["SKU001", "Contoh Produk", "Kategori A", 100, "899000000001", "250 ml", 24])

    format_template(sheet)

    output = io.BytesIO()
    workbook.save(output)
    output.seek(0)

    return output


def buat_template_masuk():
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Barang Masuk"

    sheet.append(["Tanggal", "Nama Vendor", "SKU", "Qty"])
    sheet.append([date.today(), "PT Vendor Contoh", "SKU001", 100])
    sheet["A2"].number_format = "yyyy-mm-dd"

    format_template(sheet)

    output = io.BytesIO()
    workbook.save(output)
    output.seek(0)

    return output


def buat_template_keluar():
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Barang Keluar"

    sheet.append(["Tanggal", "Nama Customer", "SKU", "Qty"])
    sheet.append([date.today(), "PT Customer Contoh", "SKU001", 20])
    sheet["A2"].number_format = "yyyy-mm-dd"

    format_template(sheet)

    output = io.BytesIO()
    workbook.save(output)
    output.seek(0)

    return output


def buat_template_retur():
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Retur Barang"

    sheet.append([
        "Tanggal",
        "Nama Customers",
        "SKU",
        "Qty Retur",
        "Alasan Retur"
    ])

    sheet.append([
        "2026-12-03",
        "PT Customer Contoh",
        "SKU001",
        5,
        "Barang rusak"
    ])

    format_template(sheet)

    output = io.BytesIO()
    workbook.save(output)
    output.seek(0)

    return output


# =========================================================
# 14. IMPORT MUTASI
# =========================================================

def proses_import_mutasi(
    file,
    jenis,
    tanggal_transaksi,
    nama_vendor="",
    nama_customer="",
    no_sj=""
):
    try:
        workbook = load_workbook(file, data_only=True)
        sheet = workbook.active

        baris_header = None
        indeks = {}

        for nomor, row in enumerate(sheet.iter_rows(values_only=True), 1):
            nilai = [
                normalisasi_teks(x).lower()
                for x in row
            ]

            if "sku" in nilai and "qty" in nilai:
                baris_header = nomor
                for nama in [
                    "tanggal", "nama vendor", "nama customer", "sku", "qty"
                ]:
                    if nama in nilai:
                        indeks[nama] = nilai.index(nama)
                break

        if baris_header is None:
            return False, "Header SKU dan Qty tidak ditemukan.", 0

        def ambil_tanggal(nilai):
            if isinstance(nilai, datetime):
                return nilai.date()
            if isinstance(nilai, date):
                return nilai
            teks = normalisasi_teks(nilai)
            if teks:
                for format_tanggal in (
                    "%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d"
                ):
                    try:
                        return datetime.strptime(teks[:10], format_tanggal).date()
                    except ValueError:
                        pass
                return None
            return tanggal_transaksi

        kelompok = defaultdict(list)

        for row in sheet.iter_rows(
            min_row=baris_header + 1,
            values_only=True
        ):
            def ambil(nama):
                posisi = indeks.get(nama)
                if posisi is None or posisi >= len(row):
                    return ""
                return row[posisi]

            sku = normalisasi_teks(ambil("sku")).upper()
            qty = angka(ambil("qty"))
            if not sku:
                continue

            tanggal_baris = (
                ambil_tanggal(ambil("tanggal"))
                if "tanggal" in indeks
                else tanggal_transaksi
            )
            if not tanggal_baris:
                return (
                    False,
                    f"Tanggal transaksi SKU {sku} tidak valid. "
                    "Gunakan format YYYY-MM-DD.",
                    0
                )

            if jenis == "Masuk":
                nama_pihak = (
                    normalisasi_teks(ambil("nama vendor"))
                    or normalisasi_teks(nama_vendor)
                )
            else:
                nama_pihak = (
                    normalisasi_teks(ambil("nama customer"))
                    or normalisasi_teks(nama_customer)
                )

            if jenis == "Masuk" and not vendor_terdaftar(nama_pihak):
                return (
                    False,
                    f"Vendor '{nama_pihak}' pada file Excel belum terdaftar. "
                    "Tambahkan dahulu pada Data Customers dan Vendor.",
                    0
                )
            if jenis == "Keluar" and not customer_terdaftar(nama_pihak):
                return (
                    False,
                    f"Customer '{nama_pihak}' pada file Excel belum terdaftar. "
                    "Tambahkan dahulu pada Data Customers dan Vendor.",
                    0
                )

            kelompok[(tanggal_baris, nama_pihak)].append({
                "SKU": sku,
                "Qty": qty
            })

        if not kelompok:
            return False, "Tidak ada data barang yang dapat diimport.", 0

        jumlah = 0
        for (tanggal_kelompok, nama_pihak), data_barang in kelompok.items():
            if jenis == "Masuk":
                sukses, pesan = simpan_transaksi(
                    tanggal_kelompok,
                    jenis,
                    data_barang,
                    nama_vendor=nama_pihak,
                    no_sj=no_sj
                )
            else:
                sukses, pesan = simpan_transaksi(
                    tanggal_kelompok,
                    jenis,
                    data_barang,
                    nama_customer=nama_pihak
                )

            if not sukses:
                return False, pesan, 0
            jumlah += len(data_barang)

        catat_import(jenis, file.name, jumlah)
        return (
            True,
            f"Import barang {jenis.lower()} berhasil. Jumlah SKU: {jumlah}.",
            jumlah
        )

    except Exception as e:
        return False, f"Gagal membaca file: {e}", 0


# =========================================================
# 15. IMPORT RETUR
# =========================================================

def proses_import_retur(file):
    try:
        workbook = load_workbook(file, data_only=True)
        sheet = workbook.active

        header = None
        indeks = {}

        for nomor, row in enumerate(sheet.iter_rows(values_only=True), 1):
            nilai = [
                normalisasi_teks(x).lower()
                for x in row
            ]

            if (
                "sku" in nilai
                and ("qty retur" in nilai or "qty" in nilai)
                and "tanggal" in nilai
            ):
                header = nomor

                for nama in [
                    "tanggal",
                    "nama customers",
                    "nama customer",
                    "sku",
                    "qty retur",
                    "qty",
                    "alasan retur"
                ]:
                    if nama in nilai:
                        indeks[nama] = nilai.index(nama)

                break

        if header is None:
            return False, "Header template retur tidak ditemukan.", 0

        daftar = []

        for row in sheet.iter_rows(min_row=header + 1, values_only=True):

            def ambil(nama):
                posisi = indeks.get(nama)

                if posisi is None or posisi >= len(row):
                    return ""

                return row[posisi]

            sku = normalisasi_teks(ambil("sku")).upper()

            if not sku:
                continue

            tanggal = tanggal_dari_teks(ambil("tanggal"))

            customer = (
                normalisasi_teks(ambil("nama customers"))
                or normalisasi_teks(ambil("nama customer"))
            )

            qty = angka(
                ambil("qty retur")
                if "qty retur" in indeks
                else ambil("qty")
            )

            alasan = normalisasi_teks(ambil("alasan retur"))

            if not tanggal:
                return False, f"Tanggal retur SKU {sku} tidak valid.", 0

            daftar.append({
                "Tanggal": tanggal,
                "Nama Customer": customer,
                "SKU": sku,
                "Qty": qty,
                "Alasan Retur": alasan
            })

        if not daftar:
            return False, "Tidak ada data retur.", 0

        # Satu nomor retur untuk satu tanggal dan satu customer.
        kelompok = defaultdict(list)

        for item in daftar:
            kelompok[
                (
                    item["Tanggal"],
                    item["Nama Customer"]
                )
            ].append(item)

        jumlah = 0

        for (tanggal, customer), barang in kelompok.items():
            daftar_simpan = [
                {
                    "SKU": x["SKU"],
                    "Qty": x["Qty"],
                    "Alasan Retur": x["Alasan Retur"]
                }
                for x in barang
            ]

            sukses, pesan = simpan_retur(
                tanggal,
                customer,
                daftar_simpan
            )

            if not sukses:
                return False, pesan, 0

            jumlah += len(barang)

        catat_import("Retur Barang", file.name, jumlah)

        return True, "Import retur berhasil.", jumlah

    except Exception as e:
        return False, f"Gagal membaca file: {e}", 0


# =========================================================
# 16. ANALISIS PERSEDIAAN
# =========================================================

def mundur_bulan(tanggal_awal, jumlah):
    tahun = tanggal_awal.year
    bulan = tanggal_awal.month - jumlah

    while bulan <= 0:
        bulan += 12
        tahun -= 1

    return date(tahun, bulan, 1)


def analisis_persediaan():
    produk = ambil_produk()
    mutasi = ambil_mutasi()
    stok_sekarang = hitung_stok_semua()

    bulan_sekarang = date.today().replace(day=1)

    daftar_bulan = [
        mundur_bulan(bulan_sekarang, i)
        for i in range(5, -1, -1)
    ]

    kunci_bulan = [
        x.strftime("%Y-%m")
        for x in daftar_bulan
    ]

    hasil = []

    for p in produk:
        sku = p["SKU"]
        total_keluar = 0
        total_retur = 0
        per_bulan = {bulan: 0 for bulan in kunci_bulan}

        for item in mutasi:
            if item["SKU"] != sku:
                continue

            tanggal_item = tanggal_dari_teks(item["Tanggal"])

            if not tanggal_item:
                continue

            bulan_item = tanggal_item.strftime("%Y-%m")

            if bulan_item not in per_bulan:
                continue

            jenis = item["Jenis Mutasi"].lower()
            qty = angka(item["Qty"])

            if jenis == "keluar":
                total_keluar += qty
                per_bulan[bulan_item] += qty

            elif jenis in ["retur", "return in"]:
                total_retur += qty
                per_bulan[bulan_item] -= qty

        total_bersih = max(0, total_keluar - total_retur)
        rata_rata = total_bersih / 6
        stok = stok_sekarang.get(sku, 0)

        if total_bersih == 0:
            status = "Belum Ada Stok Keluar"

        elif stok < rata_rata:
            status = "Persediaan Kritis"

        elif stok == rata_rata:
            status = "Perlu Pemesanan"

        elif stok < rata_rata * 2:
            status = "Perlu Pemantauan"

        else:
            status = "Persediaan Aman"

        if rata_rata > 0:
            lama_bertahan = stok / (total_bersih / 180)
        else:
            lama_bertahan = None

        hasil.append({
            "SKU": sku,
            "Nama Barang": p["Nama Barang"],
            "Kategori": p["Kategori"],
            "Stok": stok,
            "Lama Produk Bertahan (Hari)": (
                round(lama_bertahan, 1)
                if lama_bertahan is not None
                else "Belum dapat dihitung"
            ),
            "Status": status,
            "Total Keluar 6 Bulan": total_keluar,
            "Total Retur 6 Bulan": total_retur,
            "Stok Keluar Bersih": total_bersih,
            "Rata-rata Keluar/Bulan": round(rata_rata, 2)
        })

        for bulan in kunci_bulan:
            hasil[-1][bulan] = per_bulan[bulan]

    return hasil, kunci_bulan


# =========================================================
# 16A. FORECASTING STOCK - FORWARD CHAINING
# =========================================================

def tambah_satu_bulan(tanggal_awal):
    """Menambahkan satu bulan kalender, menjaga tanggal tetap valid."""
    tahun = tanggal_awal.year
    bulan = tanggal_awal.month + 1

    if bulan > 12:
        bulan = 1
        tahun += 1

    hari = min(
        tanggal_awal.day,
        monthrange(tahun, bulan)[1]
    )

    return date(tahun, bulan, hari)


def hitung_stok_pada_tanggal(sku, tanggal_batas, data_mutasi=None):
    """Menghitung stok SKU berdasarkan transaksi sampai tanggal submit."""
    produk = cari_produk(sku)

    if not produk:
        return 0

    if data_mutasi is None:
        data_mutasi = ambil_mutasi()

    stok = angka(produk.get("Stok", 0))

    for item in data_mutasi:
        if item.get("SKU") != sku:
            continue

        tanggal_item = tanggal_dari_teks(item.get("Tanggal"))

        if not tanggal_item or tanggal_item > tanggal_batas:
            continue

        jenis = normalisasi_teks(item.get("Jenis Mutasi")).lower()
        qty = angka(item.get("Qty"))

        if jenis in ["masuk", "retur", "return in"]:
            stok += qty
        elif jenis in ["keluar", "return out"]:
            stok -= qty

    return stok


def fakta_keluar_enam_bulan(sku, tanggal_submit, data_mutasi=None):
    """Mengumpulkan barang keluar bersih pada enam bulan terakhir."""
    if data_mutasi is None:
        data_mutasi = ambil_mutasi()

    bulan_awal = mundur_bulan(
        tanggal_submit.replace(day=1),
        5
    )

    tanggal_mulai = bulan_awal.replace(day=1)
    total_keluar = 0
    total_retur = 0

    for item in data_mutasi:
        if item.get("SKU") != sku:
            continue

        tanggal_item = tanggal_dari_teks(item.get("Tanggal"))

        if not tanggal_item:
            continue

        if tanggal_item < tanggal_mulai or tanggal_item > tanggal_submit:
            continue

        jenis = normalisasi_teks(item.get("Jenis Mutasi")).lower()
        qty = angka(item.get("Qty"))

        if jenis == "keluar":
            total_keluar += qty
        elif jenis in ["retur", "return in"]:
            total_retur += qty

    return total_keluar, total_retur, max(0, total_keluar - total_retur)


def aturan_forward_chaining(
    stok_submit,
    rata_rata_bulanan,
    bulan_tunggu=1,
    bulan_target=3
):
    """
    Mesin inferensi Forward Chaining:
    fakta awal -> kebutuhan lead time -> stok saat tiba
    -> target stok -> rekomendasi jumlah pemesanan.
    """
    fakta = {
        "stok_saat_submit": float(stok_submit),
        "rata_rata_keluar_bulanan": float(rata_rata_bulanan),
        "waktu_tunggu_bulan": float(bulan_tunggu),
        "target_persediaan_bulan": float(bulan_target)
    }

    # R1: dari rata-rata pemakaian, inferensikan kebutuhan selama lead time.
    fakta["estimasi_keluar_saat_menunggu"] = (
        fakta["rata_rata_keluar_bulanan"]
        * fakta["waktu_tunggu_bulan"]
    )

    # R2: inferensikan estimasi stok pada saat barang tiba.
    fakta["estimasi_stok_saat_tiba"] = (
        fakta["stok_saat_submit"]
        - fakta["estimasi_keluar_saat_menunggu"]
    )

    # R3: inferensikan target stok untuk tiga bulan setelah barang tiba.
    fakta["target_stok_3_bulan"] = (
        fakta["rata_rata_keluar_bulanan"]
        * fakta["target_persediaan_bulan"]
    )

    # R4-R6: tentukan status dan jumlah pemesanan berdasarkan fakta.
    if fakta["rata_rata_keluar_bulanan"] <= 0:
        fakta["rekomendasi_qty_order"] = 0
        fakta["hasil"] = "Tidak ada pemakaian dalam 6 bulan terakhir"

    elif fakta["estimasi_stok_saat_tiba"] < 0:
        kekurangan = (
            fakta["target_stok_3_bulan"]
            - fakta["estimasi_stok_saat_tiba"]
        )
        fakta["rekomendasi_qty_order"] = max(0, math.ceil(kekurangan))
        fakta["hasil"] = "Stok diperkirakan habis sebelum barang tiba"

    elif fakta["estimasi_stok_saat_tiba"] < fakta["target_stok_3_bulan"]:
        kekurangan = (
            fakta["target_stok_3_bulan"]
            - fakta["estimasi_stok_saat_tiba"]
        )
        fakta["rekomendasi_qty_order"] = max(0, math.ceil(kekurangan))
        fakta["hasil"] = "Perlu pemesanan"

    else:
        fakta["rekomendasi_qty_order"] = 0
        fakta["hasil"] = "Stok mencukupi untuk 3 bulan setelah barang tiba"

    return fakta


def buat_forecast_stock(tanggal_submit):
    """Membuat estimasi otomatis untuk seluruh produk."""
    produk = ambil_produk()
    mutasi = ambil_mutasi()
    tanggal_tiba = tambah_satu_bulan(tanggal_submit)
    hasil = []

    for item_produk in produk:
        sku = item_produk["SKU"]

        total_keluar, total_retur, total_bersih = (
            fakta_keluar_enam_bulan(
                sku,
                tanggal_submit,
                mutasi
            )
        )

        rata_rata = total_bersih / 6
        stok_submit = hitung_stok_pada_tanggal(
            sku,
            tanggal_submit,
            mutasi
        )

        inferensi = aturan_forward_chaining(
            stok_submit,
            rata_rata,
            bulan_tunggu=1,
            bulan_target=3
        )

        hasil.append({
            "Tanggal Submit": tanggal_submit.strftime("%Y-%m-%d"),
            "Estimasi Barang Tiba": tanggal_tiba.strftime("%Y-%m-%d"),
            "SKU": sku,
            "Nama Barang": item_produk["Nama Barang"],
            "Stok Saat Submit": stok_submit,
            "Total Keluar Bersih 6 Bulan": total_bersih,
            "Rata-rata Keluar per Bulan": round(rata_rata, 2),
            "Estimasi Keluar Saat Menunggu": round(
                inferensi["estimasi_keluar_saat_menunggu"], 2
            ),
            "Estimasi Stok Saat Tiba": round(
                inferensi["estimasi_stok_saat_tiba"], 2
            ),
            "Target Stok 3 Bulan": math.ceil(
                inferensi["target_stok_3_bulan"]
            ),
            "Rekomendasi Qty Order": inferensi["rekomendasi_qty_order"],
            "Hasil Forward Chaining": inferensi["hasil"]
        })

    return hasil, tanggal_tiba


def simpan_riwayat_forecast(hasil, id_forecast):
    """Menyimpan hasil forecasting ke file terpisah."""
    if not hasil:
        return

    data_simpan = []

    for item in hasil:
        baris = {"ID Forecast": id_forecast}
        baris.update(item)
        data_simpan.append(baris)

    riwayat_lama = baca_csv(FILE_FORECASTING)
    riwayat_lama.extend(data_simpan)

    simpan_csv(
        FILE_FORECASTING,
        KOLOM_FORECASTING,
        riwayat_lama
    )


# =========================================================
# 17. FILTER TABEL
# =========================================================

def filter_tabel(data, kolom):
    if not data:
        return []

    st.markdown("#### Filter Data")

    hasil = list(data)

    kolom_filter = st.columns(3)

    for i, nama_kolom in enumerate(kolom):
        nilai_unik = sorted({
            str(x.get(nama_kolom, ""))
            for x in hasil
            if str(x.get(nama_kolom, "")).strip()
        })

        if len(nilai_unik) > 1:
            with kolom_filter[i % 3]:
                pilihan = st.multiselect(
                    f"Filter {nama_kolom}",
                    nilai_unik,
                    key=f"filter_{nama_kolom}"
                )

            if pilihan:
                hasil = [
                    x for x in hasil
                    if str(x.get(nama_kolom, "")) in pilihan
                ]

    return hasil


# =========================================================
# 18. REPORT
# =========================================================

def data_stock_ledger():
    """Susun ledger per SKU secara kronologis dengan saldo berjalan."""
    produk_map = {p["SKU"]: p for p in ambil_produk()}
    mutasi = list(ambil_mutasi())
    for item in ambil_mutasi_cancel():
        jenis_asli = item["Jenis Mutasi"].lower()
        # Pembatalan barang keluar mengembalikan stok sehingga tampil sebagai Barang Masuk.
        # Pembatalan barang masuk membalik penambahan stok sehingga tampil sebagai Barang Keluar.
        jenis_balik = "Masuk" if jenis_asli == "keluar" else "Keluar"
        mutasi.append({**item, "Jenis Mutasi": jenis_balik,
                       "Keterangan": f"Cancel dari {item['No Surat Jalan']}"})
    mutasi = sorted(mutasi, key=lambda x: (x["Tanggal"], x["No Surat Jalan"], x["SKU"], x["Keterangan"]))
    saldo = {sku: angka(p.get("Stok")) for sku, p in produk_map.items()}
    hasil = []
    for item in mutasi:
        sku = item["SKU"]
        if sku not in produk_map:
            continue
        awal = saldo[sku]
        jenis = item["Jenis Mutasi"].strip().casefold()
        qty = angka(item["Qty"])
        masuk = qty if jenis == "masuk" else 0
        return_in = qty if jenis in ["retur", "return in"] else 0
        keluar = qty if jenis == "keluar" else 0
        return_out = qty if jenis == "return out" else 0
        akhir = awal + masuk + return_in - keluar - return_out
        hasil.append({
            "Tanggal": item["Tanggal"], "No. Dokumen": item["No Surat Jalan"],
            "SKU": sku, "Nama Barang": produk_map[sku]["Nama Barang"],
            "Keterangan": item.get("Keterangan") or item["Jenis Mutasi"],
            "Stock Awal": awal, "Stock In": masuk, "Return In": return_in,
            "Stock Out": keluar, "Return Out": return_out,
            "Balance": akhir, "Satuan": "PCS"
        })
        saldo[sku] = akhir
    return hasil


def data_report_masuk_keluar():
    mutasi = ambil_mutasi()
    hasil = []

    for item in mutasi:
        if item["Jenis Mutasi"].lower() not in ["masuk", "keluar"]:
            continue

        hasil.append({
            "Tanggal": item["Tanggal"],
            "No Surat Jalan": item["No Surat Jalan"],
            "Jenis Mutasi": item["Jenis Mutasi"],
            "Nama Vendor": item["Nama Vendor"],
            "Nama Customer": item["Nama Customer"],
            "SKU": item["SKU"],
            "Nama Barang": (
                cari_produk(item["SKU"]) or {}
            ).get("Nama Barang", ""),
            "Qty": item["Qty"]
        })

    return hasil


def data_report_mutasi():
    mutasi = ambil_mutasi()
    hasil = []

    for item in mutasi:
        hasil.append({
            "Tanggal": item["Tanggal"],
            "No Surat Jalan": item["No Surat Jalan"],
            "Jenis Mutasi": item["Jenis Mutasi"],
            "SKU": item["SKU"],
            "Nama Barang": (
                cari_produk(item["SKU"]) or {}
            ).get("Nama Barang", ""),
            "Qty": item["Qty"],
            "Nama Vendor": item["Nama Vendor"],
            "Nama Customer": item["Nama Customer"],
            "No SJ Referensi": item["No SJ Referensi"],
            "Alasan Retur": item["Alasan Retur"]
        })

    return hasil


def data_report_retur():
    hasil = []

    for item in ambil_mutasi():
        if item["Jenis Mutasi"].lower() not in ["retur", "return in"]:
            continue

        hasil.append({
            "Tanggal": item["Tanggal"],
            "No Surat Jalan": item["No Surat Jalan"],
            "Nama Customer": item["Nama Customer"],
            "SKU": item["SKU"],
            "Nama Barang": (
                cari_produk(item["SKU"]) or {}
            ).get("Nama Barang", ""),
            "Qty Retur": item["Qty"],
            "Alasan Retur": item["Alasan Retur"],
            "No SJ Referensi": item["No SJ Referensi"]
        })

    return hasil


# =========================================================
# 19. CSS TAMPILAN
# =========================================================

st.markdown("""
<style>
.stApp {
    background: linear-gradient(
        135deg,
        #eaf4ff 0%,
        #f5f9ff 45%,
        #e8f2ff 100%
    );
}

[data-testid="stSidebar"] {
    background: linear-gradient(
        180deg,
        #123b66 0%,
        #1769aa 100%
    );
}

/* Sidebar dibuat lebih ringkas agar menu dan footer muat di layar */
[data-testid="stSidebar"] [data-testid="stSidebarContent"] {
    padding-top: 0.45rem;
    padding-bottom: 0.35rem;
}

[data-testid="stSidebar"] [data-testid="stVerticalBlock"] {
    gap: 0.45rem;
}

[data-testid="stSidebar"] * {
    color: white !important;
}

[data-testid="stSidebar"] [data-testid="stRadio"] label {
    padding-top: 0.12rem;
    padding-bottom: 0.12rem;
    margin-bottom: 0;
}

[data-testid="stSidebar"] [data-testid="stRadio"] p {
    font-size: 0.88rem;
    line-height: 1.15;
}

.main .block-container {
    padding-top: 1.5rem;
    padding-bottom: 3rem;
}

h1, h2, h3 {
    color: #174a78;
}

div[data-testid="stMetric"] {
    background: white;
    border: 1px solid #d7e7f7;
    border-radius: 12px;
    padding: 18px;
    box-shadow: 0 3px 12px rgba(20, 75, 125, 0.06);
}

.stButton > button {
    border-radius: 8px;
    font-weight: 600;
}

div[data-testid="stForm"] {
    background: rgba(255,255,255,0.8);
    border: 1px solid #d7e7f7;
    border-radius: 12px;
    padding: 16px;
}

div[data-testid="stTabs"] button {
    font-weight: 600;
}
</style>
""", unsafe_allow_html=True)


# =========================================================
# 20. SIDEBAR DAN HEADER
# =========================================================

with st.sidebar:
    st.markdown("""
    <div style="
        text-align:center;
        padding:7px 5px 5px 5px;
        margin:0 0 5px 0;
        line-height:1.15;
    ">
        <div style="font-size:25px; line-height:1.1; margin-bottom:3px;">🤖</div>
        <div style="font-size:14.4px; font-weight:800; line-height:1.12;">
            PROJECT<br>KECERDASAN BUATAN
        </div>
        <div style="font-size:14.4px; font-weight:700; margin-top:2px; line-height:1.1;">
            PT. X
        </div>
        <div style="font-size:14.4px; margin-top:1px; line-height:1.1;">
            KELOMPOK 5
        </div>
    </div>
    """, unsafe_allow_html=True)

    st.markdown("<hr style='margin:4px 0 7px 0; opacity:0.45;'>", unsafe_allow_html=True)

    halaman = st.radio(
        "MENU UTAMA",
        [
            "Dashboard",
            "Data Produk",
            "Retur Barang",
            "Analisis Persediaan",
            "Forecasting Stock",
            "Data Customers dan Vendor",
            "Kategori Produk",
            "Report",
            "Reset Data"
        ]
    )

    st.markdown("<hr style='margin:6px 0 4px 0; opacity:0.45;'>", unsafe_allow_html=True)
    st.markdown(
        "<div style='text-align:center; font-size:14.4px; line-height:1.1; padding:1px 0;'>"
        "Sistem Informasi Persediaan PT. X</div>",
        unsafe_allow_html=True
    )

st.markdown(
    "<h2 style='margin-bottom:0;'>PROJECT KECERDASAN BUATAN</h2>",
    unsafe_allow_html=True
)

st.markdown(
    "<p style='color:#52718f;margin-top:0;'>"
    "Sistem Analisis dan Forecasting Persediaan Produk - PT. X"
    "</p>",
    unsafe_allow_html=True
)


# =========================================================
# 21. DASHBOARD
# =========================================================

if halaman == "Dashboard":

    st.subheader("Dashboard")

    produk = ambil_produk()
    mutasi = ambil_mutasi()
    stok_sekarang = hitung_stok_semua()
    hasil_analisis, _ = analisis_persediaan()

    bulan_ini = date.today().strftime("%Y-%m")

    mutasi_bulan_ini = [
        x for x in mutasi
        if x["Tanggal"][:7] == bulan_ini
    ]

    total_masuk = sum(
        x["Qty"] for x in mutasi_bulan_ini
        if x["Jenis Mutasi"].lower() == "masuk"
    )

    total_keluar = sum(
        x["Qty"] for x in mutasi_bulan_ini
        if x["Jenis Mutasi"].lower() == "keluar"
    )

    total_produk = len(produk)
    total_stok = sum(stok_sekarang.values())

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Total Produk", format_angka(total_produk))
    c2.metric("Total Stok", f"{format_angka(total_stok)} PCS")
    c3.metric("Barang Masuk Bulan Ini", f"{format_angka(total_masuk)} PCS")
    c4.metric("Barang Keluar Bulan Ini", f"{format_angka(total_keluar)} PCS")

    # Ringkasan stok berdasarkan seluruh status persediaan
    status_peringatan = [
        "Persediaan Kritis",
        "Perlu Pemesanan",
        "Perlu Pemantauan",
        "Persediaan Aman",
        "Belum Ada Stok Keluar",
    ]
    data_peringatan_dashboard = [
        x for x in hasil_analisis if x["Status"] in status_peringatan
    ]

    total_stok_per_status = {
        status: sum(
            angka(x.get("Stok", 0))
            for x in data_peringatan_dashboard
            if x.get("Status") == status
        )
        for status in status_peringatan
    }

    st.markdown("### Ringkasan Status Persediaan")
    baris_status_1 = st.columns(4)
    for kolom, status in zip(baris_status_1, status_peringatan[:4]):
        with kolom:
            st.metric(status, f"{format_angka(total_stok_per_status[status])} PCS")

    baris_status_2 = st.columns([1, 1, 1, 1])
    with baris_status_2[0]:
        st.metric(
            "Belum Ada Stok Keluar",
            f"{format_angka(total_stok_per_status['Belum Ada Stok Keluar'])} PCS",
        )

    if st.button(
        "Lihat Detail Status Persediaan",
        key="buka_peringatan_dashboard",
        use_container_width=True,
    ):
        st.session_state["tampilkan_detail_peringatan_dashboard"] = not st.session_state.get(
            "tampilkan_detail_peringatan_dashboard", False
        )

    if st.session_state.get("tampilkan_detail_peringatan_dashboard", False):
        st.markdown("#### Detail Status Persediaan")
        if data_peringatan_dashboard:
            detail_peringatan = []
            for item in data_peringatan_dashboard:
                rata = float(item.get("Rata-rata Keluar/Bulan", 0) or 0)
                stok_item = angka(item.get("Stok", 0))
                if item["Status"] == "Persediaan Kritis":
                    alasan = (
                        f"Stok {format_angka(stok_item)} PCS lebih rendah dari "
                        f"rata-rata keluar bulanan {format_angka(rata)} PCS."
                    )
                elif item["Status"] == "Perlu Pemesanan":
                    alasan = f"Stok sama dengan rata-rata keluar bulanan ({format_angka(rata)} PCS)."
                elif item["Status"] == "Perlu Pemantauan":
                    alasan = (
                        f"Stok kurang dari 2 kali rata-rata keluar bulanan "
                        f"({format_angka(rata)} PCS), sehingga perlu dipantau."
                    )
                elif item["Status"] == "Persediaan Aman":
                    alasan = (
                        f"Stok {format_angka(stok_item)} PCS minimal 2 kali "
                        f"rata-rata keluar bulanan ({format_angka(rata)} PCS)."
                    )
                else:
                    alasan = "Belum ada data barang keluar bersih selama periode analisis 6 bulan."

                detail_peringatan.append({
                    "SKU": item["SKU"],
                    "Nama Barang": item["Nama Barang"],
                    "Stok": format_angka(stok_item) + " PCS",
                    "Status": item["Status"],
                    "Alasan": alasan,
                })
            tampilkan_tabel(
                detail_peringatan,
                ["SKU", "Nama Barang", "Stok", "Status", "Alasan"],
            )
        else:
            st.info("Belum ada data status persediaan untuk ditampilkan.")
    st.markdown("---")

    st.subheader("Grafik Stok Produk")

    pilihan_sku = ["Semua SKU"] + [
        x["SKU"] for x in produk
    ]

    sku_grafik = st.selectbox(
        "Filter SKU",
        pilihan_sku,
        key="dashboard_filter_sku"
    )

    data_grafik = []

    for p in produk:
        if sku_grafik != "Semua SKU" and p["SKU"] != sku_grafik:
            continue

        data_grafik.append({
            "SKU": p["SKU"],
            "Nama Barang": p["Nama Barang"],
            "Stok": stok_sekarang.get(p["SKU"], 0)
        })

    if data_grafik:
        nilai_maks = max(
            [x["Stok"] for x in data_grafik] + [1]
        )

        html_grafik = """
        <div style="
            background:white;
            padding:18px;
            border-radius:12px;
            border:1px solid #d7e7f7;
            overflow-x:auto;
        ">
        """

        for item in data_grafik[:30]:
            persen = max(
                1,
                item["Stok"] / nilai_maks * 100
            )

            html_grafik += f"""
            <div style="margin-bottom:13px;">
                <div style="
                    display:flex;
                    justify-content:space-between;
                    font-size:13px;
                    color:#243b53;
                    margin-bottom:4px;
                ">
                    <span>{html.escape(item["SKU"])} - {html.escape(item["Nama Barang"])}</span>
                    <b>{format_angka(item["Stok"])} PCS</b>
                </div>
                <div style="
                    height:13px;
                    background:#eaf2fa;
                    border-radius:8px;
                    overflow:hidden;
                ">
                    <div style="
                        width:{persen}%;
                        height:13px;
                        background:#1769aa;
                        border-radius:8px;
                    "></div>
                </div>
            </div>
            """

        if len(data_grafik) > 30:
            html_grafik += """
            <p style="font-size:12px;color:#66809a;">
                Grafik menampilkan maksimal 30 SKU pertama.
                Gunakan filter SKU untuk melihat produk lainnya.
            </p>
            """

        html_grafik += "</div>"

        st.html(html_grafik)

    else:
        st.info("Belum ada data stok untuk ditampilkan.")

    st.markdown("---")
    st.subheader("Report Barang Masuk dan Keluar")

    report_masuk_keluar = data_report_masuk_keluar()

    report_bulan_ini = [
        x for x in report_masuk_keluar
        if x["Tanggal"][:7] == bulan_ini
    ]

    if report_bulan_ini:
        tampilkan_tabel(
            report_bulan_ini,
            [
                "Tanggal",
                "No Surat Jalan",
                "Jenis Mutasi",
                "Nama Vendor",
                "Nama Customer",
                "SKU",
                "Nama Barang",
                "Qty"
            ]
        )

        tombol_export(
            report_bulan_ini,
            "report_barang_masuk_keluar.xlsx",
            "Masuk Keluar"
        )
    else:
        st.info("Belum ada transaksi masuk atau keluar pada bulan ini.")


# =========================================================
# 22. DATA PRODUK
# =========================================================

elif halaman == "Data Produk":

    st.subheader("Data Produk")
    tab_produk, tab_edit, tab_masuk, tab_keluar, tab_ledger, tab_tambah, tab_import = st.tabs([
        "Daftar Produk", "Edit Data Produk", "(+) Barang Masuk",
        "(-) Barang Keluar", "Stock Ledger", "Tambah Produk Baru", "Import Data Produk"
    ])

    with tab_produk:
        produk = ambil_produk()
        stok_sekarang = hitung_stok_semua()
        data_tampil = [{
            "SKU": p["SKU"],
            "Nama Produk": p["Nama Barang"],
            "Kategori": p["Kategori"],
            "Barcode": p.get("Barcode", ""),
            "Ukuran Produk": p.get("Ukuran Produk", ""),
            "Satuan per Karton": p.get("Satuan per Karton", 0)
        } for p in produk]
        kolom_produk_master = ["SKU", "Nama Produk", "Kategori", "Barcode", "Ukuran Produk", "Satuan per Karton"]
        data_tampil = filter_stock_ledger(data_tampil, kolom_produk_master, "produk_list")
        st.caption("Klik pilihan produk pada bagian Edit Data Produk untuk melihat detail, mengubah, atau menghapus.")
        tampilkan_tabel(data_tampil, kolom_produk_master, compact=True)
        tombol_export(data_tampil, "data_produk.xlsx", "Data Produk")

    with tab_edit:
        daftar = ambil_produk()
        if not daftar:
            st.info("Belum ada data produk.")
        else:
            # Tampilan daftar produk menyerupai tabel spreadsheet.
            opsi_filter_produk = {
                f'{x["Nama Barang"]} | {x["SKU"]}': x["SKU"]
                for x in daftar
            }
            pilihan_filter_produk = st.selectbox(
                "Nama Produk atau SKU",
                options=["Semua Produk"] + list(opsi_filter_produk.keys()),
                index=0,
                key="filter_nama_sku_edit_produk_dropdown",
                placeholder="Ketik nama produk atau SKU untuk mencari...",
                help="Ketik nama produk atau SKU, lalu pilih dari daftar saran."
            )
            sku_filter_produk = opsi_filter_produk.get(pilihan_filter_produk, "")
            cocok = [x for x in daftar if not sku_filter_produk or x["SKU"] == sku_filter_produk]

            halaman_detail_produk = bool(st.session_state.get("produk_edit_halaman_detail", False))
            sku_terpilih = st.session_state.get("produk_edit_terpilih")

            if not halaman_detail_produk:

                # Tabel rapat seperti Excel: semua kolom menempel tanpa jarak antar-kolom.
                with st.container(key="tabel_edit_produk_excel"):
                    st.markdown(
                        """<style>
                        .st-key-tabel_edit_produk_excel {
                            gap: 0 !important;
                            row-gap: 0 !important;
                            column-gap: 0 !important;
                            margin: 0 !important;
                            padding: 0 !important;
                        }
                        .st-key-tabel_edit_produk_excel > div,
                        .st-key-tabel_edit_produk_excel [data-testid="stVerticalBlock"],
                        .st-key-tabel_edit_produk_excel [data-testid="stHorizontalBlock"] {
                            gap: 0 !important;
                            row-gap: 0 !important;
                            column-gap: 0 !important;
                            margin: 0 !important;
                            padding: 0 !important;
                        }
                        .st-key-tabel_edit_produk_excel [data-testid="stElementContainer"] {
                            gap: 0 !important;
                            margin: 0 !important;
                            padding: 0 !important;
                            overflow: visible !important;
                        }
                        .st-key-tabel_edit_produk_excel [data-testid="stMarkdownContainer"] {
                            overflow: visible !important;
                        }
                        .st-key-tabel_edit_produk_excel [data-testid="column"] {
                            padding-left: 0 !important;
                            padding-right: 0 !important;
                        }
                        .st-key-tabel_edit_produk_excel [data-testid="stButton"] > button {
                            min-height: 40px !important;
                            height: 40px !important;
                            max-height: 40px !important;
                            padding: 0 6px !important;
                            margin: 0 !important;
                            border-radius: 0 !important;
                            border: 0 !important;
                            box-shadow: none !important;
                            line-height: 1.2 !important;
                        }
                        .st-key-tabel_edit_produk_excel [data-testid="stButton"],
                        .st-key-tabel_edit_produk_excel [data-testid="stButton"] > div {
                            margin: 0 !important;
                            padding: 0 !important;
                            min-height: 40px !important;
                            height: 40px !important;
                            max-height: 40px !important;
                        }
                        .st-key-tabel_edit_produk_excel [data-testid="stVerticalBlock"],
                        .st-key-tabel_edit_produk_excel [data-testid="stVerticalBlock"] > div,
                        .st-key-tabel_edit_produk_excel [data-testid="stHorizontalBlock"] {
                            gap: 0 !important;
                            row-gap: 0 !important;
                            column-gap: 0 !important;
                            margin-top: 0 !important;
                            margin-bottom: 0 !important;
                            padding-top: 0 !important;
                            padding-bottom: 0 !important;
                        }
                        .st-key-tabel_edit_produk_excel [data-testid="stElementContainer"] {
                            margin: 0 !important;
                            padding: 0 !important;
                        }
                        </style>""",
                        unsafe_allow_html=True
                    )
                    lebar_kolom_produk = [4, 2, 1, 1]
                    header_produk = st.columns(lebar_kolom_produk, gap=None)
                    for kolom_header, judul_header in zip(
                        header_produk, ["Nama Produk", "SKU", "Qty", "Aksi"]
                    ):
                        kolom_header.markdown(
                            f'<div style="background:#1769aa;color:white;padding:10px 8px;border:0;font-weight:600;white-space:nowrap;height:54px;min-height:54px;box-sizing:border-box;display:flex;align-items:center;justify-content:center;text-align:center;line-height:1.35;overflow:visible;">{judul_header}</div>',
                            unsafe_allow_html=True
                        )

                    if cocok:
                        for item_produk in cocok:
                            kol_nama, kol_sku, kol_qty, kol_aksi = st.columns(
                                lebar_kolom_produk, gap=None
                            )
                            gaya_sel = (
                                "padding:4px 8px;border:0;box-sizing:border-box;"
                                "height:40px;min-height:40px;max-height:40px;"
                                "display:flex;align-items:center;overflow:hidden;"
                                "background:white;color:#243b53;"
                            )
                            kol_nama.markdown(
                                f'<div style="{gaya_sel}">{html.escape(str(item_produk["Nama Barang"]))}</div>',
                                unsafe_allow_html=True
                            )
                            kol_sku.markdown(
                                f'<div style="{gaya_sel}">{html.escape(str(item_produk["SKU"]))}</div>',
                                unsafe_allow_html=True
                            )
                            qty_produk = hitung_stok_sku(item_produk["SKU"])
                            kol_qty.markdown(
                                f'<div style="{gaya_sel}">{html.escape(str(format_angka(qty_produk)))}</div>',
                                unsafe_allow_html=True
                            )
                            if kol_aksi.button(
                                "Details", key=f"details_produk_{item_produk['SKU']}",
                                use_container_width=True
                            ):
                                st.session_state["produk_edit_terpilih"] = item_produk["SKU"]
                                st.session_state["produk_edit_halaman_detail"] = True
                                st.rerun()
                    else:
                        st.info("Produk tidak ditemukan.")
            else:
                p = cari_produk(sku_terpilih) if sku_terpilih else None
                if not p:
                    st.warning("Produk tidak ditemukan atau sudah dihapus.")
                    if st.button("Kembali ke Daftar Produk", key="kembali_daftar_produk_tidak_ditemukan"):
                        st.session_state["produk_edit_halaman_detail"] = False
                        st.session_state.pop("produk_edit_terpilih", None)
                        st.rerun()
                else:
                    if st.button("← Kembali ke Daftar Produk", key="kembali_daftar_produk_detail"):
                        st.session_state["produk_edit_halaman_detail"] = False
                        st.session_state.pop("konfirmasi_edit_produk", None)
                        st.session_state.pop("konfirmasi_hapus_produk", None)
                        st.rerun()

                    sku_pilih = p["SKU"]
                    stok_aktif = hitung_stok_sku(sku_pilih)
                    st.markdown("#### Detail Produk")
                    a, b, c = st.columns(3)
                    a.metric("SKU", p["SKU"])
                    b.metric("Barcode", p.get("Barcode") or "-")
                    c.metric("Qty / Stok Tersedia", f'{format_angka(stok_aktif)} PCS')
                    st.write(f'**Nama Produk:** {p["Nama Barang"]}')
                    st.write(f'**Kategori:** {p["Kategori"] or "-"}')
                    st.write(f'**Ukuran Produk:** {p.get("Ukuran Produk") or "-"}')
                    st.write(f'**Satuan per Karton:** {format_angka(p.get("Satuan per Karton", 0))} PCS')
                    st.markdown("#### Edit Data Produk")
                    with st.form("form_edit_produk"):
                        st.markdown("""
                        <style>
                        [data-testid="stForm"] [data-testid="stHorizontalBlock"] {
                            gap: 8px !important;
                            align-items: end !important;
                        }
                        [data-testid="stForm"] [data-testid="stWidget"] {
                            margin-bottom: 2px !important;
                        }
                        </style>
                        """, unsafe_allow_html=True)
                        kategori_opsi = sorted(set(ambil_kategori() + ([p["Kategori"]] if p["Kategori"] else [])))
                        baris_edit_1 = st.columns(2, gap="small")
                        sku_baru = baris_edit_1[0].text_input("SKU", value=p["SKU"])
                        nama_baru = baris_edit_1[1].text_input("Nama Produk", value=p["Nama Barang"])
                        baris_edit_2 = st.columns(2, gap="small")
                        kategori_baru = baris_edit_2[0].selectbox(
                            "Kategori", [""] + kategori_opsi,
                            index=([""] + kategori_opsi).index(p["Kategori"]) if p["Kategori"] in kategori_opsi else 0
                        )
                        barcode_baru = baris_edit_2[1].text_input("Barcode", value=p.get("Barcode", ""))
                        baris_edit_3 = st.columns(2, gap="small")
                        ukuran_baru = baris_edit_3[0].text_input("Ukuran Produk", value=p.get("Ukuran Produk", ""))
                        karton_baru = baris_edit_3[1].number_input(
                            "Satuan per Karton (PCS)", min_value=0, step=1,
                            value=angka(p.get("Satuan per Karton", 0))
                        )
                        simpan_edit = st.form_submit_button("Simpan Perubahan", use_container_width=True)
                    if simpan_edit:
                        st.session_state["konfirmasi_edit_produk"] = {
                            "sku_lama": p["SKU"], "sku_baru": sku_baru, "nama": nama_baru,
                            "kategori": kategori_baru, "barcode": barcode_baru,
                            "ukuran": ukuran_baru, "karton": karton_baru
                        }
                    if st.session_state.get("konfirmasi_edit_produk", {}).get("sku_lama") == p["SKU"]:
                        d = st.session_state["konfirmasi_edit_produk"]
                        ya, tidak = konfirmasi_aksi(
                            "konfirmasi_edit_produk",
                            f'Apakah Anda yakin akan mengubah data produk **{p["Nama Barang"]} ({p["SKU"]})**?'
                        )
                        if ya:
                            ok, pesan = simpan_perubahan_produk(
                                d["sku_lama"], d["sku_baru"], d["nama"], d["kategori"],
                                d["barcode"], d["ukuran"], d["karton"]
                            )
                            st.session_state.pop("konfirmasi_edit_produk", None)
                            st.success(pesan) if ok else st.error(pesan)
                            if ok:
                                st.session_state["produk_edit_terpilih"] = d["sku_baru"].strip().upper()
                                st.rerun()
                        if tidak:
                            st.session_state.pop("konfirmasi_edit_produk", None)
                            st.info("Perubahan dibatalkan.")

                    st.markdown("---")
                    if st.button("Hapus Produk", key="minta_hapus_produk", type="secondary"):
                        st.session_state["konfirmasi_hapus_produk"] = p["SKU"]
                    if st.session_state.get("konfirmasi_hapus_produk") == p["SKU"]:
                        ya, tidak = konfirmasi_aksi(
                            "konfirmasi_hapus_produk",
                            f'Apakah Anda yakin akan menghapus produk **{p["Nama Barang"]} ({p["SKU"]})**? Riwayat transaksi tetap tersimpan.'
                        )
                        if ya:
                            ok, pesan = hapus_produk(p["SKU"])
                            st.session_state.pop("konfirmasi_hapus_produk", None)
                            st.success(pesan) if ok else st.error(pesan)
                            if ok:
                                st.session_state.pop("produk_edit_terpilih", None)
                                st.session_state["produk_edit_halaman_detail"] = False
                                st.rerun()
                        if tidak:
                            st.session_state.pop("konfirmasi_hapus_produk", None)
                            st.info("Penghapusan dibatalkan.")
    with tab_tambah:
        st.markdown("#### Tambah Produk Baru")

        # Gunakan versi key baru agar seluruh widget benar-benar dibuat ulang
        # dalam keadaan kosong setelah Cancel atau penyimpanan berhasil.
        versi_form_tambah = st.session_state.get("_versi_form_tambah_produk", 0)

        notifikasi_tambah = st.session_state.pop("_notifikasi_tambah_produk", None)
        if notifikasi_tambah:
            jenis_notifikasi, pesan_notifikasi = notifikasi_tambah
            if jenis_notifikasi == "success":
                st.success(pesan_notifikasi)
            else:
                st.error(pesan_notifikasi)

        if st.session_state.pop("_pesan_cancel_tambah_produk", False):
            st.info("Penginputan produk berhasil dibatalkan. Semua kolom telah dikosongkan.")

        # Validasi gagal ditampilkan sebagai pop-up, dengan tombol Close.
        popup_gagal_tambah = st.session_state.get("_popup_gagal_tambah_produk")
        if popup_gagal_tambah:
            @st.dialog("Produk Gagal Ditambahkan")
            def _popup_validasi_tambah_produk():
                st.write("Produk gagal ditambahkan. Periksa bagian berikut:")
                for item_kesalahan in popup_gagal_tambah:
                    st.write(f"- {item_kesalahan}")
                if st.button("Close", key="close_popup_gagal_tambah_produk", use_container_width=True):
                    st.session_state.pop("_popup_gagal_tambah_produk", None)
                    st.rerun()
            _popup_validasi_tambah_produk()

        with st.form("form_tambah_produk"):
            sku = st.text_input("SKU", key=f"tambah_produk_sku_{versi_form_tambah}")
            nama = st.text_input("Nama Produk", key=f"tambah_produk_nama_{versi_form_tambah}")
            kategori = st.selectbox(
                "Kategori", [""] + ambil_kategori(), key=f"tambah_produk_kategori_{versi_form_tambah}"
            )
            barcode = st.text_input("Barcode", key=f"tambah_produk_barcode_{versi_form_tambah}")
            ukuran = st.text_input("Ukuran Produk", key=f"tambah_produk_ukuran_{versi_form_tambah}")
            karton = st.number_input(
                "Satuan per Karton (PCS)", min_value=0, step=1,
                key=f"tambah_produk_karton_{versi_form_tambah}"
            )
            stok_awal = st.number_input(
                "Stok Awal (PCS)", min_value=0, step=1,
                key=f"tambah_produk_stok_awal_{versi_form_tambah}"
            )
            # Tombol Simpan dan Cancel dibuat sejajar seperti halaman Import Data Produk.
            tombol_form_produk = st.columns(2, gap="small")
            simpan = tombol_form_produk[0].form_submit_button(
                "Simpan Produk", type="primary", use_container_width=True
            )
            cancel_tambah_produk = tombol_form_produk[1].form_submit_button(
                "Cancel", use_container_width=True
            )

        if cancel_tambah_produk:
            st.session_state["_konfirmasi_cancel_tambah_produk"] = True
        if st.session_state.get("_konfirmasi_cancel_tambah_produk", False):
            yakin_cancel_produk, batal_cancel_produk = konfirmasi_aksi(
                "popup_cancel_tambah_produk",
                "Apakah Anda yakin akan membatalkan penginputan produk? Semua kolom yang telah diisi akan dikosongkan."
            )
            if yakin_cancel_produk:
                st.session_state["_konfirmasi_cancel_tambah_produk"] = False
                st.session_state["_versi_form_tambah_produk"] = versi_form_tambah + 1
                st.session_state["_pesan_cancel_tambah_produk"] = True
                st.rerun()
            if batal_cancel_produk:
                st.session_state["_konfirmasi_cancel_tambah_produk"] = False
                st.rerun()

        if simpan:
            # Pemeriksaan rinci agar pengguna tahu kolom yang harus diperbaiki.
            kesalahan = []
            if not normalisasi_teks(sku):
                kesalahan.append("SKU: wajib diisi.")
            if not normalisasi_teks(nama):
                kesalahan.append("Nama Produk: wajib diisi.")

            daftar_produk_saat_ini = ambil_produk()
            sku_bersih = normalisasi_teks(sku).upper()
            nama_bersih = normalisasi_teks(nama)
            if sku_bersih and any(x["SKU"].casefold() == sku_bersih.casefold() for x in daftar_produk_saat_ini):
                kesalahan.append("SKU: sudah terdaftar. Gunakan SKU lain.")
            if nama_bersih and any(x["Nama Barang"].strip().casefold() == nama_bersih.casefold() for x in daftar_produk_saat_ini):
                kesalahan.append("Nama Produk: sudah terdaftar. Gunakan nama lain.")
            if angka(stok_awal) < 0:
                kesalahan.append("Stok Awal: tidak boleh negatif.")
            if angka(karton) < 0:
                kesalahan.append("Satuan per Karton: tidak boleh negatif.")

            if kesalahan:
                st.session_state["_popup_gagal_tambah_produk"] = kesalahan
                st.rerun()
            else:
                try:
                    sukses, pesan = tambah_produk(
                        sku, nama, kategori, stok_awal, barcode, ukuran, karton
                    )
                    if sukses:
                        st.session_state["_versi_form_tambah_produk"] = versi_form_tambah + 1
                        st.session_state["_notifikasi_tambah_produk"] = (
                            "success", f"Berhasil! {pesan} Formulir telah dikosongkan."
                        )
                        st.rerun()
                    else:
                        st.session_state["_notifikasi_tambah_produk"] = ("error", pesan)
                        st.rerun()
                except Exception as e:
                    st.error(
                        "Produk gagal ditambahkan pada proses penyimpanan data. "
                        f"Detail kesalahan: {e}. Periksa kembali data atau file penyimpanan."
                    )

    with tab_import:
        st.markdown("#### Import Data Produk")
        if st.session_state.pop("_reset_import_produk", False):
            st.session_state["_versi_import_produk"] = st.session_state.get("_versi_import_produk", 0) + 1
        versi_import_produk = st.session_state.get("_versi_import_produk", 0)
        notifikasi_import_produk = st.session_state.pop("_notifikasi_import_produk", None)
        if notifikasi_import_produk:
            jenis_pesan, isi_pesan = notifikasi_import_produk
            st.success(isi_pesan) if jenis_pesan == "success" else st.error(isi_pesan)
        if st.session_state.pop("_pesan_cancel_import_produk", False):
            st.info("Penginputan import produk berhasil dibatalkan. File dan pilihan input telah dikosongkan.")

        st.caption("Kolom Excel: SKU, Nama Barang, Kategori, Stok, Barcode, Ukuran Produk, Satuan per Karton.")
        st.download_button("Download Template Produk", data=buat_template_produk(), file_name="template_produk.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        file_produk = st.file_uploader("Pilih File Excel Produk", type=["xlsx"], key=f"import_produk_{versi_import_produk}")
        tombol_import_cols = st.columns(2, gap="small")
        proses_import_diklik = tombol_import_cols[0].button("Proses Import Produk", type="primary", use_container_width=True)
        cancel_import_diklik = tombol_import_cols[1].button("Cancel", key="cancel_import_produk", use_container_width=True)

        if cancel_import_diklik:
            st.session_state["_konfirmasi_cancel_import_produk"] = True
        if st.session_state.get("_konfirmasi_cancel_import_produk", False):
            yakin_cancel_import, batal_cancel_import = konfirmasi_aksi(
                "popup_cancel_import_produk",
                "Apakah Anda yakin akan membatalkan import produk? File yang dipilih akan dikosongkan."
            )
            if yakin_cancel_import:
                st.session_state["_konfirmasi_cancel_import_produk"] = False
                # Hapus seluruh input/proses import pada rerun berikutnya.
                st.session_state["_reset_import_produk"] = True
                st.session_state["_pesan_cancel_import_produk"] = True
                st.rerun()
            if batal_cancel_import:
                st.session_state["_konfirmasi_cancel_import_produk"] = False
                st.rerun()

        if proses_import_diklik:
            if file_produk is None:
                st.session_state["_notifikasi_import_produk"] = ("error", "Import produk gagal: Pilih file Excel terlebih dahulu.")
                st.rerun()
            else:
                sukses, pesan, jumlah = jalankan_import_dengan_batas(proses_import_produk, file_produk)
                if sukses:
                    st.session_state["_notifikasi_import_produk"] = ("success", f"{pesan} Jumlah baris: {jumlah}. Formulir telah dikosongkan.")
                    st.session_state["_reset_import_produk"] = True
                else:
                    st.session_state["_notifikasi_import_produk"] = ("error", pesan)
                st.rerun()

    with tab_ledger:
        st.markdown("#### Stock Ledger")
        no_dokumen_ledger = st.session_state.get("detail_transaksi_ledger")
        if no_dokumen_ledger:
            if st.button("← Kembali ke Stock Ledger", key="kembali_detail_stock_ledger"):
                st.session_state.pop("detail_transaksi_ledger", None)
                st.rerun()
            detail_ledger_semua = list(ambil_mutasi())
            for item_cancel in ambil_mutasi_cancel():
                jenis_asli = item_cancel["Jenis Mutasi"].lower()
                jenis_balik = "Masuk" if jenis_asli == "keluar" else "Keluar"
                detail_ledger_semua.append({**item_cancel, "Jenis Mutasi": jenis_balik,
                    "Keterangan": f"Cancel dari {item_cancel['No Surat Jalan']}"})
            detail_ledger = [
                x for x in detail_ledger_semua
                if x["No Surat Jalan"] == no_dokumen_ledger
            ]
            st.subheader(f"Detail Surat Jalan {no_dokumen_ledger}")
            if detail_ledger:
                transaksi_awal = detail_ledger[0]
                st.write(f"**Jenis Transaksi:** {transaksi_awal['Jenis Mutasi']}")
                st.write(f"**Tanggal:** {transaksi_awal['Tanggal']}")
                pihak = transaksi_awal["Nama Vendor"] or transaksi_awal["Nama Customer"]
                st.write(f"**Nama Vendor / Customer:** {pihak or '-'}")
                tabel_detail_ledger = [{
                    "No. Dokumen": x["No Surat Jalan"],
                    "SKU": x["SKU"],
                    "Nama Barang": (cari_produk(x["SKU"]) or {}).get("Nama Barang", "Produk tidak ditemukan"),
                    "Qty": format_angka(x["Qty"]),
                    "Jenis Mutasi": x["Jenis Mutasi"],
                    "Keterangan": x.get("Keterangan", "")
                } for x in detail_ledger]
                tampilkan_tabel(tabel_detail_ledger,
                                ["No. Dokumen", "SKU", "Nama Barang", "Qty", "Jenis Mutasi", "Keterangan"],
                                compact=True)
                st.metric("Total Qty", f"{format_angka(sum(angka(x['Qty']) for x in detail_ledger))} PCS")
            else:
                st.info("Detail surat jalan tidak ditemukan.")
        else:
            data_ledger = data_stock_ledger()
            kolom_ledger = ["Tanggal", "No. Dokumen", "SKU", "Nama Barang", "Keterangan",
                            "Stock Awal", "Stock In", "Retur In", "Stock Out", "Retur Out",
                            "Balance", "Satuan"]
            data_ledger = filter_stock_ledger(data_ledger, kolom_ledger, "ledger")
            if data_ledger:
                st.markdown("""
                <style>
                .st-key-grid_stock_ledger {
                    gap: 0 !important; row-gap: 0 !important; column-gap: 0 !important;
                    padding: 0 !important; margin: 0 !important;
                }
                .st-key-grid_stock_ledger > div,
                .st-key-grid_stock_ledger [data-testid="stVerticalBlock"],
                .st-key-grid_stock_ledger [data-testid="stHorizontalBlock"] {
                    gap: 0 !important; row-gap: 0 !important; column-gap: 0 !important;
                    padding: 0 !important; margin: 0 !important;
                }
                .st-key-grid_stock_ledger [data-testid="stElementContainer"] {
                    gap: 0 !important; padding: 0 !important; margin: 0 !important;
                }
                .st-key-grid_stock_ledger [data-testid="column"] {
                    padding-left: 0 !important; padding-right: 0 !important;
                }
                .st-key-grid_stock_ledger [data-testid="stButton"] > button {
                    min-height: 42px !important; height: 42px !important;
                    max-height: 42px !important; padding: 0 5px !important;
                    margin: 0 !important; border: 1px solid #dce8f5 !important;
                    box-sizing: border-box !important;
                    border-radius: 0 !important; box-shadow: none !important;
                    font-size: 11px !important; line-height: 1.2 !important;
                    white-space: normal !important;
                }
                .st-key-grid_stock_ledger [data-testid="stButton"],
                .st-key-grid_stock_ledger [data-testid="stButton"] > div {
                    margin: 0 !important; padding: 0 !important;
                    min-height: 42px !important; height: 42px !important;
                    max-height: 42px !important;
                }
                .st-key-grid_stock_ledger [data-testid="stVerticalBlock"],
                .st-key-grid_stock_ledger [data-testid="stVerticalBlock"] > div,
                .st-key-grid_stock_ledger [data-testid="stHorizontalBlock"] {
                    gap: 0 !important; row-gap: 0 !important; column-gap: 0 !important;
                    margin: 0 !important; padding: 0 !important;
                }
                .st-key-grid_stock_ledger [data-testid="stElementContainer"] {
                    margin: 0 !important; padding: 0 !important;
                }
                </style>
                """, unsafe_allow_html=True)
                lebar_ledger = [1.0, 1.25, 1.25, 1.8, 1.8, 0.9, 0.8, 0.8, 0.8, 0.8, 1.2, 0.55]
                with st.container(key="grid_stock_ledger"):
                    header_ledger = st.columns(lebar_ledger, gap=None)
                    for col, nama_col in zip(header_ledger, kolom_ledger):
                        col.markdown(
                            f'<div style="background:#1769aa;color:white;padding:5px 4px;'
                            f'border:1px solid #dce8f5;box-sizing:border-box;font-size:11px;font-weight:600;'
                            f'min-height:52px;height:auto;box-sizing:border-box;display:flex;align-items:center;line-height:1.3;white-space:normal;overflow:visible;">'
                            f'{html.escape(nama_col)}</div>', unsafe_allow_html=True
                        )
                    for nomor, row in enumerate(data_ledger):
                        cells = st.columns(lebar_ledger, gap=None)
                        for idx, nama_col in enumerate(kolom_ledger):
                            nilai = row.get(nama_col, "")
                            if nama_col == "No. Dokumen":
                                if cells[idx].button(str(nilai), key=f"buka_ledger_{nomor}_{nilai}",
                                                     use_container_width=True, help="Klik untuk membuka detail surat jalan"):
                                    st.session_state["detail_transaksi_ledger"] = str(nilai)
                                    st.rerun()
                            else:
                                cells[idx].markdown(
                                    f'<div style="background:white;color:#243b53;padding:4px;'
                                    f'border:1px solid #dce8f5;box-sizing:border-box;font-size:11px;height:42px;'
                                    f'min-height:42px;max-height:42px;display:flex;align-items:center;'
                                    f'white-space:nowrap;overflow:hidden;">'
                                    f'{html.escape(str(nilai))}</div>', unsafe_allow_html=True
                                )
            else:
                st.info("Belum ada data stock ledger.")
            tombol_export(data_ledger, "stock_ledger.xlsx", "Stock Ledger")

    # -----------------------------------------------------
    # BARANG MASUK
    # -----------------------------------------------------
    with tab_masuk:
        if st.session_state.get("detail_transaksi_masuk"):
            no_detail = st.session_state["detail_transaksi_masuk"]
            edit_mode = st.session_state.get("edit_transaksi_masuk") == no_detail
            snapshot_key = "transaksi_dicancel_masuk_" + no_detail
            data_detail = [x for x in ambil_mutasi() if x["Jenis Mutasi"].lower() == "masuk" and x["No Surat Jalan"] == no_detail]
            if not data_detail:
                data_detail = [x for x in ambil_mutasi_cancel() if x["Jenis Mutasi"].lower() == "masuk" and x["No Surat Jalan"] == no_detail]
            if not data_detail and st.session_state.get(snapshot_key):
                data_detail = st.session_state[snapshot_key]
                st.warning("Transaksi ini telah dicancel dan tidak lagi dihitung dalam stok.")
            if st.button("← Kembali ke Daftar Barang Masuk", key="kembali_detail_masuk"):
                st.session_state.pop("detail_transaksi_masuk", None)
                st.session_state.pop("edit_transaksi_masuk", None)
                st.session_state.pop(snapshot_key, None)
                st.rerun()
            st.subheader(("Ubah Transaksi " if edit_mode else "Detail Transaksi ") + no_detail)
            if data_detail:
                vendor_lama = data_detail[0]["Nama Vendor"]
                dokumen_cancel = status_dokumen(no_detail, "Masuk") == "Cancel"
                if dokumen_cancel: st.error("Status Dokumen: CANCEL")
                else: st.success("Status Dokumen: COMPLETE")
                tanggal_lama = tanggal_dari_teks(data_detail[0]["Tanggal"]) or date.today()
                if edit_mode and not dokumen_cancel and not st.session_state.get(snapshot_key):
                    vendor_opsi = sorted({x["Nama Vendor"] for x in ambil_vendors() if x.get("Nama Vendor")})
                    produk_opsi = {f'{p["Nama Barang"]} | {p["SKU"]}': p["SKU"] for p in ambil_produk()}
                    with st.form("form_ubah_transaksi_masuk"):
                        vendor_edit = st.selectbox("Nama Vendor", vendor_opsi, index=vendor_opsi.index(vendor_lama) if vendor_lama in vendor_opsi else 0)
                        tanggal_edit = st.date_input("Tanggal Masuk", value=tanggal_lama)
                        daftar_edit = []
                        for idx, row in enumerate(data_detail):
                            labels = list(produk_opsi)
                            label_lama = next((k for k,v in produk_opsi.items() if v == row["SKU"]), "")
                            pilih = st.selectbox(f"Item {idx+1}", labels, index=labels.index(label_lama) if label_lama in labels else 0, key=f"edit_masuk_sku_{idx}")
                            qty_edit = st.number_input(f"Qty {idx+1}", min_value=1, step=1, value=max(1, angka(row["Qty"])), key=f"edit_masuk_qty_{idx}")
                            daftar_edit.append({"SKU": produk_opsi[pilih], "Qty": qty_edit})
                        simpan_edit = st.form_submit_button("Simpan Perubahan", type="primary", use_container_width=True)
                    if simpan_edit:
                        ok, msg = simpan_perubahan_transaksi(no_detail, "Masuk", tanggal_edit, vendor_edit, daftar_edit)
                        if ok:
                            st.session_state.pop("edit_transaksi_masuk", None)
                            st.session_state.pop("detail_transaksi_masuk", None)
                            st.session_state["_pesan_edit_masuk"] = msg
                            st.rerun()
                        else: st.error(msg)
                    if st.button("Cancel Perubahan", key="batal_edit_masuk", use_container_width=True):
                        st.session_state.pop("edit_transaksi_masuk", None); st.rerun()
                else:
                    st.write(f"**Nama Vendor:** {vendor_lama}")
                    st.write(f"**Tanggal:** {data_detail[0]['Tanggal']}")
                    tabel_detail = [{"No Surat Jalan": x["No Surat Jalan"], "Nama Vendor": x["Nama Vendor"], "SKU": x["SKU"], "Nama Barang": (cari_produk(x["SKU"]) or {}).get("Nama Barang", "Produk tidak ditemukan"), "Qty": x["Qty"]} for x in data_detail]
                    tampilkan_tabel(tabel_detail, ["No Surat Jalan", "Nama Vendor", "SKU", "Nama Barang", "Qty"])
                    st.metric("Total Qty", format_angka(sum(angka(x["Qty"]) for x in data_detail)) + " PCS")
                    if not dokumen_cancel and not st.session_state.get(snapshot_key):
                        ca, cb = st.columns(2)
                        if ca.button("Ubah Transaksi", key="ubah_detail_masuk", use_container_width=True):
                            st.session_state["edit_transaksi_masuk"] = no_detail; st.rerun()
                        if cb.button("Cancel Transaksi", key="cancel_detail_masuk", use_container_width=True):
                            st.session_state["konfirmasi_cancel_transaksi_masuk"] = True
                    if st.session_state.get("konfirmasi_cancel_transaksi_masuk"):
                        ya, tidak = konfirmasi_aksi("popup_cancel_transaksi_masuk", f"Apakah Anda yakin akan mencancel transaksi {no_detail}?")
                        if ya:
                            st.session_state[snapshot_key] = data_detail
                            batalkan_transaksi(no_detail, "Masuk")
                            st.session_state["konfirmasi_cancel_transaksi_masuk"] = False
                            st.rerun()
                        if tidak:
                            st.session_state["konfirmasi_cancel_transaksi_masuk"] = False; st.rerun()
            else: st.info("Detail transaksi tidak ditemukan.")
        else:
            pesan_edit = st.session_state.pop("_pesan_edit_masuk", None)
            pesan_cancel = st.session_state.pop("_pesan_cancel_masuk", None)
            if pesan_edit: st.success(pesan_edit)
            if pesan_cancel: st.success(pesan_cancel)

            sub_input, sub_import = st.tabs(["Input Manual", "Import Excel"])
            with sub_input:
                indeks_hapus_masuk = st.session_state.pop("_hapus_baris_masuk_index", None)
                if indeks_hapus_masuk is not None:
                    for prefix in ["produk_masuk_terpilih_", "filter_item_masuk_", "pilih_item_masuk_dropdown_", "masuk_qty_"]:
                        st.session_state.pop(f"{prefix}{indeks_hapus_masuk}", None)
                if st.session_state.pop("cancel_form_masuk_confirmed", False):
                    jumlah_baris_sebelumnya = st.session_state.get("jumlah_baris_masuk", 1)
                    for k in ["vendor_masuk_terpilih", "cari_vendor_masuk", "filter_vendor_masuk", "tanggal_masuk_manual"]:
                        st.session_state.pop(k, None)
                    st.session_state["pilih_vendor_masuk_dropdown"] = ""
                    for i in range(jumlah_baris_sebelumnya):
                        for prefix in ["cari_produk_masuk_", "filter_item_masuk_", "produk_masuk_terpilih_"]:
                            st.session_state.pop(f"{prefix}{i}", None)
                        st.session_state[f"pilih_item_masuk_dropdown_{i}"] = ""
                        st.session_state[f"masuk_qty_{i}"] = 0
                    st.session_state.jumlah_baris_masuk = 1
                    st.session_state["konfirmasi_cancel_masuk"] = False
                    st.info("Penginputan barang masuk berhasil dibatalkan. Semua kolom telah dikosongkan.")
                if st.session_state.pop("reset_form_masuk_berhasil", False):
                    jumlah_baris_sebelumnya = st.session_state.get("jumlah_baris_masuk", 1)
                    for k in ["vendor_masuk_terpilih", "cari_vendor_masuk", "filter_vendor_masuk", "tanggal_masuk_manual"]:
                        st.session_state.pop(k, None)
                    # Kosongkan nilai widget secara eksplisit sebelum widget dibuat ulang.
                    st.session_state["pilih_vendor_masuk_dropdown"] = ""
                    for i in range(jumlah_baris_sebelumnya):
                        for prefix in ["cari_produk_masuk_", "filter_item_masuk_", "produk_masuk_terpilih_"]:
                            st.session_state.pop(f"{prefix}{i}", None)
                        st.session_state[f"pilih_item_masuk_dropdown_{i}"] = ""
                        st.session_state[f"masuk_qty_{i}"] = 0
                    st.session_state.jumlah_baris_masuk = 1
                    st.success(st.session_state.pop("notifikasi_masuk_berhasil", "Barang masuk berhasil disimpan."))
                if "jumlah_baris_masuk" not in st.session_state:
                    st.session_state.jumlah_baris_masuk = 1
                daftar_vendor = sorted({normalisasi_teks(x.get("Nama Vendor")) for x in ambil_vendors() if normalisasi_teks(x.get("Nama Vendor"))}, key=str.casefold)
                vendor_sebelumnya = st.session_state.get("vendor_masuk_terpilih", "")
                opsi_vendor_dropdown = [""] + daftar_vendor
                index_vendor = opsi_vendor_dropdown.index(vendor_sebelumnya) if vendor_sebelumnya in opsi_vendor_dropdown else 0
                vendor_pilih = st.selectbox(
                    "Nama Vendor",
                    options=opsi_vendor_dropdown,
                    index=index_vendor,
                    key="pilih_vendor_masuk_dropdown",
                    placeholder="Ketik nama vendor untuk mencari...",
                    help="Ketik nama vendor, lalu pilih dari daftar saran.",
                    label_visibility="visible",
                    format_func=lambda x: "Pilih nama vendor..." if x == "" else x
                )
                st.session_state["vendor_masuk_terpilih"] = vendor_pilih
                tanggal_masuk = st.date_input("Tanggal Masuk", value=date.today(), key="tanggal_masuk_manual")
                st.markdown("#### Daftar Barang Masuk")
                # Header bergaya Excel; input dan proses transaksi di bawah tetap sama.
                st.markdown("""
                <style>
                .st-key-grid_barang_masuk [data-testid="stVerticalBlock"] { gap: 0.18rem !important; }
                .st-key-grid_barang_masuk [data-testid="stHorizontalBlock"] {
                    gap: 0.35rem !important;
                    border-bottom: 1px solid #d7dee7;
                    padding: 2px 0 4px 0;
                    align-items: center;
                }
                .st-key-grid_barang_masuk [data-testid="stSelectbox"], 
                .st-key-grid_barang_masuk [data-testid="stNumberInput"] { margin-bottom: 0 !important; }
                </style>
                """, unsafe_allow_html=True)
                lebar_kolom_barang = [0.35, 5.8, 1.0, 0.85]
                with st.container(key="grid_barang_masuk"):
                    st.markdown("""
                    <table style="width:100%; border-collapse:collapse; table-layout:fixed; margin:0 0 4px 0;">
                      <thead><tr style="background:#1769a6; color:white;">
                        <th style="width:5%; text-align:left; padding:5px 6px; border:1px solid #d7dee7;">No.</th>
                        <th style="width:72%; text-align:left; padding:5px 6px; border:1px solid #d7dee7;">Nama Item</th>
                        <th style="width:13%; text-align:left; padding:5px 6px; border:1px solid #d7dee7;">Qty</th>
                        <th style="width:10%; text-align:center; padding:9px 4px; border:1px solid #d7dee7;">Aksi</th>
                      </tr></thead>
                    </table>
                    """, unsafe_allow_html=True)
                    daftar_produk = ambil_produk()
                    daftar_barang = []
                    for i in range(st.session_state.jumlah_baris_masuk):
                        with st.container():
                            cn, ca, cq, ch = st.columns(lebar_kolom_barang, gap="small")
                            cn.markdown(f"**{i + 1}**")
                            opsi_item_masuk = {f'{x["Nama Barang"]} | {x["SKU"]}': x["SKU"] for x in daftar_produk}
                            item_masuk_sebelumnya = next((label for label, sku in opsi_item_masuk.items() if sku == st.session_state.get(f"produk_masuk_terpilih_{i}")), "")
                            opsi_item_masuk_dropdown = [""] + list(opsi_item_masuk.keys())
                            index_item_masuk = opsi_item_masuk_dropdown.index(item_masuk_sebelumnya) if item_masuk_sebelumnya in opsi_item_masuk_dropdown else 0
                            pilihan_item_masuk = ca.selectbox(
                                "Nama Item",
                                options=opsi_item_masuk_dropdown,
                                index=index_item_masuk,
                                key=f"pilih_item_masuk_dropdown_{i}",
                                placeholder="Ketik nama item atau SKU untuk mencari...",
                                help="Ketik nama item atau SKU, lalu pilih dari daftar saran.",
                                label_visibility="collapsed",
                                format_func=lambda x: "Ketik nama item atau SKU..." if x == "" else x
                            )
                            tombol_tambah, tombol_kurang = ch.columns(2, gap="small")
                            if tombol_tambah.button("＋", key=f"tambah_masuk_baris_{i}", help="Tambah baris barang setelah baris ini"):
                                st.session_state.jumlah_baris_masuk += 1
                                st.rerun()
                            if tombol_kurang.button("−", key=f"minus_masuk_{i}", disabled=st.session_state.jumlah_baris_masuk <= 1, help="Kurangi baris barang"):
                                st.session_state.jumlah_baris_masuk -= 1
                                st.session_state["_hapus_baris_masuk_index"] = i
                                st.rerun()
                            selected = opsi_item_masuk.get(pilihan_item_masuk, "")
                            st.session_state[f"produk_masuk_terpilih_{i}"] = selected
                            qty = cq.number_input("Qty", min_value=0, step=1, key=f"masuk_qty_{i}", label_visibility="collapsed")
                            daftar_barang.append({"SKU": selected or "", "Qty": qty})
                if st.button("＋ Tambah Baris Baru", key="tambah_baris_masuk", use_container_width=True):
                    st.session_state.jumlah_baris_masuk += 1
                    st.rerun()
                if st.button("Simpan Barang Masuk", type="primary", use_container_width=True, key="simpan_barang_masuk_manual"):
                    sukses, pesan = simpan_transaksi(tanggal_masuk, "Masuk", daftar_barang, nama_vendor=vendor_pilih)
                    if sukses:
                        st.session_state["notifikasi_masuk_berhasil"] = pesan
                        st.session_state["reset_form_masuk_berhasil"] = True
                        st.rerun()
                    else:
                        st.error(f"Barang masuk gagal disimpan: {pesan}")
                if st.button("Cancel", key="cancel_barang_masuk_manual", use_container_width=True):
                    st.session_state["konfirmasi_cancel_masuk"] = True
                if st.session_state.get("konfirmasi_cancel_masuk", False):
                    yakin_masuk, batal_masuk = konfirmasi_aksi(
                        "popup_cancel_masuk",
                        "Apakah Anda yakin akan membatalkan penginputan barang masuk? Semua kolom yang telah diisi akan dikosongkan."
                    )
                    if yakin_masuk:
                        st.session_state["konfirmasi_cancel_masuk"] = False
                        st.session_state["cancel_form_masuk_confirmed"] = True
                        st.rerun()
                    if batal_masuk:
                        st.session_state["konfirmasi_cancel_masuk"] = False
                        st.rerun()
            with sub_import:
                st.write("Template import berisi Tanggal, Nama Vendor, SKU, dan Qty. Nomor surat jalan dibuat otomatis untuk setiap transaksi sesuai proses import.")
                st.download_button("Download Template Barang Masuk", data=buat_template_masuk(), file_name="template_barang_masuk.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                tanggal_import_masuk = st.date_input("Tanggal Transaksi Import", value=date.today(), key="tanggal_import_masuk")
                file_masuk = st.file_uploader("Pilih File Excel Barang Masuk", type=["xlsx"], key="file_import_masuk")
                if st.button("Proses Import Barang Masuk"):
                    if file_masuk is None: st.warning("Pilih file terlebih dahulu.")
                    else:
                        sukses, pesan, jumlah = jalankan_import_dengan_batas(proses_import_mutasi, file_masuk, "Masuk", tanggal_import_masuk)
                        st.success(pesan) if sukses else st.error(pesan)
                        if sukses: st.rerun()
            st.markdown("#### Riwayat Barang Masuk")
            mutasi_masuk = [x for x in (ambil_mutasi() + ambil_mutasi_cancel()) if x["Jenis Mutasi"].lower() == "masuk"]
            ringkas_masuk = {}
            for x in mutasi_masuk:
                key = x["No Surat Jalan"]
                if key not in ringkas_masuk:
                    ringkas_masuk[key] = {"No Surat Jalan": key, "Nama Vendor": x["Nama Vendor"], "Nama Barang": [], "Total Qty": 0}
                nama_produk = (cari_produk(x["SKU"]) or {}).get("Nama Barang", x["SKU"])
                if nama_produk not in ringkas_masuk[key]["Nama Barang"]:
                    ringkas_masuk[key]["Nama Barang"].append(nama_produk)
                ringkas_masuk[key]["Total Qty"] += angka(x["Qty"])
            kolom_riwayat_masuk = ["No Surat Jalan", "Nama Vendor", "Nama Barang", "Total Qty", "Status"]
            data_riwayat_masuk = [
                {
                    "No Surat Jalan": no_sj,
                    "Nama Vendor": row["Nama Vendor"],
                    "Nama Barang": ", ".join(row["Nama Barang"]),
                    "Total Qty": format_angka(row["Total Qty"]),
                    "Status": status_dokumen(no_sj, "Masuk")
                }
                for no_sj, row in reversed(list(ringkas_masuk.items()))
            ]
            data_riwayat_masuk = filter_stock_ledger(
                data_riwayat_masuk, kolom_riwayat_masuk, "filter_riwayat_barang_masuk"
            )
            st.markdown("""
            <style>
            .st-key-riwayat_masuk_excel [data-testid="stHorizontalBlock"] {
                gap: 0 !important;
                align-items: stretch;
                border-bottom: 1px solid #dce8f5;
                border-left: 1px solid #dce8f5;
                border-right: 1px solid #dce8f5;
                padding: 0 !important;
                margin: 0 !important;
                box-sizing: border-box;
            }
            .st-key-riwayat_masuk_excel [data-testid="stVerticalBlock"],
            .st-key-riwayat_masuk_excel [data-testid="stVerticalBlock"] > div,
            .st-key-riwayat_masuk_excel [data-testid="stHorizontalBlock"] {
                gap: 0 !important; row-gap: 0 !important; column-gap: 0 !important;
                margin: 0 !important; padding: 0 !important;
            }
            .st-key-riwayat_masuk_excel [data-testid="stElementContainer"] {
                margin: 0 !important; padding: 0 !important;
            }
            .st-key-riwayat_masuk_excel [data-testid="column"] {
                padding-left:0 !important;
                padding-right:0 !important;
                border-right:1px solid #dce8f5;
                box-sizing:border-box;
            }
            .st-key-riwayat_masuk_excel [data-testid="stButton"] > button {
                min-height:29px; height:29px; width:100%;
                padding:2px 6px !important; border-radius:0 !important;
                border:1px solid #dce8f5 !important;
                box-shadow:none !important; font-size:12px !important;
                box-sizing:border-box;
            }
            .st-key-riwayat_masuk_excel [data-testid="column"] [data-testid="stMarkdownContainer"] {
                min-height:29px;
                display:flex;
                align-items:center;
                padding:2px 6px;
                box-sizing:border-box;
                color:#243b53;
            }
            </style>
            <table style="width:100%; border-collapse:collapse; table-layout:fixed; margin:0 0 4px 0;">
              <thead><tr style="background:#1769a6; color:white;">
                <th style="width:19%; text-align:left; padding:5px 6px; border:1px solid #dce8f5;">No Surat Jalan</th>
                <th style="width:22%; text-align:left; padding:5px 6px; border:1px solid #dce8f5;">Nama Vendor</th>
                <th style="width:47%; text-align:left; padding:5px 6px; border:1px solid #dce8f5;">Nama Barang</th>
                <th style="width:12%; text-align:left; padding:5px 6px; border:1px solid #dce8f5;">Total Qty</th>
                <th style="width:12%; text-align:left; padding:5px 6px; border:1px solid #dce8f5;">Status</th>
              </tr></thead>
            </table>
            """, unsafe_allow_html=True)
            with st.container(key="riwayat_masuk_excel"):
                for row in data_riwayat_masuk:
                    a, b, c, d, e = st.columns([1.25, 1.45, 3.5, 0.65, 0.8], gap=None)
                    if a.button(row["No Surat Jalan"], key="buka_masuk_" + row["No Surat Jalan"]):
                        st.session_state["detail_transaksi_masuk"] = row["No Surat Jalan"]
                        st.rerun()
                    b.write(row["Nama Vendor"])
                    c.write(row["Nama Barang"])
                    d.write(row["Total Qty"])
                    e.write("🟥 Cancel" if row["Status"] == "Cancel" else "🟩 Complete")

    # -----------------------------------------------------
    # BARANG KELUAR
    # -----------------------------------------------------
    with tab_keluar:
        if st.session_state.get("detail_transaksi_keluar"):
            no_detail = st.session_state["detail_transaksi_keluar"]
            edit_mode = st.session_state.get("edit_transaksi_keluar") == no_detail
            snapshot_key = "transaksi_dicancel_keluar_" + no_detail
            data_detail = [x for x in ambil_mutasi() if x["Jenis Mutasi"].lower() == "keluar" and x["No Surat Jalan"] == no_detail]
            if not data_detail:
                data_detail = [x for x in ambil_mutasi_cancel() if x["Jenis Mutasi"].lower() == "keluar" and x["No Surat Jalan"] == no_detail]
            if not data_detail and st.session_state.get(snapshot_key):
                data_detail = st.session_state[snapshot_key]
                st.warning("Transaksi ini telah dicancel dan tidak lagi dihitung dalam stok.")
            if st.button("← Kembali ke Daftar Barang Keluar", key="kembali_detail_keluar"):
                st.session_state.pop("detail_transaksi_keluar", None)
                st.session_state.pop("edit_transaksi_keluar", None)
                st.session_state.pop(snapshot_key, None)
                st.rerun()
            st.subheader(("Ubah Transaksi " if edit_mode else "Detail Transaksi ") + no_detail)
            if data_detail:
                customer_lama = data_detail[0]["Nama Customer"]
                dokumen_cancel = status_dokumen(no_detail, "Keluar") == "Cancel"
                if dokumen_cancel: st.error("Status Dokumen: CANCEL")
                else: st.success("Status Dokumen: COMPLETE")
                tanggal_lama = tanggal_dari_teks(data_detail[0]["Tanggal"]) or date.today()
                if edit_mode and not dokumen_cancel and not st.session_state.get(snapshot_key):
                    customer_opsi = sorted({x["Nama Customer"] for x in ambil_customers() if x.get("Nama Customer")})
                    produk_opsi = {f'{p["Nama Barang"]} | {p["SKU"]}': p["SKU"] for p in ambil_produk()}
                    with st.form("form_ubah_transaksi_keluar"):
                        customer_edit = st.selectbox("Nama Customer", customer_opsi, index=customer_opsi.index(customer_lama) if customer_lama in customer_opsi else 0)
                        tanggal_edit = st.date_input("Tanggal Keluar", value=tanggal_lama)
                        daftar_edit = []
                        for idx, row in enumerate(data_detail):
                            labels = list(produk_opsi)
                            label_lama = next((k for k,v in produk_opsi.items() if v == row["SKU"]), "")
                            pilih = st.selectbox(f"Item {idx+1}", labels, index=labels.index(label_lama) if label_lama in labels else 0, key=f"edit_keluar_sku_{idx}")
                            qty_edit = st.number_input(f"Qty {idx+1}", min_value=1, step=1, value=max(1, angka(row["Qty"])), key=f"edit_keluar_qty_{idx}")
                            daftar_edit.append({"SKU": produk_opsi[pilih], "Qty": qty_edit})
                        simpan_edit = st.form_submit_button("Simpan Perubahan", type="primary", use_container_width=True)
                    if simpan_edit:
                        ok, msg = simpan_perubahan_transaksi(no_detail, "Keluar", tanggal_edit, customer_edit, daftar_edit)
                        if ok:
                            st.session_state.pop("edit_transaksi_keluar", None)
                            st.session_state.pop("detail_transaksi_keluar", None)
                            st.session_state["_pesan_edit_keluar"] = msg
                            st.rerun()
                        else: st.error(msg)
                    if st.button("Cancel Perubahan", key="batal_edit_keluar", use_container_width=True):
                        st.session_state.pop("edit_transaksi_keluar", None); st.rerun()
                else:
                    st.write(f"**Nama Customer:** {customer_lama}")
                    st.write(f"**Tanggal:** {data_detail[0]['Tanggal']}")
                    tabel_detail = [{"No Surat Jalan": x["No Surat Jalan"], "Nama Customer": x["Nama Customer"], "SKU": x["SKU"], "Nama Barang": (cari_produk(x["SKU"]) or {}).get("Nama Barang", "Produk tidak ditemukan"), "Qty": x["Qty"]} for x in data_detail]
                    tampilkan_tabel(tabel_detail, ["No Surat Jalan", "Nama Customer", "SKU", "Nama Barang", "Qty"])
                    st.metric("Total Qty", format_angka(sum(angka(x["Qty"]) for x in data_detail)) + " PCS")
                    if not dokumen_cancel and not st.session_state.get(snapshot_key):
                        ca, cb = st.columns(2)
                        if ca.button("Ubah Transaksi", key="ubah_detail_keluar", use_container_width=True):
                            st.session_state["edit_transaksi_keluar"] = no_detail; st.rerun()
                        if cb.button("Cancel Transaksi", key="cancel_detail_keluar", use_container_width=True):
                            st.session_state["konfirmasi_cancel_transaksi_keluar"] = True
                    if st.session_state.get("konfirmasi_cancel_transaksi_keluar"):
                        ya, tidak = konfirmasi_aksi("popup_cancel_transaksi_keluar", f"Apakah Anda yakin akan mencancel transaksi {no_detail}?")
                        if ya:
                            st.session_state[snapshot_key] = data_detail
                            batalkan_transaksi(no_detail, "Keluar")
                            st.session_state["konfirmasi_cancel_transaksi_keluar"] = False
                            st.rerun()
                        if tidak:
                            st.session_state["konfirmasi_cancel_transaksi_keluar"] = False; st.rerun()
            else: st.info("Detail transaksi tidak ditemukan.")
        else:
            pesan_edit = st.session_state.pop("_pesan_edit_keluar", None)
            pesan_cancel = st.session_state.pop("_pesan_cancel_keluar", None)
            if pesan_edit: st.success(pesan_edit)
            if pesan_cancel: st.success(pesan_cancel)

            sub_input, sub_import = st.tabs(["Input Manual", "Import Excel"])
            with sub_input:
                indeks_hapus_keluar = st.session_state.pop("_hapus_baris_keluar_index", None)
                if indeks_hapus_keluar is not None:
                    for prefix in ["produk_keluar_terpilih_", "filter_item_keluar_", "pilih_item_keluar_dropdown_", "keluar_qty_"]:
                        st.session_state.pop(f"{prefix}{indeks_hapus_keluar}", None)
                if st.session_state.pop("cancel_form_keluar_confirmed", False):
                    jumlah_baris_sebelumnya = st.session_state.get("jumlah_baris_keluar", 1)
                    for k in ["customer_keluar_terpilih", "cari_customer_keluar", "filter_customer_keluar", "tanggal_keluar_manual"]:
                        st.session_state.pop(k, None)
                    st.session_state["pilih_customer_keluar_dropdown"] = ""
                    for i in range(jumlah_baris_sebelumnya):
                        for prefix in ["cari_produk_keluar_", "filter_item_keluar_", "produk_keluar_terpilih_"]:
                            st.session_state.pop(f"{prefix}{i}", None)
                        st.session_state[f"pilih_item_keluar_dropdown_{i}"] = ""
                        st.session_state[f"keluar_qty_{i}"] = 0
                    st.session_state.jumlah_baris_keluar = 1
                    st.session_state["konfirmasi_cancel_keluar"] = False
                    st.info("Penginputan barang keluar berhasil dibatalkan. Semua kolom telah dikosongkan.")
                if st.session_state.pop("reset_form_keluar_berhasil", False):
                    jumlah_baris_sebelumnya = st.session_state.get("jumlah_baris_keluar", 1)
                    for k in ["customer_keluar_terpilih", "cari_customer_keluar", "filter_customer_keluar", "tanggal_keluar_manual"]:
                        st.session_state.pop(k, None)
                    # Kosongkan nilai widget secara eksplisit sebelum widget dibuat ulang.
                    st.session_state["pilih_customer_keluar_dropdown"] = ""
                    for i in range(jumlah_baris_sebelumnya):
                        for prefix in ["cari_produk_keluar_", "filter_item_keluar_", "produk_keluar_terpilih_"]:
                            st.session_state.pop(f"{prefix}{i}", None)
                        st.session_state[f"pilih_item_keluar_dropdown_{i}"] = ""
                        st.session_state[f"keluar_qty_{i}"] = 0
                    st.session_state.jumlah_baris_keluar = 1
                    st.success(st.session_state.pop("notifikasi_keluar_berhasil", "Barang keluar berhasil disimpan."))
                if "jumlah_baris_keluar" not in st.session_state:
                    st.session_state.jumlah_baris_keluar = 1
                daftar_customer = sorted({normalisasi_teks(x.get("Nama Customer")) for x in ambil_customers() if normalisasi_teks(x.get("Nama Customer"))}, key=str.casefold)
                customer_sebelumnya = st.session_state.get("customer_keluar_terpilih", "")
                opsi_customer_dropdown = [""] + daftar_customer
                index_customer = opsi_customer_dropdown.index(customer_sebelumnya) if customer_sebelumnya in opsi_customer_dropdown else 0
                customer_pilih = st.selectbox(
                    "Nama Customer",
                    options=opsi_customer_dropdown,
                    index=index_customer,
                    key="pilih_customer_keluar_dropdown",
                    placeholder="Ketik nama customer untuk mencari...",
                    help="Ketik nama customer, lalu pilih dari daftar saran.",
                    label_visibility="visible",
                    format_func=lambda x: "Pilih nama customer..." if x == "" else x
                )
                st.session_state["customer_keluar_terpilih"] = customer_pilih
                tanggal_keluar = st.date_input("Tanggal Keluar", value=date.today(), key="tanggal_keluar_manual")
                st.markdown("#### Daftar Barang Keluar")
                # Header bergaya Excel; input dan proses transaksi di bawah tetap sama.
                st.markdown("""
                <style>
                .st-key-grid_barang_keluar [data-testid="stVerticalBlock"] { gap: 0.18rem !important; }
                .st-key-grid_barang_keluar [data-testid="stHorizontalBlock"] {
                    gap: 0.35rem !important;
                    border-bottom: 1px solid #d7dee7;
                    padding: 2px 0 4px 0;
                    align-items: center;
                }
                .st-key-grid_barang_keluar [data-testid="stSelectbox"], 
                .st-key-grid_barang_keluar [data-testid="stNumberInput"] { margin-bottom: 0 !important; }
                </style>
                """, unsafe_allow_html=True)
                lebar_kolom_barang = [0.35, 5.8, 1.0, 0.85]
                with st.container(key="grid_barang_keluar"):
                    st.markdown("""
                    <table style="width:100%; border-collapse:collapse; table-layout:fixed; margin:0 0 4px 0;">
                      <thead><tr style="background:#1769a6; color:white;">
                        <th style="width:5%; text-align:left; padding:5px 6px; border:1px solid #d7dee7;">No.</th>
                        <th style="width:72%; text-align:left; padding:5px 6px; border:1px solid #d7dee7;">Nama Item</th>
                        <th style="width:13%; text-align:left; padding:5px 6px; border:1px solid #d7dee7;">Qty</th>
                        <th style="width:10%; text-align:center; padding:9px 4px; border:1px solid #d7dee7;">Aksi</th>
                      </tr></thead>
                    </table>
                    """, unsafe_allow_html=True)
                    daftar_produk = ambil_produk()
                    daftar_barang = []
                    for i in range(st.session_state.jumlah_baris_keluar):
                        with st.container():
                            cn, ca, cq, ch = st.columns(lebar_kolom_barang, gap="small")
                            cn.markdown(f"**{i + 1}**")
                            opsi_item_keluar = {f'{x["Nama Barang"]} | {x["SKU"]}': x["SKU"] for x in daftar_produk}
                            item_keluar_sebelumnya = next((label for label, sku in opsi_item_keluar.items() if sku == st.session_state.get(f"produk_keluar_terpilih_{i}")), "")
                            opsi_item_keluar_dropdown = [""] + list(opsi_item_keluar.keys())
                            index_item_keluar = opsi_item_keluar_dropdown.index(item_keluar_sebelumnya) if item_keluar_sebelumnya in opsi_item_keluar_dropdown else 0
                            pilihan_item_keluar = ca.selectbox(
                                "Nama Item",
                                options=opsi_item_keluar_dropdown,
                                index=index_item_keluar,
                                key=f"pilih_item_keluar_dropdown_{i}",
                                placeholder="Ketik nama item atau SKU untuk mencari...",
                                help="Ketik nama item atau SKU, lalu pilih dari daftar saran.",
                                label_visibility="collapsed",
                                format_func=lambda x: "Ketik nama item atau SKU..." if x == "" else x
                            )
                            tombol_tambah, tombol_kurang = ch.columns(2, gap="small")
                            if tombol_tambah.button("＋", key=f"tambah_keluar_baris_{i}", help="Tambah baris barang setelah baris ini"):
                                st.session_state.jumlah_baris_keluar += 1
                                st.rerun()
                            if tombol_kurang.button("−", key=f"minus_keluar_{i}", disabled=st.session_state.jumlah_baris_keluar <= 1, help="Kurangi baris barang"):
                                st.session_state.jumlah_baris_keluar -= 1
                                st.session_state["_hapus_baris_keluar_index"] = i
                                st.rerun()
                            selected = opsi_item_keluar.get(pilihan_item_keluar, "")
                            st.session_state[f"produk_keluar_terpilih_{i}"] = selected
                            qty = cq.number_input("Qty", min_value=0, step=1, key=f"keluar_qty_{i}", label_visibility="collapsed")
                            daftar_barang.append({"SKU": selected or "", "Qty": qty})
                if st.button("＋ Tambah Baris Baru", key="tambah_baris_keluar", use_container_width=True):
                    st.session_state.jumlah_baris_keluar += 1
                    st.rerun()
                if st.button("Simpan Barang Keluar", type="primary", use_container_width=True, key="simpan_barang_keluar_manual"):
                    sukses, pesan = simpan_transaksi(tanggal_keluar, "Keluar", daftar_barang, nama_customer=customer_pilih)
                    if sukses:
                        st.session_state["notifikasi_keluar_berhasil"] = pesan
                        st.session_state["reset_form_keluar_berhasil"] = True
                        st.rerun()
                    else:
                        if "melebihi stock saat ini" in pesan.lower():
                            @st.dialog("Peringatan Stock")
                            def popup_stock_keluar():
                                st.warning(pesan)
                                if st.button("Close", key="close_popup_stock_keluar", use_container_width=True):
                                    st.rerun()
                            popup_stock_keluar()
                        else:
                            st.error(f"Barang keluar gagal disimpan: {pesan}")
                if st.button("Cancel", key="cancel_barang_keluar_manual", use_container_width=True):
                    st.session_state["konfirmasi_cancel_keluar"] = True
                if st.session_state.get("konfirmasi_cancel_keluar", False):
                    yakin_keluar, batal_keluar = konfirmasi_aksi(
                        "popup_cancel_keluar",
                        "Apakah Anda yakin akan membatalkan penginputan barang keluar? Semua kolom yang telah diisi akan dikosongkan."
                    )
                    if yakin_keluar:
                        st.session_state["konfirmasi_cancel_keluar"] = False
                        st.session_state["cancel_form_keluar_confirmed"] = True
                        st.rerun()
                    if batal_keluar:
                        st.session_state["konfirmasi_cancel_keluar"] = False
                        st.rerun()
            with sub_import:
                st.write("Template import berisi Tanggal, Nama Customer, SKU, dan Qty. Nomor surat jalan dibuat otomatis.")
                st.download_button("Download Template Barang Keluar", data=buat_template_keluar(), file_name="template_barang_keluar.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                tanggal_import_keluar = st.date_input("Tanggal Transaksi Import", value=date.today(), key="tanggal_import_keluar")
                file_keluar = st.file_uploader("Pilih File Excel Barang Keluar", type=["xlsx"], key="file_import_keluar")
                if st.button("Proses Import Barang Keluar"):
                    if file_keluar is None: st.warning("Pilih file terlebih dahulu.")
                    else:
                        sukses, pesan, jumlah = jalankan_import_dengan_batas(proses_import_mutasi, file_keluar, "Keluar", tanggal_import_keluar)
                        st.success(pesan) if sukses else st.error(pesan)
                        if sukses: st.rerun()
            st.markdown("#### Riwayat Barang Keluar")
            mutasi_keluar = [x for x in (ambil_mutasi() + ambil_mutasi_cancel()) if x["Jenis Mutasi"].lower() == "keluar"]
            ringkas_keluar = {}
            for x in mutasi_keluar:
                key = x["No Surat Jalan"]
                if key not in ringkas_keluar:
                    ringkas_keluar[key] = {"No Surat Jalan": key, "Nama Customer": x["Nama Customer"], "Nama Barang": [], "Total Qty": 0}
                nama_produk = (cari_produk(x["SKU"]) or {}).get("Nama Barang", x["SKU"])
                if nama_produk not in ringkas_keluar[key]["Nama Barang"]:
                    ringkas_keluar[key]["Nama Barang"].append(nama_produk)
                ringkas_keluar[key]["Total Qty"] += angka(x["Qty"])
            kolom_riwayat_keluar = ["No Surat Jalan", "Nama Customer", "Nama Barang", "Total Qty", "Status"]
            data_riwayat_keluar = [
                {
                    "No Surat Jalan": no_sj,
                    "Nama Customer": row["Nama Customer"],
                    "Nama Barang": ", ".join(row["Nama Barang"]),
                    "Total Qty": format_angka(row["Total Qty"]),
                    "Status": status_dokumen(no_sj, "Keluar")
                }
                for no_sj, row in reversed(list(ringkas_keluar.items()))
            ]
            data_riwayat_keluar = filter_stock_ledger(
                data_riwayat_keluar, kolom_riwayat_keluar, "filter_riwayat_barang_keluar"
            )
            st.markdown("""
            <style>
            .st-key-riwayat_keluar_excel [data-testid="stHorizontalBlock"] {
                gap: 0 !important;
                align-items: stretch;
                border-bottom: 1px solid #dce8f5;
                border-left: 1px solid #dce8f5;
                border-right: 1px solid #dce8f5;
                padding: 0 !important;
                margin: 0 !important;
                box-sizing: border-box;
            }
            .st-key-riwayat_keluar_excel [data-testid="stVerticalBlock"],
            .st-key-riwayat_keluar_excel [data-testid="stVerticalBlock"] > div,
            .st-key-riwayat_keluar_excel [data-testid="stHorizontalBlock"] {
                gap: 0 !important; row-gap: 0 !important; column-gap: 0 !important;
                margin: 0 !important; padding: 0 !important;
            }
            .st-key-riwayat_keluar_excel [data-testid="stElementContainer"] {
                margin: 0 !important; padding: 0 !important;
            }
            .st-key-riwayat_keluar_excel [data-testid="column"] {
                padding-left:0 !important;
                padding-right:0 !important;
                border-right:1px solid #dce8f5;
                box-sizing:border-box;
            }
            .st-key-riwayat_keluar_excel [data-testid="stButton"] > button {
                min-height:29px; height:29px; width:100%;
                padding:2px 6px !important; border-radius:0 !important;
                border:1px solid #dce8f5 !important;
                box-shadow:none !important; font-size:12px !important;
                box-sizing:border-box;
            }
            .st-key-riwayat_keluar_excel [data-testid="column"] [data-testid="stMarkdownContainer"] {
                min-height:29px;
                display:flex;
                align-items:center;
                padding:2px 6px;
                box-sizing:border-box;
                color:#243b53;
            }
            </style>
            <table style="width:100%; border-collapse:collapse; table-layout:fixed; margin:0 0 4px 0;">
              <thead><tr style="background:#1769a6; color:white;">
                <th style="width:19%; text-align:left; padding:5px 6px; border:1px solid #dce8f5;">No Surat Jalan</th>
                <th style="width:22%; text-align:left; padding:5px 6px; border:1px solid #dce8f5;">Nama Customer</th>
                <th style="width:47%; text-align:left; padding:5px 6px; border:1px solid #dce8f5;">Nama Barang</th>
                <th style="width:12%; text-align:left; padding:5px 6px; border:1px solid #dce8f5;">Total Qty</th>
                <th style="width:12%; text-align:left; padding:5px 6px; border:1px solid #dce8f5;">Status</th>
              </tr></thead>
            </table>
            """, unsafe_allow_html=True)
            with st.container(key="riwayat_keluar_excel"):
                for row in data_riwayat_keluar:
                    a, b, c, d, e = st.columns([1.25, 1.45, 3.5, 0.65, 0.8], gap=None)
                    if a.button(row["No Surat Jalan"], key="buka_keluar_" + row["No Surat Jalan"]):
                        st.session_state["detail_transaksi_keluar"] = row["No Surat Jalan"]
                        st.rerun()
                    b.write(row["Nama Customer"])
                    c.write(row["Nama Barang"])
                    d.write(row["Total Qty"])
                    e.write("🟥 Cancel" if row["Status"] == "Cancel" else "🟩 Complete")


# =========================================================
# 23. RETUR BARANG
# =========================================================

elif halaman == "Retur Barang":

    st.subheader("Retur Barang")

    tab_input, tab_import, tab_data = st.tabs([
        "Tambah Retur (+)",
        "Import Retur",
        "Daftar Retur"
    ])

    # -----------------------------------------------------
    # INPUT MANUAL
    # -----------------------------------------------------
    with tab_input:
        jenis_retur = st.radio("Jenis Retur", ["Retur dari Customer (Return In)", "Retur ke Supplier (Return Out)"], horizontal=True, key="jenis_retur_barang")
        is_supplier_return = jenis_retur.startswith("Retur ke Supplier")
        st.write("Retur customer menambah stok (Return In); retur ke supplier mengurangi stok (Return Out).")
        if "jumlah_baris_retur" not in st.session_state:
            st.session_state.jumlah_baris_retur = 1
        c1, c2 = st.columns(2)
        with c1:
            if st.button("Tambah Baris Retur", key="tambah_retur"):
                st.session_state.jumlah_baris_retur += 1; st.rerun()
        with c2:
            if st.button("Kurangi Baris Retur", key="kurang_retur", disabled=st.session_state.jumlah_baris_retur <= 1):
                st.session_state.jumlah_baris_retur -= 1; st.rerun()
        daftar_produk = ambil_produk()
        if not daftar_produk:
            st.warning("Belum ada produk.")
        else:
            tanggal_retur = st.date_input("Tanggal Retur", value=date.today(), key="tanggal_input_retur")
            if is_supplier_return:
                vendor_retur = st.selectbox("Supplier", [""] + [x["Nama Vendor"] for x in ambil_vendors()], key="supplier_retur")
                customer_retur = ""
            else:
                customer_retur = st.text_input("Nama Customer", key="customer_retur_input")
                vendor_retur = ""
            st.markdown("#### Daftar Barang Retur")
            daftar_barang = []
            for i in range(st.session_state.jumlah_baris_retur):
                st.markdown(f"**Barang Retur ke-{i + 1}**")
                cari = st.text_input(f"Cari Nama Produk atau SKU {i + 1}", key=f"retur_cari_produk_{i}", placeholder="Ketik nama produk atau SKU")
                cocok = [x for x in daftar_produk if cari.strip().casefold() in x["Nama Barang"].casefold() or cari.strip().casefold() in x["SKU"].casefold()] if cari.strip() else []
                sku_key = f"retur_sku_terpilih_{i}"
                terpilih = st.session_state.get(sku_key, "")
                if cari.strip():
                    if cocok:
                        st.caption("Klik hasil untuk memilih produk:")
                        for produk_cocok in cocok[:20]:
                            ca, cb = st.columns([5, 1])
                            ca.write(f'**{produk_cocok["Nama Barang"]}** · SKU `{produk_cocok["SKU"]}`')
                            if cb.button("Pilih", key=f'retur_pilih_{i}_{produk_cocok["SKU"]}'):
                                st.session_state[sku_key] = produk_cocok["SKU"]
                                st.rerun()
                    else:
                        st.info("Produk tidak ditemukan.")
                produk_pilih = cari_produk(terpilih) if terpilih else None
                if produk_pilih:
                    st.success(f'Dipilih: {produk_pilih["Nama Barang"]} · {produk_pilih["SKU"]}')
                else:
                    st.caption("Belum ada produk dipilih.")
                col_a, col_b = st.columns([1, 2])
                with col_a:
                    qty = st.number_input(f"Qty Retur {i + 1}", min_value=0, step=1, key=f"retur_qty_{i}")
                with col_b:
                    alasan = st.text_input(f"Keterangan / Alasan {i + 1}", key=f"retur_alasan_{i}")
                daftar_barang.append({"SKU": terpilih, "Qty": qty, "Alasan Retur": alasan})
            if st.button("Simpan Retur", key="simpan_retur_manual", type="primary", use_container_width=True):
                if is_supplier_return:
                    sukses, pesan = simpan_retur_supplier(tanggal_retur, vendor_retur, daftar_barang)
                else:
                    sukses, pesan = simpan_retur(tanggal_retur, customer_retur, daftar_barang)
                if sukses:
                    st.success(pesan)
                    st.session_state.jumlah_baris_retur = 1
                    for i in range(30):
                        st.session_state.pop(f"retur_sku_terpilih_{i}", None)
                    st.rerun()
                else:
                    st.error(pesan)
        if not is_supplier_return:
            with st.expander("Informasi Sisa Barang yang Dapat Diretur"):
                sisa = daftar_sisa_retur()
                if sisa: tampilkan_tabel(sisa, ["SKU", "No SJ", "Sisa"])
                else: st.info("Belum ada barang keluar yang dapat diretur.")

    # -----------------------------------------------------
    # IMPORT RETUR
    # -----------------------------------------------------

    with tab_import:
        st.write(
            "Import menggunakan kolom Tanggal, Nama Customers, SKU, "
            "Qty Retur, dan Alasan Retur. Nomor retur dibuat otomatis."
        )

        st.download_button(
            "Download Template Retur",
            data=buat_template_retur(),
            file_name="template_retur.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

        file_retur = st.file_uploader(
            "Pilih File Excel Retur",
            type=["xlsx"],
            key="file_retur"
        )

        if st.button("Proses Import Retur"):
            if file_retur is None:
                st.warning("Pilih file Excel terlebih dahulu.")
            else:
                sukses, pesan, jumlah = jalankan_import_dengan_batas(proses_import_retur, file_retur)

                if sukses:
                    st.success(f"{pesan} Jumlah baris: {jumlah}")
                    st.rerun()
                else:
                    st.error(pesan)

    # -----------------------------------------------------
    # DAFTAR RETUR
    # -----------------------------------------------------

    with tab_data:
        pencarian = st.text_input(
            "Cari Nomor Retur, Customer, SKU, atau Nama Barang",
            key="cari_data_retur"
        )

        hasil = []

        for item in ambil_mutasi():
            if item["Jenis Mutasi"].lower() not in ["retur", "return in"]:
                continue

            produk = cari_produk(item["SKU"]) or {}

            baris = {
                "Tanggal": item["Tanggal"],
                "No Surat Jalan": item["No Surat Jalan"],
                "Nama Customer": item["Nama Customer"],
                "SKU": item["SKU"],
                "Nama Item": produk.get("Nama Barang", ""),
                "Qty Retur": item["Qty"],
                "Alasan Retur": item["Alasan Retur"],
                "No SJ Referensi": item["No SJ Referensi"]
            }

            teks = " ".join(str(x) for x in baris.values()).lower()

            if pencarian.lower() in teks:
                hasil.append(baris)

        tampilkan_tabel(
            hasil,
            [
                "Tanggal",
                "No Surat Jalan",
                "Nama Customer",
                "SKU",
                "Nama Item",
                "Qty Retur",
                "Alasan Retur",
                "No SJ Referensi"
            ]
        )

        tombol_export(
            hasil,
            "report_retur_barang.xlsx",
            "Retur Barang"
        )


# =========================================================
# 24. ANALISIS PERSEDIAAN
# =========================================================

elif halaman == "Analisis Persediaan":

    st.subheader("Analisis Persediaan")

    st.write(
        "Analisis menggunakan data barang keluar dan retur selama "
        "6 bulan terakhir. Seluruh perhitungan menggunakan satuan PCS."
    )

    hasil, daftar_bulan = analisis_persediaan()

    if not hasil:
        st.warning("Belum ada data produk.")

    else:
        jumlah_kritis = sum(
            1 for x in hasil
            if x["Status"] == "Persediaan Kritis"
        )

        jumlah_pemesanan = sum(
            1 for x in hasil
            if x["Status"] == "Perlu Pemesanan"
        )

        jumlah_pemantauan = sum(
            1 for x in hasil
            if x["Status"] == "Perlu Pemantauan"
        )

        jumlah_aman = sum(
            1 for x in hasil
            if x["Status"] == "Persediaan Aman"
        )

        c1, c2, c3, c4 = st.columns(4)

        c1.metric("Persediaan Kritis", format_angka(jumlah_kritis))
        c2.metric("Perlu Pemesanan", format_angka(jumlah_pemesanan))
        c3.metric("Perlu Pemantauan", format_angka(jumlah_pemantauan))
        c4.metric("Persediaan Aman", format_angka(jumlah_aman))

        st.markdown("---")

        pencarian = st.text_input(
            "Cari SKU atau Nama Barang",
            key="cari_analisis"
        )

        status_pilihan = [
            "Semua Status",
            "Persediaan Kritis",
            "Perlu Pemesanan",
            "Perlu Pemantauan",
            "Persediaan Aman",
            "Belum Ada Stok Keluar"
        ]

        status_filter = st.selectbox(
            "Filter Status",
            status_pilihan
        )

        hasil_filter = []

        for item in hasil:
            cocok_cari = (
                pencarian.lower() in item["SKU"].lower()
                or pencarian.lower() in item["Nama Barang"].lower()
            )

            cocok_status = (
                status_filter == "Semua Status"
                or item["Status"] == status_filter
            )

            if cocok_cari and cocok_status:
                hasil_filter.append(item)

        hasil_filter = filter_semua_kolom(
            hasil_filter,
            list(hasil[0].keys()),
            "analisis_semua_kolom"
        )

        kolom_tampil = [
            "SKU",
            "Nama Barang",
            "Kategori",
            "Stok",
            "Lama Produk Bertahan (Hari)",
            "Status"
        ]

        tampilkan_tabel(
            hasil_filter,
            kolom_tampil
        )

        data_export = [
            {
                "SKU": x["SKU"],
                "Nama Barang": x["Nama Barang"],
                "Kategori": x["Kategori"],
                "Qty": x["Stok"],
                "Status": x["Status"],
                "Lama Produk Bertahan (Hari)": x["Lama Produk Bertahan (Hari)"]
            }
            for x in hasil_filter
        ]

        tombol_export(
            data_export,
            "analisis_persediaan.xlsx",
            "Analisis Persediaan"
        )

        with st.expander("Lihat Rincian Perhitungan 6 Bulan"):
            kolom_bulanan = [
                "SKU",
                "Nama Barang"
            ] + daftar_bulan

            tampilkan_tabel(
                hasil_filter,
                kolom_bulanan
            )

        with st.expander("Aturan Analisis Persediaan"):
            aturan = [
                {
                    "Kode": "R0",
                    "Kondisi": "Stok keluar bersih 6 bulan = 0",
                    "Hasil": "Belum Ada Stok Keluar"
                },
                {
                    "Kode": "R1",
                    "Kondisi": "Stok saat ini < kebutuhan rata-rata 1 bulan",
                    "Hasil": "Persediaan Kritis"
                },
                {
                    "Kode": "R2",
                    "Kondisi": "Stok saat ini = kebutuhan rata-rata 1 bulan",
                    "Hasil": "Perlu Pemesanan"
                },
                {
                    "Kode": "R3",
                    "Kondisi": "Stok saat ini > 1 bulan dan < 2 bulan kebutuhan",
                    "Hasil": "Perlu Pemantauan"
                },
                {
                    "Kode": "R4",
                    "Kondisi": "Stok saat ini >= kebutuhan 2 bulan",
                    "Hasil": "Persediaan Aman"
                }
            ]

            tampilkan_tabel(
                aturan,
                ["Kode", "Kondisi", "Hasil"]
            )

            st.caption(
                "Lama produk bertahan dihitung berdasarkan stok saat ini "
                "dibandingkan rata-rata pengeluaran harian selama 180 hari."
            )


# =========================================================
# 25. FORECASTING STOCK
# =========================================================

elif halaman == "Forecasting Stock":

    st.subheader("Forecasting Stock")

    st.write(
        "Estimasi kebutuhan persediaan otomatis berdasarkan rata-rata "
        "barang keluar bersih selama 6 bulan terakhir. "
        "Estimasi kedatangan barang adalah 1 bulan setelah tanggal submit, "
        "dengan target persediaan untuk 3 bulan setelah barang tiba."
    )

    st.info(
        "Perhitungan menggunakan Forward Chaining. "
        "Stok saat submit dikurangi estimasi pemakaian selama waktu tunggu "
        "1 bulan, kemudian dibandingkan dengan kebutuhan 3 bulan berikutnya."
    )

    with st.form("form_submit_forecasting"):
        tanggal_submit = st.date_input(
            "Tanggal Submit Forecasting",
            value=date.today(),
            key="tanggal_submit_forecasting"
        )

        submit_forecast = st.form_submit_button(
            "Submit Forecasting Stock",
            use_container_width=True
        )

    if submit_forecast:
        if not ambil_produk():
            st.warning("Data produk belum tersedia. Tambahkan produk terlebih dahulu.")
        else:
            hasil_forecast, tanggal_tiba = buat_forecast_stock(
                tanggal_submit
            )

            id_forecast = datetime.now().strftime("%Y%m%d%H%M%S")

            simpan_riwayat_forecast(
                hasil_forecast,
                id_forecast
            )

            st.session_state["hasil_forecast_terakhir"] = hasil_forecast
            st.session_state["id_forecast_terakhir"] = id_forecast
            st.session_state["tanggal_tiba_terakhir"] = tanggal_tiba.strftime(
                "%Y-%m-%d"
            )

            st.success(
                "Forecasting berhasil dibuat dan disimpan. "
                f"Estimasi barang tiba: {tanggal_tiba.strftime('%d-%m-%Y')}."
            )

    hasil_tampil = st.session_state.get(
        "hasil_forecast_terakhir",
        []
    )

    if hasil_tampil:
        jumlah_perlu_order = sum(
            1 for x in hasil_tampil
            if x["Rekomendasi Qty Order"] > 0
        )

        total_rekomendasi = sum(
            angka(x["Rekomendasi Qty Order"])
            for x in hasil_tampil
        )

        jumlah_tanpa_pemakaian = sum(
            1 for x in hasil_tampil
            if x["Rata-rata Keluar per Bulan"] == 0
        )

        st.markdown("---")
        st.subheader("Hasil Forecasting")

        c1, c2, c3 = st.columns(3)
        c1.metric("Total SKU Dianalisis", format_angka(len(hasil_tampil)))
        c2.metric("SKU Perlu Pemesanan", format_angka(jumlah_perlu_order))
        c3.metric("Total Rekomendasi Order", f"{format_angka(total_rekomendasi)} PCS")

        st.caption(
            "Tanggal submit: "
            + hasil_tampil[0]["Tanggal Submit"]
            + " | Estimasi barang tiba: "
            + hasil_tampil[0]["Estimasi Barang Tiba"]
        )

        kolom_forecast_tampil = [
            "Tanggal Submit",
            "Estimasi Barang Tiba",
            "SKU",
            "Nama Barang",
            "Stok Saat Submit",
            "Total Keluar Bersih 6 Bulan",
            "Rata-rata Keluar per Bulan",
            "Estimasi Keluar Saat Menunggu",
            "Estimasi Stok Saat Tiba",
            "Target Stok 3 Bulan",
            "Rekomendasi Qty Order",
            "Hasil Forward Chaining"
        ]

        col_judul, col_export = st.columns([5, 1])
        with col_judul:
            st.markdown("#### Data Forecasting Stock")
        with col_export:
            st.download_button(
                "⬇ Export Excel",
                data=export_excel(hasil_tampil, "Forecasting Stock"),
                file_name="forecasting_stock.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
        hasil_tampil = filter_semua_kolom(
            hasil_tampil, kolom_forecast_tampil, "forecasting_filter"
        )
        tampilkan_tabel(hasil_tampil, kolom_forecast_tampil)

        st.markdown("---")
        st.subheader("Rincian Aturan Forward Chaining")

        aturan_forecast = [
            {
                "Kode Aturan": "F1",
                "Fakta / Kondisi": "Mengambil total barang keluar dan retur 6 bulan terakhir",
                "Inferensi": "Rata-rata keluar bersih per bulan = (keluar - retur) / 6"
            },
            {
                "Kode Aturan": "F2",
                "Fakta / Kondisi": "Rata-rata keluar per bulan dan waktu tunggu 1 bulan tersedia",
                "Inferensi": "Estimasi keluar selama menunggu = rata-rata × 1 bulan"
            },
            {
                "Kode Aturan": "F3",
                "Fakta / Kondisi": "Stok saat submit dan estimasi keluar saat menunggu tersedia",
                "Inferensi": "Estimasi stok saat tiba = stok saat submit - estimasi keluar saat menunggu"
            },
            {
                "Kode Aturan": "F4",
                "Fakta / Kondisi": "Rata-rata keluar per bulan tersedia",
                "Inferensi": "Target stok setelah barang tiba = rata-rata × 3 bulan"
            },
            {
                "Kode Aturan": "F5",
                "Fakta / Kondisi": "Estimasi stok saat tiba lebih kecil dari target stok 3 bulan",
                "Inferensi": "Rekomendasi order = pembulatan ke atas (target - estimasi stok saat tiba)"
            },
            {
                "Kode Aturan": "F6",
                "Fakta / Kondisi": "Estimasi stok saat tiba sama dengan atau lebih besar dari target",
                "Inferensi": "Tidak perlu pemesanan"
            }
        ]

        tampilkan_tabel(
            aturan_forecast,
            ["Kode Aturan", "Fakta / Kondisi", "Inferensi"]
        )

        st.caption(
            "Catatan: rekomendasi order sudah memperhitungkan kebutuhan selama "
            "1 bulan menunggu kedatangan dan persediaan 3 bulan setelah barang tiba. "
            "Produk tanpa barang keluar bersih selama periode analisis tidak "
            "diberi rekomendasi pembelian otomatis."
        )

    # Riwayat hasil forecasting disimpan terpisah dari data transaksi utama.
    with st.expander("Riwayat Submit Forecasting"):
        riwayat_forecast = baca_csv(FILE_FORECASTING)

        if riwayat_forecast:
            id_terakhir = riwayat_forecast[-1].get("ID Forecast", "")

            hasil_riwayat_terakhir = [
                {
                    k: v
                    for k, v in item.items()
                    if k != "ID Forecast"
                }
                for item in riwayat_forecast
                if item.get("ID Forecast", "") == id_terakhir
            ]

            tampilkan_tabel(
                hasil_riwayat_terakhir,
                [
                    "Tanggal Submit",
                    "Estimasi Barang Tiba",
                    "SKU",
                    "Nama Barang",
                    "Stok Saat Submit",
                    "Rata-rata Keluar per Bulan",
                    "Rekomendasi Qty Order",
                    "Hasil Forward Chaining"
                ]
            )

            tombol_export(
                hasil_riwayat_terakhir,
                "riwayat_forecasting_stock.xlsx",
                "Riwayat Forecast"
            )
        else:
            st.info("Belum ada riwayat submit forecasting.")


# =========================================================
# 26. DATA CUSTOMERS DAN VENDOR
# =========================================================

elif halaman == "Data Customers dan Vendor":

    st.subheader("Data Customers dan Vendor")
    tab_customer, tab_vendor, tab_import_customer, tab_import_vendor = st.tabs([
        "Data Customers", "Data Vendor", "Import Customers (+)", "Import Vendor (+)"
    ])

    with tab_customer:
        data = ambil_customers()
        kode_terpilih = st.session_state.get("customer_terpilih")
        item = next(
            (x for x in data if x.get("Kode Customer") == kode_terpilih),
            None
        )

        if item:
            # Layar detail customer terpisah dari daftar.
            st.markdown("### Detail Customer")
            if st.button("← Kembali ke Daftar Customer", key="kembali_daftar_customer"):
                st.session_state.pop("customer_terpilih", None)
                st.rerun()

            st.markdown("---")
            kolom_detail_customer, kolom_edit_customer = st.columns(2)

            with kolom_detail_customer:
                st.markdown("#### Detail Customer")
                st.write(f'**Nama Customer:** {item.get("Nama Customer", "") or "-"}')
                st.write(f'**Kode Customer:** {item.get("Kode Customer", "") or "-"}')
                st.write(f'**Alamat Customer:** {item.get("Alamat", "") or "-"}')

            with kolom_edit_customer:
                st.markdown("#### Edit Data Customer")
                with st.form("edit_customer_form"):
                    nama = st.text_input("Nama Customer", value=item.get("Nama Customer", ""))
                    alamat = st.text_area("Alamat Customer", value=item.get("Alamat", ""))
                    edit = st.form_submit_button("Simpan Perubahan", use_container_width=True)
                if edit:
                    st.session_state["confirm_customer_edit"] = {
                        "kode": kode_terpilih, "nama": nama, "alamat": alamat
                    }

            if st.session_state.get("confirm_customer_edit", {}).get("kode") == kode_terpilih:
                d = st.session_state["confirm_customer_edit"]
                ya, tidak = konfirmasi_aksi(
                    "confirm_customer_edit",
                    f'Apakah Anda yakin akan mengubah data customer **{item["Nama Customer"]}**?'
                )
                if ya:
                    duplikat = any(
                        x["Kode Customer"] != kode_terpilih
                        and x["Nama Customer"].strip().casefold() == d["nama"].strip().casefold()
                        for x in ambil_customers()
                    )
                    ok, msg = (
                        (False, "Nama customer sudah digunakan.")
                        if duplikat else
                        ubah_master(
                            FILE_CUSTOMER, KOLOM_CUSTOMER, "Kode Customer",
                            kode_terpilih,
                            {"Nama Customer": d["nama"], "Alamat": d["alamat"]}
                        )
                    )
                    st.session_state.pop("confirm_customer_edit", None)
                    st.success(msg) if ok else st.error(msg)
                    if ok:
                        st.rerun()
                if tidak:
                    st.session_state.pop("confirm_customer_edit", None)
                    st.info("Perubahan dibatalkan.")

            if st.button("Hapus Customer", key="hapus_customer"):
                st.session_state["confirm_customer_delete"] = kode_terpilih
            if st.session_state.get("confirm_customer_delete") == kode_terpilih:
                ya, tidak = konfirmasi_aksi(
                    "confirm_customer_delete",
                    f'Apakah Anda yakin akan menghapus customer **{item["Nama Customer"]}**?'
                )
                if ya:
                    ok, msg = hapus_master(
                        FILE_CUSTOMER, KOLOM_CUSTOMER, "Kode Customer", kode_terpilih
                    )
                    st.session_state.pop("confirm_customer_delete", None)
                    st.session_state.pop("customer_terpilih", None)
                    st.success(msg) if ok else st.error(msg)
                    if ok:
                        st.rerun()
                if tidak:
                    st.session_state.pop("confirm_customer_delete", None)
                    st.info("Penghapusan dibatalkan.")
        else:
            # Daftar customer dengan pencarian di kiri dan form tambah di kanan.
            kolom_daftar_customer, kolom_tambah_customer = st.columns([2, 1])

            with kolom_daftar_customer:
                st.markdown("#### Data Customers")
                cari_customer = st.text_input(
                    "Cari / Filter Customer",
                    key="filter_data_customer",
                    placeholder="Cari nama, kode, atau alamat customer..."
                )
                data_customer_filter = [
                    x for x in data
                    if cari_customer.strip().casefold() in " ".join([
                        str(x.get("Nama Customer", "")),
                        str(x.get("Kode Customer", "")),
                        str(x.get("Alamat", ""))
                    ]).casefold()
                ] if cari_customer.strip() else data

                if data_customer_filter:
                    for customer in data_customer_filter:
                        c1, c2 = st.columns([5, 1])
                        c1.write(
                            f'**{customer["Nama Customer"]}** · {customer["Kode Customer"]}'
                        )
                        if c2.button(
                            "Detail",
                            key=f'detail_customer_{customer["Kode Customer"]}'
                        ):
                            st.session_state["customer_terpilih"] = customer["Kode Customer"]
                            st.rerun()
                elif data:
                    st.info("Tidak ada customer yang cocok dengan pencarian.")
                else:
                    st.info("Belum ada data customer.")

            with kolom_tambah_customer:
                st.markdown("#### Tambah Customer")
                with st.form("form_customer"):
                    nama_baru = st.text_input("Nama Customer Baru")
                    alamat_baru = st.text_area("Alamat Customer")
                    simpan = st.form_submit_button("Simpan Customer", use_container_width=True)
                if simpan:
                    ok, msg = tambah_customer(nama_baru, alamat_baru)
                    st.success(msg) if ok else st.error(msg)
                    if ok:
                        st.rerun()

    with tab_vendor:
        data = ambil_vendors()
        kode_terpilih = st.session_state.get("vendor_terpilih")
        item = next(
            (x for x in data if x.get("Kode Vendor") == kode_terpilih),
            None
        )

        if item:
            # Layar detail vendor terpisah dari daftar.
            st.markdown("### Detail Vendor")
            if st.button("← Kembali ke Daftar Vendor", key="kembali_daftar_vendor"):
                st.session_state.pop("vendor_terpilih", None)
                st.rerun()

            st.markdown("---")
            kolom_detail_vendor, kolom_edit_vendor = st.columns(2)

            with kolom_detail_vendor:
                st.markdown("#### Detail Vendor")
                st.write(f'**Nama Vendor:** {item.get("Nama Vendor", "") or "-"}')
                st.write(f'**Kode Vendor:** {item.get("Kode Vendor", "") or "-"}')
                st.write(f'**Alamat Vendor:** {item.get("Alamat", "") or "-"}')

            with kolom_edit_vendor:
                st.markdown("#### Edit Data Vendor")
                with st.form("edit_vendor_form"):
                    nama = st.text_input("Nama Vendor", value=item.get("Nama Vendor", ""))
                    alamat = st.text_area("Alamat Vendor", value=item.get("Alamat", ""))
                    edit = st.form_submit_button("Simpan Perubahan", use_container_width=True)
                if edit:
                    st.session_state["confirm_vendor_edit"] = {
                        "kode": kode_terpilih, "nama": nama, "alamat": alamat
                    }

            if st.session_state.get("confirm_vendor_edit", {}).get("kode") == kode_terpilih:
                d = st.session_state["confirm_vendor_edit"]
                ya, tidak = konfirmasi_aksi(
                    "confirm_vendor_edit",
                    f'Apakah Anda yakin akan mengubah data vendor **{item["Nama Vendor"]}**?'
                )
                if ya:
                    duplikat = any(
                        x["Kode Vendor"] != kode_terpilih
                        and x["Nama Vendor"].strip().casefold() == d["nama"].strip().casefold()
                        for x in ambil_vendors()
                    )
                    ok, msg = (
                        (False, "Nama vendor sudah digunakan.")
                        if duplikat else
                        ubah_master(
                            FILE_VENDOR, KOLOM_VENDOR, "Kode Vendor",
                            kode_terpilih,
                            {"Nama Vendor": d["nama"], "Alamat": d["alamat"]}
                        )
                    )
                    st.session_state.pop("confirm_vendor_edit", None)
                    st.success(msg) if ok else st.error(msg)
                    if ok:
                        st.rerun()
                if tidak:
                    st.session_state.pop("confirm_vendor_edit", None)
                    st.info("Perubahan dibatalkan.")

            if st.button("Hapus Vendor", key="hapus_vendor"):
                st.session_state["confirm_vendor_delete"] = kode_terpilih
            if st.session_state.get("confirm_vendor_delete") == kode_terpilih:
                ya, tidak = konfirmasi_aksi(
                    "confirm_vendor_delete",
                    f'Apakah Anda yakin akan menghapus vendor **{item["Nama Vendor"]}**?'
                )
                if ya:
                    ok, msg = hapus_master(
                        FILE_VENDOR, KOLOM_VENDOR, "Kode Vendor", kode_terpilih
                    )
                    st.session_state.pop("confirm_vendor_delete", None)
                    st.session_state.pop("vendor_terpilih", None)
                    st.success(msg) if ok else st.error(msg)
                    if ok:
                        st.rerun()
                if tidak:
                    st.session_state.pop("confirm_vendor_delete", None)
                    st.info("Penghapusan dibatalkan.")
        else:
            # Daftar vendor dengan pencarian di kiri dan form tambah di kanan.
            kolom_daftar_vendor, kolom_tambah_vendor = st.columns([2, 1])

            with kolom_daftar_vendor:
                st.markdown("#### Data Vendor")
                cari_vendor = st.text_input(
                    "Cari / Filter Vendor",
                    key="filter_data_vendor",
                    placeholder="Cari nama, kode, atau alamat vendor..."
                )
                data_vendor_filter = [
                    x for x in data
                    if cari_vendor.strip().casefold() in " ".join([
                        str(x.get("Nama Vendor", "")),
                        str(x.get("Kode Vendor", "")),
                        str(x.get("Alamat", ""))
                    ]).casefold()
                ] if cari_vendor.strip() else data

                if data_vendor_filter:
                    for vendor in data_vendor_filter:
                        c1, c2 = st.columns([5, 1])
                        c1.write(
                            f'**{vendor["Nama Vendor"]}** · {vendor["Kode Vendor"]}'
                        )
                        if c2.button(
                            "Detail",
                            key=f'detail_vendor_{vendor["Kode Vendor"]}'
                        ):
                            st.session_state["vendor_terpilih"] = vendor["Kode Vendor"]
                            st.rerun()
                elif data:
                    st.info("Tidak ada vendor yang cocok dengan pencarian.")
                else:
                    st.info("Belum ada data vendor.")

            with kolom_tambah_vendor:
                st.markdown("#### Tambah Vendor")
                with st.form("form_vendor"):
                    nama_baru = st.text_input("Nama Vendor Baru")
                    alamat_baru = st.text_area("Alamat Vendor")
                    simpan = st.form_submit_button("Simpan Vendor", use_container_width=True)
                if simpan:
                    ok, msg = tambah_vendor(nama_baru, alamat_baru)
                    st.success(msg) if ok else st.error(msg)
                    if ok:
                        st.rerun()

    with tab_import_customer:
        st.download_button("Download Template Import Customer", data=buat_template_customer(), file_name="template_import_customer.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        file_customer = st.file_uploader("Pilih file Excel Customer", type=["xlsx"], key="file_import_customer")
        if st.button("Proses Import Customer", key="proses_import_customer"):
            if file_customer is None: st.warning("Silakan pilih file Excel customer terlebih dahulu.")
            else:
                ok, msg, jumlah = jalankan_import_dengan_batas(proses_import_customer_vendor, file_customer, "customer")
                st.success(msg) if ok else st.error(msg)
                if ok: st.rerun()

    with tab_import_vendor:
        st.download_button("Download Template Import Vendor", data=buat_template_vendor(), file_name="template_import_vendor.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        file_vendor = st.file_uploader("Pilih file Excel Vendor", type=["xlsx"], key="file_import_vendor")
        if st.button("Proses Import Vendor", key="proses_import_vendor"):
            if file_vendor is None: st.warning("Silakan pilih file Excel vendor terlebih dahulu.")
            else:
                ok, msg, jumlah = jalankan_import_dengan_batas(proses_import_customer_vendor, file_vendor, "vendor")
                st.success(msg) if ok else st.error(msg)
                if ok: st.rerun()


# =========================================================
# 27. KATEGORI PRODUK
# =========================================================

elif halaman == "Kategori Produk":

    kategori = ambil_kategori()
    kategori_detail = st.session_state.get("kategori_detail_terpilih")

    # Halaman detail kategori ditampilkan terpisah dari tabel daftar kategori.
    if kategori_detail:
        st.button("← Kembali ke Kategori Produk", key="kembali_daftar_kategori",
                  on_click=lambda: st.session_state.pop("kategori_detail_terpilih", None))
        st.subheader("Detail Kategori")
        kategori_tersedia = next((x for x in ambil_kategori() if x == kategori_detail), None)
        if kategori_tersedia is None:
            st.warning("Kategori tidak ditemukan atau sudah dihapus.")
            st.session_state.pop("kategori_detail_terpilih", None)
        else:
            st.markdown("#### Nama Kategori")
            st.write(kategori_tersedia)
            st.markdown("#### Edit Data Kategori")
            with st.form("form_edit_kategori_detail"):
                nama_baru = st.text_input("Nama Kategori", value=kategori_tersedia)
                col_simpan, col_batal = st.columns(2)
                simpan = col_simpan.form_submit_button("Simpan Perubahan", use_container_width=True)
                batal = col_batal.form_submit_button("Cancel", use_container_width=True)
            if simpan:
                nama_final = nama_baru.strip()
                if not nama_final: st.error("Nama kategori wajib diisi.")
                elif any(x.lower() == nama_final.lower() and x != kategori_tersedia for x in ambil_kategori()):
                    st.error("Nama kategori sudah digunakan.")
                else:
                    daftar = [nama_final if x == kategori_tersedia else x for x in ambil_kategori()]
                    simpan_csv(FILE_KATEGORI, KOLOM_KATEGORI, [{"Kategori": x} for x in daftar])
                    produk = ambil_produk()
                    for produk_item in produk:
                        if produk_item["Kategori"] == kategori_tersedia: produk_item["Kategori"] = nama_final
                    simpan_produk(produk)
                    st.session_state.pop("kategori_detail_terpilih", None)
                    st.session_state["_notifikasi_kategori_update"] = "Kategori berhasil diperbarui."
                    st.rerun()
            if batal:
                st.session_state.pop("kategori_detail_terpilih", None)
                st.rerun()

            if st.button("Hapus Kategori", key="minta_hapus_kategori_detail"):
                st.session_state["confirm_hapus_kategori"] = kategori_tersedia
            if st.session_state.get("confirm_hapus_kategori") == kategori_tersedia:
                ya, tidak = konfirmasi_aksi(
                    "confirm_hapus_kategori",
                    f'Apakah Anda yakin akan menghapus kategori **{kategori_tersedia}**? '
                    "Produk dalam kategori ini akan dikosongkan kategorinya."
                )
                if ya:
                    simpan_csv(FILE_KATEGORI, KOLOM_KATEGORI,
                               [{"Kategori": x} for x in ambil_kategori()
                                if x != kategori_tersedia])
                    produk = ambil_produk()
                    for produk_item in produk:
                        if produk_item["Kategori"] == kategori_tersedia:
                            produk_item["Kategori"] = ""
                    simpan_produk(produk)
                    st.session_state.pop("confirm_hapus_kategori", None)
                    st.session_state.pop("kategori_detail_terpilih", None)
                    st.success("Kategori berhasil dihapus.")
                    st.rerun()
                if tidak:
                    st.session_state.pop("confirm_hapus_kategori", None)
                    st.info("Penghapusan dibatalkan.")

    else:
        st.subheader("Kategori Produk")
        pesan_kategori = st.session_state.pop("_notifikasi_kategori_update", None)
        if pesan_kategori: st.success(pesan_kategori)

        # Tombol tambah berada di atas tabel daftar kategori.
        if st.button("＋ Tambah Kategori", key="buka_tambah_kategori"):
            st.session_state["tampilkan_form_tambah_kategori"] = not st.session_state.get(
                "tampilkan_form_tambah_kategori", False
            )
        if st.session_state.get("tampilkan_form_tambah_kategori", False):
            with st.form("form_kategori_baru"):
                nama_kategori = st.text_input("Nama Kategori")
                simpan = st.form_submit_button("Simpan Kategori", use_container_width=True)
            if simpan:
                sukses, pesan = tambah_kategori(nama_kategori)
                st.success(pesan) if sukses else st.error(pesan)
                if sukses:
                    st.session_state["tampilkan_form_tambah_kategori"] = False
                    st.rerun()

        st.markdown("#### Daftar Kategori")
        kolom_cari, kolom_tombol_cari = st.columns([4, 1])
        with kolom_cari:
            kata_kunci_kategori = st.text_input(
                "Cari Nama Kategori", key="kata_kunci_kategori", label_visibility="collapsed",
                placeholder="Cari nama kategori..."
            )
        with kolom_tombol_cari:
            cari_kategori = st.button("Cari", key="tombol_cari_kategori", use_container_width=True)
        if cari_kategori:
            st.session_state["filter_kategori_aktif"] = kata_kunci_kategori.strip()
        filter_kategori = st.session_state.get("filter_kategori_aktif", "")
        kategori = ambil_kategori()
        hasil_kategori = [x for x in kategori if filter_kategori.lower() in x.lower()]

        st.markdown("| Nama Kategori | Aksi |\n|---|---|")
        if hasil_kategori:
            for nomor, nama in enumerate(hasil_kategori):
                kolom_nama, kolom_aksi = st.columns([4, 1])
                with kolom_nama:
                    if st.button(nama, key=f"buka_detail_kategori_{nomor}_{nama}",
                                 use_container_width=True):
                        st.session_state["kategori_detail_terpilih"] = nama
                        st.rerun()
                with kolom_aksi:
                    st.caption("Klik nama untuk detail")
        else:
            st.info("Belum ada kategori produk yang cocok dengan pencarian.")


# =========================================================
# 28. REPORT
# =========================================================

elif halaman == "Report":

    st.subheader("Report")
    daftar_report = [
        "Report Produk Masuk dan Keluar",
        "Report Mutasi Stok In Out",
        "Report Returan Barang",
        "Report Analisis Persediaan",
        "Report Riwayat Import"
    ]
    if "report_terpilih" not in st.session_state:
        st.session_state["report_terpilih"] = daftar_report[0]
    st.caption("Klik salah satu report untuk membuka rincian datanya.")
    tombol = st.columns(len(daftar_report))
    for i, nama_report in enumerate(daftar_report):
        with tombol[i]:
            if st.button(nama_report, key=f"pilih_{i}", use_container_width=True,
                         type="primary" if st.session_state["report_terpilih"] == nama_report else "secondary"):
                st.session_state["report_terpilih"] = nama_report
    st.markdown("---")
    pilihan = st.session_state["report_terpilih"]
    if pilihan == daftar_report[0]:
        data = data_report_masuk_keluar()
        kolom = ["Tanggal", "No Surat Jalan", "Jenis Mutasi", "Nama Vendor", "Nama Customer", "SKU", "Nama Barang", "Qty"]
        nama_file, sheet = "report_produk_masuk_keluar.xlsx", "Produk Masuk Keluar"
    elif pilihan == daftar_report[1]:
        data = data_report_mutasi()
        kolom = ["Tanggal", "No Surat Jalan", "Jenis Mutasi", "SKU", "Nama Barang", "Qty", "Nama Vendor", "Nama Customer", "No SJ Referensi", "Alasan Retur"]
        nama_file, sheet = "report_mutasi_stok_in_out.xlsx", "Mutasi Stok"
    elif pilihan == daftar_report[2]:
        data = data_report_retur()
        kolom = ["Tanggal", "No Surat Jalan", "Nama Customer", "SKU", "Nama Barang", "Qty Retur", "Alasan Retur", "No SJ Referensi"]
        nama_file, sheet = "report_returan_barang.xlsx", "Returan Barang"
    elif pilihan == daftar_report[3]:
        analisis, _ = analisis_persediaan()
        data = [{
            "SKU": x["SKU"], "Nama Barang": x["Nama Barang"], "Kategori": x["Kategori"],
            "Qty": x["Stok"], "Status": x["Status"],
            "Lama Produk Bertahan (Hari)": x["Lama Produk Bertahan (Hari)"]
        } for x in analisis]
        kolom = ["SKU", "Nama Barang", "Kategori", "Qty", "Status", "Lama Produk Bertahan (Hari)"]
        nama_file, sheet = "report_analisis_persediaan.xlsx", "Analisis Persediaan"
    else:
        data = baca_csv(FILE_RIWAYAT_IMPORT)
        kolom = KOLOM_RIWAYAT_IMPORT
        nama_file, sheet = "report_riwayat_import.xlsx", "Riwayat Import"
    st.markdown(f"### {pilihan}")
    if data:
        data = filter_semua_kolom(data, kolom, "report_" + str(daftar_report.index(pilihan)))
        tampilkan_tabel(data, kolom)
        tombol_export(data, nama_file, sheet)
    else:
        st.info("Belum ada data untuk report ini.")


# =========================================================
# 29. RESET DATA
# =========================================================

elif halaman == "Reset Data":

    st.subheader("Reset Seluruh Data")
    st.warning(
        "PERINGATAN: Proses ini akan menghapus seluruh isi data aplikasi, "
        "termasuk produk, mutasi stok, retur, customer, vendor, kategori, "
        "riwayat import, dan riwayat forecasting. File serta header CSV "
        "tetap dipertahankan. Tindakan ini tidak dapat dibatalkan."
    )

    with st.form("form_pin_reset_data"):
        pin_reset = st.text_input(
            "Masukkan PIN Reset",
            type="password",
            max_chars=4,
            help="PIN reset terdiri dari 4 digit."
        )
        minta_reset = st.form_submit_button(
            "Lanjut ke Konfirmasi Reset",
            type="primary",
            use_container_width=True
        )

    if minta_reset:
        if pin_reset == PIN_RESET_DATA:
            st.session_state["otorisasi_reset_data"] = True
            st.session_state["konfirmasi_reset_data"] = False
            st.success("PIN benar. Silakan konfirmasi penghapusan data.")
        else:
            st.session_state["otorisasi_reset_data"] = False
            st.session_state["konfirmasi_reset_data"] = False
            st.error("PIN salah. Data tidak diubah.")

    if st.session_state.get("otorisasi_reset_data", False):
        st.error(
            "Konfirmasi terakhir: seluruh data pada aplikasi akan dikosongkan."
        )
        setuju_reset = st.checkbox(
            "Saya memahami bahwa seluruh data akan dihapus dan tidak dapat dipulihkan.",
            key="setuju_reset_data"
        )
        kolom_reset = st.columns(2)
        with kolom_reset[0]:
            if st.button(
                "YA, RESET SELURUH DATA",
                type="primary",
                use_container_width=True,
                disabled=not setuju_reset
            ):
                try:
                    sukses, pesan = reset_seluruh_data()
                    st.session_state["otorisasi_reset_data"] = False
                    st.session_state["konfirmasi_reset_data"] = False
                    st.session_state.pop("setuju_reset_data", None)
                    st.session_state.pop("customer_terpilih", None)
                    st.session_state.pop("produk_terpilih", None)
                    st.success(pesan)
                    st.rerun()
                except Exception as e:
                    st.error(f"Reset gagal: {e}")
        with kolom_reset[1]:
            if st.button("BATALKAN", use_container_width=True):
                st.session_state["otorisasi_reset_data"] = False
                st.session_state["konfirmasi_reset_data"] = False
                st.session_state.pop("setuju_reset_data", None)
                st.info("Reset dibatalkan. Data tetap tersimpan.")


# =========================================================
# 30. FOOTER
# =========================================================

st.markdown("---")

st.markdown(
    """
    <div style="
        text-align:center;
        color:#66809a;
        font-size:10px;
        line-height:1.2;
        padding:4px 6px;
        margin:0;
    ">
        PROJECT KECERDASAN BUATAN - PT. X<br>
        KELOMPOK 5
    </div>
    """,
    unsafe_allow_html=True
)
