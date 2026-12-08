import streamlit as st
import pandas as pd
import io
import time
import re
import warnings
import msoffcrypto
import os
from datetime import datetime, date
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt
from PIL import Image

# --- 1. MENGABAIKAN WARNING EXCEL & DEPRECATION ---
warnings.filterwarnings('ignore', category=UserWarning, module='openpyxl')

# --- KAMUS JUDUL RESMI & KOLOM PER JENIS SPM ---
DAFTAR_JUDUL_SPM = {
    "PILIH JUDUL SPM": {
        "judul": "Pilih Judul SPM",
        "kolom_capaian": "Belum Pilih Judul SPM",
        "kolom_sasaran": "Belum Pilih Judul SPM",
    },
    "Lansia (Usia 60 Tahun ke Atas)": {
        "judul": "LEMBAR VERIFIKASI DATA LAYANAN PADA WARGA NEGARA USIA 60 TAHUN KE ATAS",
        "kolom_capaian": "Jumlah Warga Negara Usia 60 Tahun Atau Lebih Yang Mendapatkan Pelayanan Kesehatan Sesuai Standar",
        "kolom_sasaran": "Jumlah Sasaran Warga Negara Usia 60 Tahun Atau Lebih",
    },
    "Ibu Hamil (K4/K6)": {
        "judul": "LEMBAR VERIFIKASI DATA LAYANAN PADA IBU HAMIL",
        "kolom_capaian": "Jumlah Ibu Hamil Mendapatkan Pelayanan Kesehatan Sesuai Standar",
        "kolom_sasaran": "Jumlah Sasaran Ibu Hamil",
    },
    "Ibu Bersalin": {
        "judul": "LEMBAR VERIFIKASI DATA LAYANAN PADA IBU BERSALIN",
        "kolom_capaian": "Jumlah Ibu Bersalin Mendapatkan Pelayanan Persalinan Sesuai Standar",
        "kolom_sasaran": "Jumlah Sasaran Ibu Bersalin",
    },
    "Bayi Baru Lahir": {
        "judul": "LEMBAR VERIFIKASI DATA LAYANAN PADA BAYI BARU LAHIR",
        "kolom_capaian": "Jumlah Bayi Baru Lahir Mendapatkan Pelayanan Kesehatan Sesuai Standar",
        "kolom_sasaran": "Jumlah Sasaran Bayi Baru Lahir",
    },
    "Balita": {
        "judul": "LEMBAR VERIFIKASI DATA LAYANAN PADA BALITA",
        "kolom_capaian": "Jumlah Balita Mendapatkan Pelayanan Kesehatan Sesuai Standar",
        "kolom_sasaran": "Jumlah Sasaran Balita",
    },
    "Usia Pendidikan Dasar": {
        "judul": "LEMBAR VERIFIKASI DATA LAYANAN PADA ANAK PADA USIA PENDIDIKAN DASAR",
        "kolom_capaian": "Jumlah Anak Usia Pendidikan Dasar Mendapatkan Pelayanan Kesehatan Sesuai Standar",
        "kolom_sasaran": "Jumlah Sasaran Anak Usia Pendidikan Dasar",
    },
    "Usia Produktif (15-59 Tahun)": {
        "judul": "LEMBAR VERIFIKASI DATA LAYANAN PADA WARGA NEGARA USIA 15–59 TAHUN",
        "kolom_capaian": "Jumlah Warga Negara Usia 15–59 Tahun Mendapatkan Pelayanan Kesehatan Sesuai Standar",
        "kolom_sasaran": "Jumlah Sasaran Warga Negara Usia 15–59 Tahun",
    },
    "Hipertensi": {
        "judul": "LEMBAR VERIFIKASI DATA LAYANAN PADA PENDERITA HIPERTENSI",
        "kolom_capaian": "Jumlah Penderita Hipertensi Mendapatkan Pelayanan Kesehatan Sesuai Standar",
        "kolom_sasaran": "Jumlah Estimasi Penderita Hipertensi",
    },
    "Diabetes Melitus (DM)": {
        "judul": "LEMBAR VERIFIKASI DATA LAYANAN PADA PENDERITA DIABETES MELITUS",
        "kolom_capaian": "Jumlah Penderita Diabetes Melitus Mendapatkan Pelayanan Kesehatan Sesuai Standar",
        "kolom_sasaran": "Jumlah Estimasi Penderita Diabetes Melitus",
    },
    "ODGJ Berat": {
        "judul": "LEMBAR VERIFIKASI DATA LAYANAN PADA ORANG DENGAN GANGGUAN JIWA (ODGJ) BERAT",
        "kolom_capaian": "Jumlah ODGJ Berat Mendapatkan Pelayanan Kesehatan Jiwa Sesuai Standar",
        "kolom_sasaran": "Jumlah Sasaran ODGJ Berat",
    },
    "Terduga Tuberkulosis (TBC)": {
        "judul": "LEMBAR VERIFIKASI DATA LAYANAN PADA ORANG TERDUGA TUBERKULOSIS",
        "kolom_capaian": "Jumlah Orang Terduga TBC Mendapatkan Pelayanan Kesehatan Sesuai Standar",
        "kolom_sasaran": "Jumlah Sasaran Orang Terduga TBC",
    },
    "Risiko Terinfeksi HIV": {
        "judul": "LEMBAR VERIFIKASI DATA LAYANAN PADA ORANG DENGAN RISIKO TERINFEKSI HIV",
        "kolom_capaian": "Jumlah Orang Berisiko Terinfeksi HIV Mendapatkan Pelayanan Kesehatan Sesuai Standar",
        "kolom_sasaran": "Jumlah Sasaran Orang Berisiko Terinfeksi HIV",
    },
}
DATA_PEJABAT_KANAN = {
    "Pilih Bidang / Puskesmas...": {
        "jabatan": "KEPALA BIDANG / KEPALA UPTD PUSKESMAS (ISI)\nDINAS KESEHATAN KOTA CIMAHI",
        "nama": "",
        "pangkat": "",
        "nip": "",
    },
    "Bidang Kesehatan Masyarakat": {
        "jabatan": "KEPALA BIDANG KESEHATAN MASYARAKAT\nDINAS KESEHATAN KOTA CIMAHI",
        "nama": "",
        "pangkat": "",
        "nip": "",
    },
    "Bidang Pencegahan & Pengendalian Penyakit": {
        "jabatan": "KEPALA BIDANG P2P\nDINAS KESEHATAN KOTA CIMAHI",
        "nama": "",
        "pangkat": "",
        "nip": "",
    },
    "Bidang Pelayanan & Sumber Daya Kesehatan": {
        "jabatan": "KEPALA BIDANG YANSDK\nDINAS KESEHATAN KOTA CIMAHI",
        "nama": "",
        "pangkat": "",
        "nip": "",
    },
    "UPTD Puskesmas Cimahi Selatan": {
        "jabatan": "KEPALA UPTD PUSKESMAS CIMAHI SELATAN\nDINAS KESEHATAN KOTA CIMAHI",
        "nama": "",
        "pangkat": "",
        "nip": "",
    },
    "UPTD Puskesmas Melong Asih": {
        "jabatan": "KEPALA UPTD PUSKESMAS MELONG ASIH\nDINAS KESEHATAN KOTA CIMAHI",
        "nama": "",
        "pangkat": "",
        "nip": "",
    },
    "UPTD Puskesmas Cibeureum": {
        "jabatan": "KEPALA UPTD PUSKESMAS CIBEUREUM\nDINAS KESEHATAN KOTA CIMAHI",
        "nama": "",
        "pangkat": "",
        "nip": "",
    },
    "UPTD Puskesmas Cibeber": {
        "jabatan": "KEPALA UPTD PUSKESMAS CIBEBER\nDINAS KESEHATAN KOTA CIMAHI",
        "nama": "",
        "pangkat": "",
        "nip": "",
    },
    "UPTD Puskesmas Leuwigajah": {
        "jabatan": "KEPALA UPTD PUSKESMAS LEUWIGAJAH\nDINAS KESEHATAN KOTA CIMAHI",
        "nama": "",
        "pangkat": "",
        "nip": "",
    },
    "UPTD Puskesmas Melong Tengah": {
        "jabatan": "KEPALA UPTD PUSKESMAS MELONG TENGAH\nDINAS KESEHATAN KOTA CIMAHI",
        "nama": "",
        "pangkat": "",
        "nip": "",
    },
    "UPTD Puskesmas Cimahi Tengah": {
        "jabatan": "KEPALA UPTD PUSKESMAS CIMAHI TENGAH\nDINAS KESEHATAN KOTA CIMAHI",
        "nama": "",
        "pangkat": "",
        "nip": "",
    },
    "UPTD Puskesmas Cigugur Tengah": {
        "jabatan": "KEPALA UPTD PUSKESMAS CIGUGUR TENGAH\nDINAS KESEHATAN KOTA CIMAHI",
        "nama": "",
        "pangkat": "",
        "nip": "",
    },
    "UPTD Puskesmas Padasuka": {
        "jabatan": "KEPALA UPTD PUSKESMAS PADASUKA\nDINAS KESEHATAN KOTA CIMAHI",
        "nama": "",
        "pangkat": "",
        "nip": "",
    },
    "UPTD Puskesmas Cimahi Utara": {
        "jabatan": "KEPALA UPTD PUSKESMAS CIMAHI UTARA\nDINAS KESEHATAN KOTA CIMAHI",
        "nama": "",
        "pangkat": "",
        "nip": "",
    },
    "UPTD Puskesmas Cipageran": {
        "jabatan": "KEPALA UPTD PUSKESMAS CIPAGERAN\nDINAS KESEHATAN KOTA CIMAHI",
        "nama": "",
        "pangkat": "",
        "nip": "",
    },
    "UPTD Puskesmas Citeureup": {
        "jabatan": "KEPALA UPTD PUSKESMAS CITEUREUP\nDINAS KESEHATAN KOTA CIMAHI",
        "nama": "",
        "pangkat": "",
        "nip": "",
    },
    "UPTD Puskesmas Pasirkaliki": {
        "jabatan": "KEPALA UPTD PUSKESMAS PASIRKALIKI\nDINAS KESEHATAN KOTA CIMAHI",
        "nama": "",
        "pangkat": "",
        "nip": "",
    },
}


PILIHAN_TRIWULAN_2026 = [
    "PILIH TRIWULAN",
    "TRIWULAN I TAHUN 2026 DI KOTA CIMAHI",
    "TRIWULAN II TAHUN 2026 DI KOTA CIMAHI",
    "TRIWULAN III TAHUN 2026 DI KOTA CIMAHI",
    "TRIWULAN IV TAHUN 2026 DI KOTA CIMAHI",
]
BULAN_ID = [
    "", "Januari", "Februari", "Maret", "April", "Mei", "Juni",
    "Juli", "Agustus", "September", "Oktober", "November", "Desember"
]

def _resolve_asset_path(file_path: str | None, keyword_fallback: str | None = None) -> str | None:
    """Mencari file aset secara aman (path absolut, relatif terhadap file app.py, atau fallback di folder image)."""
    base_dir = os.path.dirname(os.path.abspath(__file__))
    kandidat = []
    if file_path:
        kandidat.append(file_path)
        if not os.path.isabs(file_path):
            kandidat.append(os.path.join(base_dir, file_path))

    image_dir = os.path.join(base_dir, "image")
    if keyword_fallback and os.path.isdir(image_dir):
        for fname in sorted(os.listdir(image_dir)):
            if keyword_fallback.lower() in fname.lower() and fname.lower().endswith((".png", ".jpg", ".jpeg")):
                kandidat.append(os.path.join(image_dir, fname))

    for p in kandidat:
        if p and os.path.isfile(p):
            return os.path.abspath(p)
    return None


def _siapkan_gambar_ttd_stream(uploaded_ttd, ttd_gambar_path: str | None = None) -> io.BytesIO | str | None:
    """Mengembalikan stream/path gambar TTD dari file yang diunggah atau fallback file lokal."""
    if uploaded_ttd is not None:
        raw_bytes = uploaded_ttd.getvalue()
        if raw_bytes:
            img_stream = io.BytesIO(raw_bytes)
            with Image.open(img_stream):
                pass
            img_stream.seek(0)
            return img_stream
    if ttd_gambar_path:
        return _resolve_asset_path(ttd_gambar_path, keyword_fallback="ttd")
    return None


def _normalisasi_label_wilayah(val: str) -> str:
    """Merapikan spasi dan menyamakan kapitalisasi agar 'karang mekar' == 'Karang Mekar'."""
    teks = re.sub(r"\s+", " ", str(val or "").strip())
    if not teks:
        return "-"
    return teks.title()


# --- FUNGSI EXPORT WORD A4 (TERVALIDASI [LOLOS + LUAR WILAYAH] + KOP + TTD PJ & KABID) ---
def buat_dokumen_spm_a4(
    df_lolos,
    jenis_spm: str,
    periode_teks: str,
    target_sasaran: int,
    df_luar_wilayah=None,
    tempat_tanggal_ttd: str = "Pilih tempat dan tanggal",
    jabatan_pj: str = "PENANGGUNG JAWAB PROGRAM\nDINAS KESEHATAN KOTA CIMAHI",
    nama_pj: str = "",
    pangkat_pj: str = "",
    nip_pj: str = "",
    uploaded_ttd_pj=None,
    pakai_gambar_ttd_pj: bool = False,
    jabatan_kabid: str = "KEPALA BIDANG (ISI)\nDINAS KESEHATAN KOTA CIMAHI",
    nama_kabid: str = "",
    pangkat_kabid: str = "",
    nip_kabid: str = "",
    uploaded_ttd_kabid=None,
    pakai_gambar_ttd_kabid: bool = False,
    kop_surat_path: str = "image/kop_surat_dinkes.png",
    ttd_gambar_path: str = "image/ttd_kabid.png",
    kolom_wilayah: str | None = None,
) -> bytes:
    """
    Menghasilkan file Word (.docx) ukuran A4 Portrait dari data tervalidasi
    (gabungan df_lolos + df_luar_wilayah), dengan blok tanda tangan PJ di kiri & Kabid di kanan.
    """
    info_spm = DAFTAR_JUDUL_SPM.get(
        jenis_spm,
        {
            "judul": jenis_spm.upper(),
            "kolom_capaian": "Jumlah Mendapatkan Pelayanan Kesehatan Sesuai Standar",
            "kolom_sasaran": "Jumlah Sasaran",
        },
    )

    daftar_df = []
    if df_lolos is not None and not df_lolos.empty:
        daftar_df.append(df_lolos)
    if df_luar_wilayah is not None and not df_luar_wilayah.empty:
        daftar_df.append(df_luar_wilayah)
    df_tervalidasi = pd.concat(daftar_df, ignore_index=True) if daftar_df else pd.DataFrame()

    doc = Document()

    # 1. Pengaturan Halaman A4 Portrait (210 mm x 297 mm)
    section = doc.sections[0]
    section.page_width = Inches(8.27)
    section.page_height = Inches(11.69)
    section.top_margin = Inches(0.55)
    section.bottom_margin = Inches(0.75)
    section.left_margin = Inches(0.65)
    section.right_margin = Inches(0.65)
    section.header_distance = Inches(0.25)

    lebar_konten_in = 8.27 - 0.65 - 0.65

    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Arial"
    normal_style.font.size = Pt(12)

    # 2. Kop Surat Resmi Berbasis Gambar di Header
    resolved_kop = _resolve_asset_path(kop_surat_path, keyword_fallback="kop")
    if resolved_kop:
        with Image.open(resolved_kop):
            pass
        header = section.header
        header.is_linked_to_previous = False
        hp = header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        hp.paragraph_format.space_before = Pt(0)
        hp.paragraph_format.space_after = Pt(4)
        hp.add_run().add_picture(resolved_kop, width=Inches(lebar_konten_in))

    # 3. Judul Dinamis Sesuai Jenis SPM & Periode Triwulan
    p_judul = doc.add_paragraph()
    p_judul.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_judul.paragraph_format.space_before = Pt(6)
    p_judul.paragraph_format.space_after = Pt(8)

    r_judul = p_judul.add_run(f"{info_spm['judul']}\n")
    r_judul.bold = True
    r_judul.font.size = Pt(14)

    r_periode = p_judul.add_run(periode_teks.strip().upper())
    r_periode.bold = True
    r_periode.font.size = Pt(12)

    # 4. Susun Tabel Rekap Data Tervalidasi (Lolos + Luar Wilayah)
    total_tervalidasi = len(df_tervalidasi)
    persen_total = round((total_tervalidasi / target_sasaran) * 100, 2) if target_sasaran > 0 else 0.0

    headers = [
        "No",
        "Kecamatan / Kelurahan / Puskesmas",
        info_spm["kolom_capaian"],
        info_spm["kolom_sasaran"],
        "Capaian (%)",
        "Ket",
    ]
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"

    for idx, h_text in enumerate(headers):
        p = table.rows[0].cells[idx].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(h_text)
        r.bold = True
        r.font.size = Pt(10)

    if kolom_wilayah and kolom_wilayah in df_tervalidasi.columns and not df_tervalidasi.empty:
        df_wil = df_tervalidasi[[kolom_wilayah]].copy()
        df_wil["_key_wilayah"] = (
            df_wil[kolom_wilayah]
            .astype(str)
            .apply(lambda s: re.sub(r"\s+", " ", s.strip()).casefold())
        )
        df_wil["_label_wilayah"] = (
            df_wil[kolom_wilayah]
            .astype(str)
            .apply(_normalisasi_label_wilayah)
        )
        rekap = (
            df_wil.groupby("_key_wilayah", as_index=False)
            .agg(
                label_wilayah=("_label_wilayah", "first"),
                jumlah_tervalidasi=("_key_wilayah", "count"),
            )
        )
        for idx, row in rekap.iterrows():
            cells = table.add_row().cells
            vals = [
                str(idx + 1),
                str(row["label_wilayah"]),
                f"{int(row['jumlah_tervalidasi']):,}".replace(",", "."),
                "-",
                "-",
                "Terverifikasi",
            ]
            for c_i, val in enumerate(vals):
                p = cells[c_i].paragraphs[0]
                p.alignment = (
                    WD_ALIGN_PARAGRAPH.CENTER if c_i in (0, 4, 5)
                    else WD_ALIGN_PARAGRAPH.RIGHT if c_i in (2, 3)
                    else WD_ALIGN_PARAGRAPH.LEFT
                )
                r = p.add_run(val)
                r.font.size = Pt(11)

    s_cells = table.add_row().cells
    s_vals = [
        "",
        "KOTA CIMAHI",
        f"{total_tervalidasi:,}".replace(",", "."),
        f"{int(target_sasaran):,}".replace(",", "."),
        f"{persen_total:.2f}".replace(".", ","),
        "Tervalidasi",
    ]
    for c_i, val in enumerate(s_vals):
        p = s_cells[c_i].paragraphs[0]
        p.alignment = (
            WD_ALIGN_PARAGRAPH.RIGHT if c_i in (2, 3)
            else WD_ALIGN_PARAGRAPH.CENTER if c_i in (4, 5)
            else WD_ALIGN_PARAGRAPH.LEFT
        )
        r = p.add_run(val)
        r.bold = True
        r.font.size = Pt(11)

    p_meta = doc.add_paragraph()
    p_meta.paragraph_format.space_before = Pt(4)
    p_meta.paragraph_format.space_after = Pt(6)
    r_meta = p_meta.add_run(
        f"Sumber: Data BNBA Tervalidasi (Lolos + Luar Wilayah) Sistem KURASI | Dicetak pada: {datetime.now().strftime('%d/%m/%Y %H:%M')} WIB"
    )
    r_meta.italic = True
    r_meta.font.size = Pt(10)

    # 5. Blok Tanda Tangan: Penanggung Jawab Program (Kiri) & Kepala Bidang (Kanan)
    ttd_table = doc.add_table(rows=1, cols=2)
    ttd_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    ttd_table.autofit = False

    left_w = Inches(lebar_konten_in * 0.50)
    right_w = Inches(lebar_konten_in * 0.50)
    ttd_table.columns[0].width = left_w
    ttd_table.columns[1].width = right_w
    ttd_table.rows[0].cells[0].width = left_w
    ttd_table.rows[0].cells[1].width = right_w

    def _isi_kolom_ttd(cell, baris_pembuka: str, jabatan_teks: str, nama_teks: str, pangkat_teks: str, nip_teks: str, sumber_img):
        p_top = cell.paragraphs[0]
        p_top.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_top.paragraph_format.space_before = Pt(0)
        p_top.paragraph_format.space_after = Pt(2)

        if baris_pembuka:
            p_top.add_run(f"{baris_pembuka}\n").font.size = Pt(12)
        else:
            p_top.add_run("\n").font.size = Pt(12)

        for baris_jab in jabatan_teks.splitlines():
            r_jab = p_top.add_run(f"{baris_jab}\n")
            r_jab.bold = True
            r_jab.font.size = Pt(12)

        if sumber_img:
            p_img = cell.add_paragraph()
            p_img.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p_img.paragraph_format.space_before = Pt(2)
            p_img.paragraph_format.space_after = Pt(2)
            p_img.add_run().add_picture(sumber_img, width=Inches(1.5))
        else:
            p_spasi = cell.add_paragraph()
            p_spasi.paragraph_format.space_before = Pt(22)
            p_spasi.paragraph_format.space_after = Pt(22)

        p_bawah = cell.add_paragraph()
        p_bawah.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_bawah.paragraph_format.space_before = Pt(0)
        p_bawah.paragraph_format.space_after = Pt(0)

        tampil_nama = nama_teks.strip() if nama_teks and nama_teks.strip() else "__________________________"
        r_nama = p_bawah.add_run(f"{tampil_nama}\n")
        r_nama.bold = True
        r_nama.underline = True
        r_nama.font.size = Pt(12)

        if pangkat_teks and pangkat_teks.strip():
            p_bawah.add_run(f"{pangkat_teks.strip()}\n").font.size = Pt(12)
        tampil_nip = nip_teks.strip() if nip_teks and nip_teks.strip() else "__________________________"
        p_bawah.add_run(f"NIP. {tampil_nip}").font.size = Pt(12)

    sumber_ttd_pj = _siapkan_gambar_ttd_stream(uploaded_ttd_pj, None) if pakai_gambar_ttd_pj else None
    sumber_ttd_kabid = _siapkan_gambar_ttd_stream(uploaded_ttd_kabid, ttd_gambar_path) if pakai_gambar_ttd_kabid else None

    _isi_kolom_ttd(
        cell=ttd_table.rows[0].cells[0],
        baris_pembuka="",
        jabatan_teks=jabatan_pj,
        nama_teks=nama_pj,
        pangkat_teks=pangkat_pj,
        nip_teks=nip_pj,
        sumber_img=sumber_ttd_pj,
    )
    _isi_kolom_ttd(
        cell=ttd_table.rows[0].cells[1],
        baris_pembuka=tempat_tanggal_ttd,
        jabatan_teks=jabatan_kabid,
        nama_teks=nama_kabid,
        pangkat_teks=pangkat_kabid,
        nip_teks=nip_kabid,
        sumber_img=sumber_ttd_kabid,
    )

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()


# --- FUNGSI GABUNG 4 SHEET JADI 1 FILE EXCEL TERPROTEKSI ---
def to_excel_password(df_lolos, df_luar, df_anomali, df_ganda, nama_file_output):
    password_rahasia = "AnaMempesona"

    polos_buffer = io.BytesIO()
    with pd.ExcelWriter(polos_buffer, engine='xlsxwriter') as writer:
        df_lolos.to_excel(writer, sheet_name='1_LOLOS_CIMAHI', index=False)
        df_luar.to_excel(writer, sheet_name='2_LUAR_WILAYAH', index=False)
        df_anomali.to_excel(writer, sheet_name='3_ANOMALI_REVISI', index=False)
        df_ganda.to_excel(writer, sheet_name='4_GANDA_DUPLIKAT', index=False)
    polos_buffer.seek(0)

    terkunci_buffer = io.BytesIO()
    try:
        office_file = msoffcrypto.OfficeFile(polos_buffer)
        office_file.encrypt(password_rahasia, terkunci_buffer)
        terkunci_buffer.seek(0)
        return terkunci_buffer.getvalue()
    except Exception as e:
        st.error(f"Gagal mengunci file: {e}")
        return None


# 2. KONFIGURASI HALAMAN
st.set_page_config(
    page_title="KURASI",
    page_icon="image/kurasi-icon.png",
    layout="wide"
)


# --- FUNGSI LOGIN ---
def login():
    st.markdown("""
        <style>
        [data-testid="stHorizontalBlock"] {
            align-items: center;
            padding-top: 0rem;
        }
        .login-box {
            padding: 2.5rem;
            border-radius: 15px;
            background-color: #f8f9fa;
            border: 1px solid #e6e9ef;
            box-shadow: 0 4px 10px rgba(0,0,0,0.05);
        }
        .desc-container {
            background-color: #ffffff; 
            padding: 25px; 
            border-radius: 10px; 
            border-left: 5px solid #2e7d32;
        }
        </style>
    """, unsafe_allow_html=True)

    col_left, col_spacer, col_right = st.columns([1.5, 0.2, 1.5])

    with col_left:
        try:
            st.image("image/data.png", width='stretch')
        except:
            st.markdown("<h1 style='color: #2e7d32;'>🛡️ KURASI</h1>", unsafe_allow_html=True)

    with col_right:
        st.markdown("""
            <style>
            .desc-container {
                border-left: 3px solid #2e7d32;
                padding-left: 10px;
                margin-top: -100px;
                margin-bottom: 25px;
            }
            .desc-text {
                font-size: 16px; 
                color: #333333; 
                line-height: 1.5; 
                margin: 0;
                text-align: justify;
            }
            </style>
            
            <div class="desc-container">
                <p class="desc-text">
                    <strong>KURASI (Smart Accuracy System)</strong> adalah platform cerdas yang dirancang untuk mengoptimalkan pengelolaan data 
                    <strong>SPM</strong> melalui proses penyaringan otomatis. Sistem ini secara efektif mengeliminasi 
                    data ganda (duplikat) dan memastikan akurasi informasi secara 
                    <span style="color: #2e7d32; font-weight: bold;">instan, transparan, dan akuntabel</span>.
                </p>
            </div>
        """, unsafe_allow_html=True)
        st.subheader("🔐 Login")

        try:
            users = st.secrets["users"]
        except:
            st.error("Konfigurasi Rahasia tidak ditemukan.")
            return

        username = st.text_input("Username", key="login_user")
        password = st.text_input("Password", type="password", key="login_pass")
        btn_login = st.button("Masuk", width='stretch', key="login_btn")

        if btn_login:
            if username in users:
                if users[username] == password:
                    st.session_state["logged_in"] = True
                    st.session_state["user_role"] = username.upper()
                    st.success("Login Berhasil!")
                    st.rerun()
                else:
                    st.error("❌ Kata Sandi Salah.")
            else:
                st.error(f"⚠️ '{username}' tidak terdaftar.")


# Inisialisasi Session State
if "logged_in" not in st.session_state:
    st.session_state["logged_in"] = False
if "user_role" not in st.session_state:
    st.session_state["user_role"] = ""

if not st.session_state["logged_in"]:
    login()

else:
    # --- SIDEBAR ---
    with st.sidebar:
        try:
            st.image("image/kurasi-icon.png", width=200)
        except:
            pass
        st.title("👤 Profil Pengguna")
        st.info(f"**{st.session_state['user_role']}**")
        st.write("---")

        if st.button("🚪 Keluar"):
            for key in list(st.session_state.keys()):
                del st.session_state[key]
            st.rerun()

    # --- HEADER ---
    col_logo, col_text = st.columns([1, 8])
    with col_logo:
        try:
            st.image("image/kurasi.png", width=300)
        except:
            st.error("File logo tidak ditemukan")

    with st.expander("📢 BACA PANDUAN FORMAT EXCEL (PENTING)"):
        st.write("""
1. **Struktur Header**: Judul kolom (NIK, Nama, dll) wajib berada di **Baris Pertama**.
2. **Kolom Identitas**: Wajib memiliki satu kolom dengan nama **'NIK'**.
3. **Scrubbing NIK**: Sistem hanya membersihkan kolom NIK.
4. **Kriteria Lolos**: NIK berjumlah **16 digit** angka, diawali **3277**, dan **tidak ganda**.
        """)

        st.markdown("---")
        st.write("💡 **Belum punya formatnya?** Unduh template di bawah ini sebagai acuan:")

        df_template = pd.DataFrame({
            'No': [1, 2],
            'NIK': ["3277010101010001", "3277010101010002"],
            'Nama Lengkap': ["Nama Contoh A", "Nama Contoh B"],
            'Tanggal Layanan': ["2025-12-31", "2025-12-30"],
            'Alamat': ["Jl. Contoh No. 123", "Jl. Sampel No. 456"]
        })

        output_template = io.BytesIO()
        with pd.ExcelWriter(output_template, engine='openpyxl') as writer:
            df_template.to_excel(writer, index=False, sheet_name='Template_KURASI')

        processed_data = output_template.getvalue()

        st.download_button(
            label="Unduh Template Contoh Excel",
            data=processed_data,
            file_name="TEMPLATE_CONTOH_KURASI.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width='stretch'
        )

    st.write("---")

    # --- INPUT TARGET ---
    target_spm = st.number_input("🎯 Masukkan Target Sasaran (Jiwa)", min_value=1, value=100, step=1)

    uploaded_file = st.file_uploader("Pilih File Excel BNBA Indikator SPM", type=["xlsx"])

    if uploaded_file:
        start_time = time.time()

        with st.spinner('⏳ Sedang memvalidasi dan memilah data...'):
            try:
                df_original = pd.read_excel(uploaded_file, dtype=str, na_filter=False)

                for col_name in df_original.columns:
                    if 'NIK' not in col_name.upper():
                        mask_tgl = df_original[col_name].str.contains(r'^\d{4}-\d{2}-\d{2}', na=False)
                        if mask_tgl.any():
                            try:
                                df_original.loc[mask_tgl, col_name] = pd.to_datetime(
                                    df_original.loc[mask_tgl, col_name], errors='coerce'
                                ).dt.strftime('%d/%m/%Y')
                            except:
                                pass
            except Exception as e:
                st.error(f"Gagal membaca file: {e}")
                st.stop()

            nik_col = [c for c in df_original.columns if 'NIK' in str(c).upper()]

            if nik_col:
                col = nik_col[0]

                def mask_nik(val):
                    clean = str(val).strip()
                    if len(clean) >= 12:
                        return clean[:4] + "********" + clean[-4:]
                    elif len(clean) > 0:
                        return clean[:2] + "********"

                def scrubbing_nik(val):
                    if val is None:
                        return ""
                    val = str(val).strip()
                    if 'E+' in val.upper():
                        return val
                    return re.sub(r'\D', '', val)

                nik_shadow = df_original[col].apply(scrubbing_nik)

                mask_16_digit = nik_shadow.str.len() == 16
                mask_ganda = nik_shadow.duplicated(keep='first')
                mask_wilayah_3277 = nik_shadow.str.startswith('3277')

                df_lolos = df_original[mask_16_digit & ~mask_ganda & mask_wilayah_3277].copy()
                df_luar_wilayah = df_original[mask_16_digit & ~mask_ganda & ~mask_wilayah_3277].copy()
                df_anomali = df_original[~mask_16_digit].copy()
                df_ganda = df_original[mask_16_digit & mask_ganda].copy()

                if not df_anomali.empty:
                    def tentukan_keterangan(val_asli):
                        val_str = str(val_asli).upper()
                        if 'E+' in val_str:
                            return "SCIENTIFIC FORMAT - Ubah kolom NIK menjadi 'TEXT' di Excel!"
                        clean_val = scrubbing_nik(val_asli)
                        pjg = len(clean_val)
                        if pjg == 0:
                            return "NIK Kosong"
                        elif pjg < 16:
                            return f"NIK Kurang ({pjg} Digit)"
                        elif pjg > 16:
                            return f"NIK Berlebih ({pjg} Digit)"
                        else:
                            return "Karakter Ilegal (Cek spasi/titik)"

                    df_anomali['KETERANGAN_SISTEM'] = df_anomali[col].apply(tentukan_keterangan)

                if not df_ganda.empty:
                    df_ganda['KETERANGAN_SISTEM'] = "👯 Data Ganda (NIK Duplikat)"

                def ksh_nomor(df_input):
                    if df_input is not None and not df_input.empty:
                        if 'No' in df_input.columns:
                            df_input = df_input.drop(columns=['No'])
                        df_input.insert(0, 'No', range(1, len(df_input) + 1))
                    return df_input

                df_lolos = ksh_nomor(df_lolos)
                df_luar_wilayah = ksh_nomor(df_luar_wilayah)
                df_anomali = ksh_nomor(df_anomali)
                df_ganda = ksh_nomor(df_ganda)

                # 6. DASHBOARD METRIK
                duration = round(time.time() - start_time, 2)
                st.success(f"💡 Verifikasi Selesai dalam {duration} detik.")

                persen_capaian = round((len(df_lolos) / target_spm) * 100, 2)

                m1, m2, m3, m4, m5 = st.columns(5)
                m1.metric("Data Masuk", f"{len(df_original)} Jiwa")
                m2.metric("Lolos (3277 Kota Cimahi)", f"{len(df_lolos)} Jiwa", f"{persen_capaian}% dari target")
                m3.metric("Luar Wilayah (Domisili)", f"{len(df_luar_wilayah)} Jiwa", delta="Bukan 3277", delta_color="normal")
                m4.metric("Anomali", f"{len(df_anomali)} Jiwa", delta="Perlu Revisi", delta_color="inverse")
                m5.metric("Ganda", f"{len(df_ganda)} Jiwa", delta="Disisihkan", delta_color="inverse")

                # 7. TAB PRATINJAU
                st.write("---")
                t1, t2, t3, t4 = st.tabs(["✅ Lolos (3277 Kota Cimahi)", "📍 Luar Wilayah (Domisili)", "⚠️ Anomali", "🔁 Ganda"])

                with t1:
                    if not df_lolos.empty:
                        df_display_lolos = df_lolos.copy()
                        df_display_lolos[col] = df_display_lolos[col].apply(mask_nik)
                        st.dataframe(df_display_lolos, width='stretch')
                    else:
                        st.info("Tidak ada data lolos.")
                with t2:
                    if not df_luar_wilayah.empty:
                        df_display_luar = df_luar_wilayah.copy()
                        df_display_luar[col] = df_display_luar[col].apply(mask_nik)
                        st.dataframe(df_display_luar, width='stretch')
                    else:
                        st.info("Tidak ada data luar wilayah.")
                with t3:
                    if not df_anomali.empty:
                        df_display_anomali = df_anomali.copy()
                        df_display_anomali[col] = df_display_anomali[col].apply(mask_nik)
                        st.dataframe(df_display_anomali, width='stretch')
                    else:
                        st.info("Tidak ada data anomali.")
                with t4:
                    if not df_ganda.empty:
                        df_display_ganda = df_ganda.copy()
                        df_display_ganda[col] = df_display_ganda[col].apply(mask_nik)
                        st.dataframe(df_display_ganda, width='stretch')
                    else:
                        st.info("Tidak ada data ganda.")

                # --- 8. TOMBOL UNDUH TERPADU (1 FILE SEMUA SHEET) ---
                st.write("---")
                st.subheader("Unduh Hasil Kurasi")

                role_user = st.session_state.get("user_role", "USER")
                st.info(f"**Sistem Keamanan**: File diolah oleh **{role_user}** dan diproteksi password.")

                if st.button("🔐Proteksi Excel BNBA"):
                    with st.spinner("Sedang mengunci file..."):
                        nama_file_final = f"LAPORAN_KURASI_{role_user}_{uploaded_file.name}"
                        data_siap = to_excel_password(
                            df_lolos,
                            df_luar_wilayah,
                            df_anomali,
                            df_ganda,
                            nama_file_final
                        )

                        if data_siap:
                            st.success("✅ Berhasil! File gabungan sudah terproteksi.")
                            st.download_button(
                                label="Download Laporan BNBA (.xlsx)",
                                data=data_siap,
                                file_name=nama_file_final,
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                            )

    
                # --- 9. EXPORT DOKUMEN WORD A4 (TERVALIDASI [LOLOS + LUAR WILAYAH] + KOP + BLOK TTD KOSONG) ---
                st.write("---")
                st.subheader("LEMBAR VERIFIKASI DATA SPM")

                total_tervalidasi_ui = len(df_lolos) + len(df_luar_wilayah)
                if total_tervalidasi_ui == 0:
                    st.warning("Belum ada data tervalidasi (Lolos atau Luar Wilayah) untuk dicetak ke dokumen Word.")
                else:
                    if not _resolve_asset_path("image/kop_surat_dinkes.png", keyword_fallback="kop"):
                        st.caption(
                            "⚠️ File kop surat belum terdeteksi di `image/kop_surat_dinkes.png`. "
                            "Simpan gambar kop surat ke `image/kop_surat_dinkes.png` agar muncul di header Word."
                        )

                    kolom_gabungan = list(df_lolos.columns) + [
                        c for c in df_luar_wilayah.columns if c not in df_lolos.columns
                    ]
                    kolom_puskesmas = next(
                        (c for c in kolom_gabungan if "PUSKESMAS" in str(c).upper()),
                        None,
                    )
                    kolom_kelurahan = next(
                        (c for c in kolom_gabungan if "KELURAHAN" in str(c).upper()),
                        None,
                    )

                    opsi_wilayah = [
                        c for c in [kolom_puskesmas, kolom_kelurahan] if c is not None
                    ]
                    if not opsi_wilayah:
                        opsi_wilayah = [
                            c for c in kolom_gabungan
                            if str(c).upper() not in ("NO", "NIK", "KETERANGAN_SISTEM")
                        ]

                    col_spm1, col_spm2 = st.columns(2)
                    with col_spm1:
                        pilihan_spm = st.selectbox(
                            "Pilih Jenis Indikator SPM (Judul Dokumen)",
                            options=list(DAFTAR_JUDUL_SPM.keys()),
                            key="pilih_jenis_spm_word",
                        )
                        periode_laporan = st.selectbox(
                            "Periode Laporan",
                            options=PILIHAN_TRIWULAN_2026,
                            key="periode_spm_word",
                        )
                        pilihan_wilayah = st.selectbox(
                            "Kelompokkan Rekap Berdasarkan Kolom Wilayah",
                            options=opsi_wilayah if opsi_wilayah else ["Tidak Ada Kolom Wilayah"],
                            key="pilih_wilayah_word",
                        )

                    with col_spm2:
                        tempat_ttd = st.text_input(
                            "Tempat Pengesahan",
                            value="Kota Cimahi",
                            key="tempat_ttd_word",
                        )
                        tgl_ttd = st.date_input(
                            "Tanggal Pengesahan",
                            value=date.today(),
                            key="tgl_ttd_word",
                        )
                        tempat_tgl_ttd = (
                            f"{tempat_ttd.strip()}, {tgl_ttd.day} {BULAN_ID[tgl_ttd.month]} {tgl_ttd.year}"
                        )

                    st.markdown("#### Data Penandatangan Dokumen")
                    col_ttd_kiri, col_ttd_kanan = st.columns(2)

                    # KOLOM KIRI: PENANGGUNG JAWAB PROGRAM
                    with col_ttd_kiri:
                        col_pihak1_lbl, col_pihak1_sp = st.columns([1.1, 1])
                        with col_pihak1_lbl:
                            st.markdown(
                                "<div style='min-height: 38px; display: flex; align-items: center;'>"
                                "<strong>Pihak Pertama</strong></div>",
                                unsafe_allow_html=True,
                            )
                        # with col_pihak1_sp:
                        #     st.selectbox(
                        #         "Spacer Kiri",
                        #         options=["Penanggung Jawab Program"],
                        #         label_visibility="collapsed",
                        #         disabled=True,
                        #         key="spacer_pihak1_word",
                        #     )

                        jabatan_pj_input = st.text_area(
                            "Jabatan Penanggung Jawab",
                            value="PENANGGUNG JAWAB PROGRAM\nDINAS KESEHATAN KOTA CIMAHI",
                            height=75,
                            key="jabatan_pj_word",
                        )
                        nama_pj_input = st.text_input(
                            "Nama Penanggung Jawab",
                            value="",
                            key="nama_pj_word",
                        )
                        pangkat_pj_input = st.text_input(
                            "Pangkat / Golongan PJ",
                            value="",
                            key="pangkat_pj_word",
                        )
                        nip_pj_input = st.text_input(
                            "NIP Penanggung Jawab",
                            value="",
                            key="nip_pj_word",
                        )

                    # KOLOM KANAN: PILIH NAMA BIDANG / PUSKESMAS LANGSUNG OTOMATIS
                    with col_ttd_kanan:
                        st.markdown(
                            "<div style='min-height: 38px; display: flex; align-items: center;'>"
                            "<strong>Pihak Kedua</strong></div>",
                            unsafe_allow_html=True,
                        )

                        pilihan_unit_kanan = st.selectbox(
                            "Pilih Bidang / Puskesmas",
                            options=list(DATA_PEJABAT_KANAN.keys()),
                            key="pilih_unit_kanan_word",
                        )

                        profil_kanan = DATA_PEJABAT_KANAN[pilihan_unit_kanan]
                        if st.session_state.get("_last_unit_kanan_word") != pilihan_unit_kanan:
                            st.session_state["_last_unit_kanan_word"] = pilihan_unit_kanan
                            st.session_state["jabatan_kanan_word"] = profil_kanan["jabatan"]
                            st.session_state["nama_kanan_word"] = profil_kanan["nama"]
                            st.session_state["pangkat_kanan_word"] = profil_kanan["pangkat"]
                            st.session_state["nip_kanan_word"] = profil_kanan["nip"]

                        jabatan_kanan_input = st.text_area(
                            "Jabatan",
                            height=75,
                            key="jabatan_kanan_word",
                        )
                        nama_kanan_input = st.text_input(
                            "Nama",
                            key="nama_kanan_word",
                        )
                        pangkat_kanan_input = st.text_input(
                            "Pangkat / Golongan",
                            key="pangkat_kanan_word",
                        )
                        nip_kanan_input = st.text_input(
                            "NIP",
                            key="nip_kanan_word",
                        )
                    kolom_wilayah_aktif = (
                        pilihan_wilayah if pilihan_wilayah in kolom_gabungan else None
                    )

                    if st.button("📄 Buat Lembar Verifikasi Word (.docx)", key="btn_buat_word_spm"):
                        if pilihan_spm == "PILIH JUDUL SPM":
                            st.warning("⚠️ Silakan pilih Jenis Indikator SPM terlebih dahulu.")
                        elif periode_laporan == "PILIH TRIWULAN":
                            st.warning("⚠️ Silakan pilih Periode Laporan terlebih dahulu.")
                        else:
                            with st.spinner("Sedang menyusun dokumen Word A4..."):
                                docx_bytes = buat_dokumen_spm_a4(
                                    df_lolos=df_lolos,
                                    jenis_spm=pilihan_spm,
                                    periode_teks=periode_laporan,
                                    target_sasaran=target_spm,
                                    df_luar_wilayah=df_luar_wilayah,
                                    tempat_tanggal_ttd=tempat_tgl_ttd,
                                    jabatan_pj=jabatan_pj_input,
                                    nama_pj=nama_pj_input,
                                    pangkat_pj=pangkat_pj_input,
                                    nip_pj=nip_pj_input,
                                    uploaded_ttd_pj=None,
                                    pakai_gambar_ttd_pj=False,
                                    jabatan_kabid=jabatan_kanan_input,
                                    nama_kabid=nama_kanan_input,
                                    pangkat_kabid=pangkat_kanan_input,
                                    nip_kabid=nip_kanan_input,
                                    uploaded_ttd_kabid=None,
                                    pakai_gambar_ttd_kabid=False,
                                    kop_surat_path="image/kop_surat_dinkes.png",
                                    # ttd_gambar_path=ttd_fallback_kanan,
                                    kolom_wilayah=kolom_wilayah_aktif,
                                )

                                nama_spm_aman = re.sub(r"[^A-Za-z0-9]+", "_", pilihan_spm).strip("_")
                                nama_file_word = f"LEMBAR_VERIFIKASI_SPM_{nama_spm_aman}.docx"

                                st.success("Dokumen  Lembar Verifikasi SPM berhasil dibuat!")
                                st.download_button(
                                    label="Download Lembar Verifikasi SPM (.docx)",
                                    data=docx_bytes,
                                    file_name=nama_file_word,
                                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                                    key="btn_download_word_spm",
                                )
            else:
                st.error("❌ Kolom 'NIK' tidak ditemukan! Pastikan nama kolom NIK sudah sesuai.")