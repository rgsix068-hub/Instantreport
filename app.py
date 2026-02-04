import streamlit as st
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from PIL import Image, ImageOps
import io

# Konfigurasi Halaman
st.set_page_config(page_title="Auto-Report Generator", layout="centered")

def proses_gambar(upload_file):
    """Memaksa gambar menjadi landscape 1280x720 (STRETCH)"""
    img = Image.open(upload_file)
    img = ImageOps.exif_transpose(img)
    # STRETCH: Agar tidak ada bagian yang terpotong sedikitpun
    img_resized = img.resize((1280, 720), Image.Resampling.LANCZOS)
    img_byte_arr = io.BytesIO()
    img_resized.save(img_byte_arr, format='PNG')
    img_byte_arr.seek(0)
    return img_byte_arr

def buat_docx(judul_laporan, data_item):
    doc = Document()
    for section in doc.sections:
        section.top_margin = Inches(0.7)
        section.bottom_margin = Inches(0.7)
        section.left_margin = Inches(1)
        section.right_margin = Inches(1)

    # Judul Utama (Rata Tengah)
    header = doc.add_paragraph()
    header.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_header = header.add_run(judul_laporan)
    run_header.bold = True
    run_header.font.size = Pt(14)
    doc.add_paragraph()

    for item in data_item:
        if item['foto'] is not None:
            img_processed = proses_gambar(item['foto'])
            
            # Foto (Center)
            p_img = doc.add_paragraph()
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run_img = p_img.add_run()
            # Lebar 5.5 inci (Muat 2 foto per halaman)
            run_img.add_picture(img_processed, width=Inches(5.5)) 

            # Keterangan (Center)
            p_cap = doc.add_paragraph()
            p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run_cap = p_cap.add_run(item['keterangan'])
            run_cap.font.size = Pt(11)
            doc.add_paragraph()

    target_stream = io.BytesIO()
    doc.save(target_stream)
    target_stream.seek(0)
    return target_stream

# --- UI WEBSITE ---
st.title("🚀 Smart Report Fast Click")
st.write("Upload foto, klik template, download. Tanpa ngetik!")

judul_pekerjaan = st.text_input("Judul Pekerjaan Utama", placeholder="Contoh: Join Domain User...")

# List Template Caption Lengkap
templates = [
    "User sebelum join domain",
    "User sesudah join domain",
    "Device sudah terhubung domain jasatirta1.id",
    "SSO Word", 
    "SSO Excel", 
    "SSO PPT", 
    "Login Edge", 
    "Login Outlook", 
    "Login Onedrive", 
    "SSO Teams"
]

if 'n_rows' not in st.session_state:
    st.session_state.n_rows = 1
if 'kapsi' not in st.session_state:
    st.session_state.kapsi = {}

input_data_final = []

for i in range(st.session_state.n_rows):
    st.markdown(f"### 📸 Item {i+1}")
    f = st.file_uploader(f"Pilih Foto {i+1}", type=['jpg','png','jpeg'], key=f"f_{i}")
    
    # Menampilkan pilihan caption yang sedang aktif
    current_cap = st.session_state.kapsi.get(i, "Belum ada keterangan")
    st.info(f"Keterangan terpilih: **{current_cap}**")
    
    # Grid Tombol Template (Dibuat 2 kolom agar tombolnya lebar dan enak di klik HP)
    st.write("Pilih Template Caption:")
    cols = st.columns(2)
    for idx, t in enumerate(templates):
        if cols[idx % 2].button(f"📍 {t}", key=f"btn_{t}_{i}"):
            st.session_state.kapsi[i] = t
            st.toast(f"✅ Keterangan '{t}' terpilih!", icon="🎉")
    
    input_data_final.append({'foto': f, 'keterangan': st.session_state.kapsi.get(i, "")})
    st.write("---")

# Kontrol Baris
c1, c2 = st.columns(2)
with c1:
    if st.button("➕ Tambah Baris Foto"):
        st.session_state.n_rows += 1
        st.rerun()
with c2:
    if st.button("🗑️ Reset Semua"):
        st.session_state.n_rows = 1
        st.session_state.kapsi = {}
        st.rerun()

st.write("")

# Tombol Download
if st.button("🚀 GENERATE & DOWNLOAD DOCX", type="primary", use_container_width=True):
    if not judul_pekerjaan:
        st.error("⚠️ Silakan isi Judul Pekerjaan Utama!")
    elif not any(d['foto'] for d in input_data_final):
        st.error("⚠️ Upload minimal satu foto!")
    else:
        with st.spinner("Menyusun laporan..."):
            file_docx = buat_docx(judul_pekerjaan, input_data_final)
            st.success("Laporan siap!")
            st.download_button(
                label="⬇️ Download File Sekarang",
                data=file_docx,
                file_name=f"Laporan_{judul_pekerjaan[:15]}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True
            )