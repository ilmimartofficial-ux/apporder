import streamlit as st
import pandas as pd
import io
import re

# --- KONFIGURASI HALAMAN ---
st.set_page_config(page_title="Ilmi Control: Universal Audit", layout="wide")

# --- STYLE: NAVY & CYAN MODERN ---
st.markdown("""
    <style>
    .stApp { background-color: #000814; color: #e0e1dd; }
    [data-testid="stSidebar"] { background-color: #0d1b2a !important; border-right: 2px solid #4cc9f0; }
    .st-emotion-cache-12w0qpk { background-color: rgba(255, 255, 255, 0.05) !important; border: 1px solid #4cc9f0 !important; border-radius: 10px; }
    .stButton>button { background: linear-gradient(90deg, #4361ee, #4cc9f0); color: white; font-weight: bold; width: 100%; border: none; }
    h1 { color: #ffffff !important; text-shadow: 0px 0px 10px #4cc9f0; }
    label { color: #4cc9f0 !important; font-weight: bold; }
    .stDataFrame { background-color: #ffffff; border-radius: 8px; }
    </style>
    """, unsafe_allow_html=True)

# --- FUNGSI PEMBERSIH ANGKA (ANTI-NGAWUR) ---
def clean_to_float(value):
    if pd.isna(value) or value == "":
        return 0.0
    val_str = re.sub(r'[^\d,.]', '', str(value).strip())
    if "," in val_str and "." in val_str:
        val_str = val_str.replace(".", "").replace(",", ".")
    elif "," in val_str:
        val_str = val_str.replace(",", ".")
    try:
        return float(val_str)
    except:
        return 0.0

def process_universal_audit(file_ig, file_im, threshold):
    # Membaca file
    df_ig_raw = pd.read_excel(file_ig)
    df_im_raw = pd.read_excel(file_im)

    def find_col(df, keywords):
        for col in df.columns:
            if any(k.lower() in col.lower() for k in keywords): return col
        return None

    c_kode, c_nama, c_stok, c_modal = ['Kode', 'Item'], ['Nama'], ['Stok', 'Saldo'], ['Modal', 'Pokok']

    # Olah Data iPos 5 (IG)
    df_ig = pd.DataFrame()
    col_k_ig = find_col(df_ig_raw, c_kode)
    df_ig['Kode Item'] = df_ig_raw[col_k_ig].astype(str).str.split('.').str[0].str.strip()
    df_ig['Nama Item_IG'] = df_ig_raw[find_col(df_ig_raw, c_nama)]
    df_ig['IG_STOK'] = df_ig_raw[find_col(df_ig_raw, c_stok)].apply(clean_to_float)
    df_ig['MODAL_IG'] = df_ig_raw[find_col(df_ig_raw, c_modal)].apply(clean_to_float)

    # Olah Data iPos 4 (IM)
    df_im = pd.DataFrame()
    col_k_im = find_col(df_im_raw, c_kode)
    df_im['Kode Item'] = df_im_raw[col_k_im].astype(str).str.split('.').str[0].str.strip()
    df_im['Nama Item_IM'] = df_im_raw[find_col(df_im_raw, c_nama)]
    df_im['IM_STOK'] = df_im_raw[find_col(df_im_raw, c_stok)].apply(clean_to_float)
    df_im['MODAL_IM'] = df_im_raw[find_col(df_im_raw, c_modal)].apply(clean_to_float)

    # --- OUTER JOIN: GABUNGKAN SEMUA KODE DARI KEDUA FILE ---
    merged = pd.merge(df_ig, df_im, on='Kode Item', how='outer')

    # Isi Nama yang kosong (jika tidak ada di IG, ambil dari IM)
    merged['Nama Item'] = merged['Nama Item_IG'].fillna(merged['Nama Item_IM'])
    merged['MODAL'] = merged['MODAL_IG'].fillna(merged['MODAL_IM'])
    
    # Isi Stok yang kosong dengan 0
    merged['IG_STOK'] = merged['IG_STOK'].fillna(0)
    merged['IM_STOK'] = merged['IM_STOK'].fillna(0)

    # --- FILTER KRITIS ---
    # Jika barang ada di IM tapi tidak ada di IG, IG_STOK jadi 0. 
    # Karena 0 < threshold, maka otomatis muncul.
    final = merged[merged['IG_STOK'] < threshold].copy()
    
    final['ORDER_QTY'] = ""
    final['KETERANGAN'] = ""
    
    return final[['Kode Item', 'Nama Item', 'IG_STOK', 'IM_STOK', 'MODAL', 'ORDER_QTY', 'KETERANGAN']]

# --- USER INTERFACE ---
st.title("🛡️ ILMI UNIVERSAL AUDIT")
st.write("Mendeteksi item kritis di Ilmigrosir, termasuk item yang hanya terdaftar di Ilmimart.")

with st.sidebar:
    st.header("⚙️ PARAMETER")
    limit = st.number_input("Batas Stok Minimal IG:", min_value=1, value=12)
    st.markdown("---")
    st.info("Logika Outer Join: Item di iPos 4 yang tidak ada di iPos 5 tetap akan dilacak sebagai stok IG = 0.")

c1, c2 = st.columns(2)
with c1:
    f_ig = st.file_uploader("📂 Data Ilmigrosir (iPos 5)", type=['xlsx', 'xls'])
with c2:
    f_im = st.file_uploader("📂 Data Ilmimart (iPos 4)", type=['xlsx', 'xls'])

if st.button("JALANKAN AUDIT UNIVERSAL"):
    if f_ig and f_im:
        try:
            result = process_universal_audit(f_ig, f_im, limit)
            
            if not result.empty:
                st.success(f"Audit Berhasil: Ditemukan {len(result)} item yang perlu perhatian.")
                st.dataframe(result, use_container_width=True)
                
                output = io.BytesIO()
                with pd.ExcelWriter(output, engine='openpyxl') as wr:
                    result.to_excel(wr, index=False, sheet_name='DAFTAR_ORDER')
                
                st.download_button(
                    label="📥 DOWNLOAD DAFTAR ORDER",
                    data=output.getvalue(),
                    file_name=f"Audit_Universal_Ilmi_{limit}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
            else:
                st.warning(f"Semua stok Ilmigrosir aman (di atas {limit}).")
        except Exception as e:
            st.error(f"Gagal memproses. Error: {e}")
    else:
        st.warning("Unggah kedua file iPos untuk memulai audit.")

st.markdown("<br><hr><p style='text-align: center; opacity: 0.3;'>Credit by Nopal | 2026</p>", unsafe_allow_html=True)