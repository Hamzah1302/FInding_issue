from collections import Counter
from pathlib import Path
import streamlit as st
from engine import process

st.set_page_config(page_title="ASTRON • GAP Finding",page_icon="📊",layout="wide")
st.caption("ASTRON    /    DATA IMPLEMENTOR                                 •    SO & DO")
st.title("GAP Finding · v1.1")
st.write("Bandingkan transaksi DMS3 dan ASTRON. Hasilnya masuk ke kolom **W · Finding** pada salinan Salesman Analysis.")
left, right = st.columns([1.45,1], gap="large")
with left:
    file = st.file_uploader("Unggah workbook Excel",type=["xlsx"],help="Header Salesman Analysis di baris 4 dan CALC di baris 1.")
    st.caption("Sertakan Salesman Analysis dan CALC_SO atau CALC_DO. Untuk data dengan rumus, hitung ulang dan simpan di Excel sebelum mengunggah.")
with right:
    st.markdown("**Pengaturan hasil**")
    overwrite=st.checkbox("Ganti finding yang sudah terisi",help="Hanya baris yang lolos pemeriksaan. File asli tetap utuh.")
    sample=st.checkbox("Mode contoh · abaikan periode",help="Untuk dua workbook latihan dengan periode berbeda. Semua periode CALC untuk satu Key akan dibaca bersama.")
    if sample:
        st.warning("Hanya untuk latihan. Data lintas tanggal bisa tergabung.")
    else:
        st.caption("Pencocokan berdasarkan Source, Key dan Period.")
with st.expander("Aturan yang digunakan"):
    st.markdown("""
- **PreSeller** dan **Canvasser** mendapat perbandingan per outlet dalam karton dan galon sesuai persona.
- **DeliveryRep** mendapat jumlah selisih absolut per outlet dalam karton.
- Outlet khusus ASTRON dirangkum dengan total quantity dan SKU unik. Untuk outlet di kedua sistem, hanya SKU yang berbeda yang ditulis setelah quantity per kode dijumlahkan.
- Baris tanpa selisih mendapat keterangan **Tidak ada GAP**.
- Mixed GAP dipisahkan dalam satu sel. Selisih dihitung per outlet sebelum dijumlahkan. Quantity negatif tetap dihitung dengan tandanya.
- Transaksi Counter Delivery Man dan quantity negatif diberi catatan konfirmasi. Perbedaan SKU tetap dilaporkan ketika total quantity sama.
- INV, outlet khusus DMS3 dan data yang tidak cocok perlu diperiksa. Kolom W pada baris tersebut tetap seperti semula.
""")
if not file:
    st.session_state.pop("last",None)
    st.stop()
token=(file.file_id,overwrite,sample)
if st.session_state.get("last",(None,))[0]!=token:
    try:
        with st.spinner("Mencocokkan outlet, produk dan quantity…"):
            report,output=process(file.getvalue(),sample,overwrite)
        st.session_state.last=(token,report,output)
    except ValueError as e:
        st.error(str(e))
        st.stop()
    except Exception:
        st.error("Workbook tidak dapat dibaca. Pastikan file .xlsx dapat dibuka tanpa kata sandi dan simpan ulang di Excel.")
        st.stop()
_,report,output=st.session_state.last
counts=Counter(x["Status"] for x in report)
st.divider()
for col,(label,num) in zip(st.columns(4),[("Total baris",len(report))]+[(s,counts[s]) for s in ("Diisi","Dipertahankan","Perlu dicek")]):
    col.metric(label,num,border=True)
notes=[str(r["Baris"]) for r in report if r["Catatan"] and r["Status"]=="Diisi"]
if notes:
    st.warning("Terisi dengan catatan konfirmasi pada baris " + ", ".join(notes) + ".")
if counts["Perlu dicek"]:
    st.warning("Baris yang perlu dicek tetap menggunakan isi awal kolom W. Lihat penyebabnya di kolom Catatan.")
if counts["Dipertahankan"]:
    st.info("Finding lama dipertahankan. Centang **Ganti finding yang sudah terisi** untuk menggunakan usulan otomatis.")
if not sample and any(x["Catatan"]=="Periode tidak cocok." for x in report):
    st.info("Periksa tanggal di kolom E pada kedua sheet. Untuk file latihan dengan tanggal berbeda, gunakan Mode contoh.")
if counts["Diisi"]:
    st.download_button("Unduh Excel hasil finding",output,("LATIHAN_" if sample else "HASIL_")+Path(file.name).name,
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",type="primary")
else:
    st.caption("Belum ada perubahan yang bisa diunduh.")
st.subheader("Pratinjau finding")
a,b=st.columns([1,2])
status=a.selectbox("Status",["Semua","Diisi","Dipertahankan","Perlu dicek"])
search=b.text_input("Cari nama atau persona",placeholder="Misalnya Dedi Kurniawan")
shown=[x for x in report if (status=="Semua" or x["Status"]==status) and search.strip().upper() in x["Key"]]
if shown:
    st.dataframe(shown,hide_index=True,column_config={"Hasil kolom W":st.column_config.TextColumn(width="large")})
    row=st.selectbox("Baca finding lengkap",shown,format_func=lambda x:f'{x["Baris"]} · {x["Source"]} · {x["Key"]}')
    if row["Catatan"]:
        st.warning(row["Catatan"])
    st.text(row["Hasil kolom W"] or "Kolom W kosong.")
    if row["Status"]=="Dipertahankan":
        st.markdown("**Usulan otomatis**")
        st.text(row["Usulan otomatis"])
else:
    st.caption("Tidak ada baris yang sesuai dengan filter.")
