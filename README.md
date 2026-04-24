# DBLM Online Report Generator

Aplikasi web sederhana untuk:
- Upload file Excel DBLM
- Filter data berdasarkan Cabang Induk
- Membuat laporan Excel seperti contoh output
- Membuat sheet "Poin Penting"
- Menghasilkan tindak lanjut otomatis berdasarkan realisasi dan target

## Cara menjalankan di komputer

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Cara membuka online

Pilihan paling mudah:
1. Buat repository GitHub.
2. Upload `app.py` dan `requirements.txt`.
3. Buka Streamlit Community Cloud.
4. Pilih repository.
5. Deploy.
6. Aplikasi bisa dibuka melalui link online.

## Format input yang didukung

Saat ini aplikasi mengikuti struktur file contoh `22042026_DBLM.xlsx`:
- Sheet utama berisi data DBLM
- Baris 1 berisi judul laporan dan tanggal
- Baris 6 ke bawah berisi data cabang/outlet
- Kolom A:Q mengikuti struktur DBLM
- Kolom C adalah `Cabang Induk`

## Catatan

Target evaluasi masih diinput manual melalui sidebar aplikasi. Nilai default mengikuti contoh output KC Tenggarong:
- DPK: 5166
- Giro: 381
- Tabungan: 2224
- Deposito: 2561
- Pembiayaan: 1089
- Konsumer: 1089

Nilai target dapat dikembangkan menjadi database target per cabang.
