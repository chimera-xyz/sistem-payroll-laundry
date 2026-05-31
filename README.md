# Sultan Payroll

Web lokal untuk generate slip gaji otomatis dari PDF Order Report Sultan Laundry.

## Jalanin App

Install dependency Python kalau belum ada:

```bash
python3 -m pip install -r requirements.txt
```

App juga butuh `pdftotext` dari Poppler untuk baca PDF, dan LibreOffice `soffice` kalau mau output PDF.

```bash
python3 server.py 8766
```

Buka:

```text
http://127.0.0.1:8766
```

## Alur Pakai

1. Upload PDF Order Report.
2. Cek total KG, PCS, order, dan periode yang kebaca.
3. Edit tarif kalau perlu.
4. Aktifkan libur Minggu dan tambah tanggal absen.
5. Pilih output DOCX atau PDF.
6. Klik Generate Slip, lalu Download.

Template slip ada di `templates/slip_template.docx`, logo ada di `assets/logo.png`, dan file hasil generate masuk ke `generated/`.
