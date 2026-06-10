# PROMPT KONVERSI XLSFORM — KUESIONER END USER PIPA PVC
*Gunakan prompt ini secara seksi per seksi untuk hasil terbaik. Jangan kirim sekaligus.*

---

## 🎯 TUJUAN

Kamu adalah ahli pembuatan form survei digital menggunakan format **XLSForm** untuk platform **KoboToolbox**. Tugasmu adalah mengkonversi kuesioner survei market research **Pipa PVC — End User** menjadi file Excel (.xlsx) dengan format XLSForm yang valid dan siap di-upload ke KoboToolbox.

---

## 📋 KONTEKS KUESIONER

Kuesioner ini adalah survei market research industri **Pipa PVC** yang ditujukan kepada **End User** (pemilik rumah yang pernah merenovasi menggunakan pipa). Kuesioner berjalan dalam **4 tahap berurutan**:

| Tahap | Nama | Syarat Masuk |
|-------|------|--------------|
| 1 | INFORMASI RESPONDEN | Selalu tampil |
| 2 | SCREENING (S0–S9) | Selalu tampil setelah tahap 1 |
| 3 | KLASIFIKASI SES (SEC1–SEC_FINAL) | Hanya jika lolos screening |
| 4 | KUESIONER UTAMA | **HANYA jika lolos screening DAN SES = Upper I / Upper II / Middle I** |

> **ATURAN MUTLAK:** Jika responden GAGAL di tahap screening di titik manapun, form **langsung berhenti total**. Pertanyaan SEC dan Kuesioner Utama tidak boleh bisa diakses.

---

## 📐 FORMAT XLSFORM — STRUKTUR FILE

### Sheet 1: `survey`
| Kolom | Fungsi |
|-------|--------|
| `type` | Tipe pertanyaan |
| `name` | ID unik (huruf kecil, underscore, max 64 karakter) |
| `label` | Teks pertanyaan tampil ke enumerator |
| `hint` | Instruksi tambahan (KARTU BANTU, PROBE, instruksi DP) |
| `required` | `yes` atau `no` |
| `relevant` | Kondisi kapan pertanyaan MUNCUL |
| `constraint` | Validasi jawaban |
| `constraint_message` | Pesan error jika constraint dilanggar |
| `appearance` | Tampilan UI (`field-list`, `minimal`, `likert`) |
| `calculation` | Rumus kalkulasi (untuk tipe `calculate`) |

### Sheet 2: `choices`
| Kolom | Fungsi |
|-------|--------|
| `list_name` | Nama daftar pilihan |
| `name` | Kode jawaban |
| `label` | Teks pilihan jawaban |

### Sheet 3: `settings`
| Kolom | Isi |
|-------|-----|
| `form_title` | `Kuesioner End User - Pipa PVC` |
| `form_id` | `enduser_pvc_2024` |
| `version` | `1` |
| `default_language` | `Indonesian` |

---

## 🔤 TIPE PERTANYAAN

| Tipe di Kuesioner | Tipe XLSForm |
|-------------------|--------------|
| SA (Single Answer) | `select_one [list_name]` |
| MA (Multiple Answer) | `select_multiple [list_name]` |
| OE (Open-Ended / Teks bebas) | `text` |
| M (Multiple, mirip MA) | `select_multiple [list_name]` |
| Rating Skala 1–10 | `select_one skala_10` |
| Rating Skala 0–10 | `select_one skala_0_10` |
| Angka usia / integer | `integer` |
| Tanggal lahir | `date` |
| Header / instruksi | `note` |
| Variabel logika tersembunyi | `calculate` |
| Grup pertanyaan | `begin_group` / `end_group` |

---

## 🚨 CARA BENAR MEMBLOKIR FORM SAAT STOP WAWANCARA

### Mengapa `note` saja tidak cukup?
Di KoboToolbox, tipe `note` hanya menampilkan pesan — tidak mencegah enumerator scroll ke bawah. Gunakan **kombinasi 3 komponen** berikut:

### ✅ KOMPONEN 1 — `constraint` pada pertanyaan screening
Tambahkan `constraint` langsung di pertanyaan yang bisa menyebabkan STOP:

```
Contoh S0 (STOP jika bekerja di industri terlarang):
type:               select_one list_s0_pekerjaan
name:               s0_pekerjaan
constraint:         . = '99'
constraint_message: ⛔ STOP — Responden bekerja di industri yang dikecualikan. Tutup form sekarang.

Contoh S1 (STOP jika pernah ikut riset pipa PVC 6 bulan terakhir):
type:               select_one ya_tidak
name:               s1_riset_sebelumnya
constraint:         . = '2'
constraint_message: ⛔ STOP — Responden pernah ikut riset Pipa PVC dalam 6 bulan terakhir. Tutup form sekarang.

Contoh S3 (STOP jika usia < 25 atau > 60):
type:               integer
name:               s3_usia_aktual
constraint:         . >= 25 and . <= 60
constraint_message: ⛔ STOP — Usia tidak memenuhi syarat (harus 25–60 tahun). Tutup form sekarang.

Contoh S5 (STOP jika renovasi > 12 bulan lalu):
type:               select_one list_waktu_renovasi
name:               s5_waktu_renovasi
constraint:         . != '3'
constraint_message: ⛔ STOP — Renovasi dilakukan lebih dari 12 bulan lalu. Tutup form sekarang.

Contoh S7 (STOP jika pekerjaan tertentu):
type:               select_one list_pekerjaan
name:               s7_pekerjaan
constraint:         . != '20' and . != '21'
constraint_message: ⛔ STOP — Pekerjaan tidak memenuhi syarat. Tutup form sekarang.

Contoh S8c (STOP jika tidak pernah gunakan Pipa PVC pada renovasi terakhir):
type:               select_multiple list_material_renovasi
name:               s8c_material_terakhir
constraint:         selected(., '1')
constraint_message: ⛔ STOP — Responden tidak menggunakan Pipa PVC pada renovasi terakhir. Tutup form sekarang.

Contoh S9 (STOP jika bukan pengambil keputusan):
type:               select_one list_pengambil_keputusan
name:               s9_pengambil_keputusan
constraint:         . = '1' or . = '2' or . = '3'
constraint_message: ⛔ STOP — Responden bukan pengambil keputusan pemilihan merek. Tutup form sekarang.
```

### ✅ KOMPONEN 2 — `calculate lolos_screening`
Setelah semua screening selesai, buat satu field tersembunyi:

```
type:        calculate
name:        lolos_screening
calculation: if(
               ${s0_pekerjaan} = '99'
               and ${s1_riset_sebelumnya} = '2'
               and ${s3_usia_aktual} >= 25 and ${s3_usia_aktual} <= 60
               and ${s3b_pendidikan} != '1'
               and ${s5_waktu_renovasi} != '3'
               and ${s7_pekerjaan} != '20' and ${s7_pekerjaan} != '21'
               and selected(${s8c_material_terakhir}, '1')
               and (${s9_pengambil_keputusan} = '1' or ${s9_pengambil_keputusan} = '2' or ${s9_pengambil_keputusan} = '3'),
               'ya', 'tidak'
             )
```

### ✅ KOMPONEN 3 — Gate `begin_group kuesioner_utama`
```
type:     begin_group
name:     kuesioner_utama
label:    KUESIONER UTAMA
relevant: ${lolos_screening} = 'ya' and ${sec_final} != 'D' and ${sec_final} != 'E' and ${sec_final} != 'C2' and ${sec_final} != 'STOP'
```

> Seluruh pertanyaan SEC dan Kuesioner Utama WAJIB berada dalam group ini atau sub-group di dalamnya.

---

## 🏗️ STRUKTUR LENGKAP FORM

```
[start / end — metadata otomatis]
[INFORMASI RESPONDEN — begin_group info_responden]
[SCREENING — begin_group screening]
  S0 → S1 → S2 → S3 → S3b → S4 → S5 → S6 → S7 → SEC1–SEC6 → SEC7
  → calculate lolos_screening
  → calculate skor_sec_total
  → calculate sec_final
[end_group screening]

[begin_group kuesioner_utama — relevant: lolos_screening='ya' AND sec_final lolos]
  [S8a → S8b → S8c → S8d → S8e → S9]  ← Screening lanjutan (tetap di dalam gate)
  [AWARENESS — A1 s/d A3]
  [USAGE & ATTITUDE PIPA PVC — Q0 s/d Q7d]
  [BRAND EQUITY PIPA PVC — Q8a s/d Q15b]
  [SLOGAN — Q16 s/d Q24b + Q26]
  [PURCHASE HABIT PIPA PVC — P1 s/d P7b]
  [FITTINGS — V0 s/d V14 + P3a-2 + P3b-2]
  [LEM PIPA PVC — Y0 s/d Z11c + P3a-3 + P3b-3]
  [EVALUASI IKLAN TVC — E1 s/d E8]
  [EVALUASI BANNER — F1 s/d F4]
  [MEDIA HABIT — M1 s/d M6 + M12]
  [MEDIA DIGITAL HABIT — MD1 s/d MD26c]
[end_group kuesioner_utama]
```

---

## 📝 BLOK 1: INFORMASI RESPONDEN

```
type              | name                 | label                        | required
------------------|----------------------|------------------------------|----------
start             | start                |                              |
end               | end                  |                              |
begin_group       | info_responden       | INFORMASI RESPONDEN          |
text              | nama_responden       | Nama Responden               | yes
text              | nomor_kuesioner      | Nomor Kuesioner              | yes
text              | alamat               | Alamat Lengkap               | yes
text              | kelurahan            | Kelurahan                    | yes
text              | kecamatan            | Kecamatan                    | yes
text              | rt                   | RT                           | no
text              | rw                   | RW                           | no
select_one list_kota | kota              | Kota                         | yes
text              | telp_rumah           | Nomor Telepon Rumah          | no
text              | telp_kantor          | Nomor Telepon Kantor/HP      | yes
text              | email                | Alamat Email                 | no
text              | nama_interviewer     | Nama Interviewer             | yes
text              | no_interviewer       | No. Interviewer              | yes
date              | tanggal_wawancara    | Tanggal Wawancara            | yes
time              | waktu_mulai          | Waktu Mulai                  | yes
time              | waktu_selesai        | Waktu Selesai                | yes
end_group         | info_responden       |                              |
```

---

## 📝 BLOK 2: SCREENING (S0–SEC7)

### ⚠️ ATURAN PENTING — KARTU BANTU vs PERTANYAAN
**"KARTU BANTU"** = instruksi interviewer, bukan pertanyaan. Letakkan di kolom `hint`, BUKAN dijadikan baris `note` tersendiri yang terlihat sebagai pertanyaan. Contoh:
- `hint: TUNJUKKAN KARTU BANTU` → benar
- Membuat baris note "KARTU BANTU: ..." yang terlihat seperti pertanyaan → SALAH

**"KARTU BANTU TUNJUKKAN PHOTOCARD"** (S8a, S8b, S8c) = instruksi menunjukkan kartu gambar produk. Taruh di `hint`.

### S0 — Pekerjaan/industri (filter awal)
```
type:    select_one list_s0_industri
name:    s0_industri
label:   Apakah Anda atau anggota keluarga Anda bekerja/membuka usaha di jenis lapangan usaha berikut ini?
hint:    BACAKAN PILIHAN JAWABAN
required: yes
constraint: . = '99'
constraint_message: ⛔ STOP WAWANCARA — Responden/keluarga bekerja di industri yang dikecualikan. Tutup form sekarang.
```

**Choices list_s0_industri:**
1=Bank/Asuransi/Jasa Keuangan, 2=Media massa (TV/radio/koran/majalah), 3=Pemasaran/konsultan bisnis, 4=Periklanan/PR, 5=Perusahaan riset pemasaran, 6=Manufaktur bahan bangunan, 7=Distributor/toko bahan bangunan, 8=Industri Bahan Bangunan (pabrik/distributor/pengecer), 9=Jasa pemasangan material bangunan, 10=Kontraktor/konsultan bangunan, 11=Pengembang perumahan/real estate, 99=Tidak satupun

> constraint: `. = '99'` → hanya boleh lanjut jika pilih "Tidak satupun"

### S1 — Pernah ikut riset pipa PVC sebelumnya
```
type:    select_one ya_tidak
name:    s1_riset_sebelumnya
label:   Apakah Anda pernah berpartisipasi dalam penelitian pemasaran berkaitan topik pipa PVC dalam 6 bulan terakhir?
required: yes
relevant: ${s0_industri} = '99'
constraint: . = '2'
constraint_message: ⛔ STOP WAWANCARA — Responden pernah ikut riset Pipa PVC dalam 6 bulan terakhir. Tutup form sekarang.
```

### S2 — Jenis kelamin (CEK KUOTA, tidak ada STOP)
```
type:    select_one list_gender
name:    s2_gender
label:   Jenis kelamin responden
hint:    (S) CEK KUOTA — Kuota: Pria 85%, Wanita 15%
required: yes
relevant: ${s0_industri} = '99' and ${s1_riset_sebelumnya} = '2'
```

**Choices list_gender:** 1=Pria, 2=Wanita

### S3 — Tanggal lahir + usia (STOP jika < 25 atau > 60)
```
type:    date
name:    s3_tgl_lahir
label:   Mohon sebutkan tanggal lahir Anda
required: yes
relevant: [kondisi S0+S1 lolos]

type:    calculate
name:    s3_usia_aktual
calculation: int((today() - date(${s3_tgl_lahir})) div 365.25)

type:    note
name:    s3_usia_display
label:   Usia aktual: ${s3_usia_aktual} tahun
relevant: ${s3_usia_aktual} != ''

type:    select_one list_range_usia
name:    s3_range_usia
label:   Masukkan ke dalam range usia yang sesuai
hint:    DP: TAMPILKAN JAWABAN USIA AKTUAL, MASUKKAN KE RANGE YANG SESUAI
required: yes
relevant: ${s3_usia_aktual} >= 25 and ${s3_usia_aktual} <= 60
calculation: if(${s3_usia_aktual} < 25 or ${s3_usia_aktual} > 60, 'STOP', 
              if(${s3_usia_aktual} <= 29, '2',
              if(${s3_usia_aktual} <= 34, '3',
              if(${s3_usia_aktual} <= 39, '4',
              if(${s3_usia_aktual} <= 44, '5',
              if(${s3_usia_aktual} <= 49, '6',
              if(${s3_usia_aktual} <= 54, '7',
              if(${s3_usia_aktual} <= 59, '8', 'STOP'))))))))
```

> Untuk STOP usia: tambahkan `constraint: ${s3_usia_aktual} >= 25 and ${s3_usia_aktual} <= 60` pada field `s3_tgl_lahir` dengan constraint_message STOP.

**Choices list_range_usia:** 1=Di bawah 25 tahun (STOP), 2=25–29 tahun, 3=30–34 tahun, 4=35–39 tahun, 5=40–44 tahun, 6=45–49 tahun, 7=50–54 tahun, 8=55–59 tahun, 9=Di atas 60 tahun (STOP)

### S3b — Pendidikan terakhir (STOP jika SD)
```
type:    select_one list_pendidikan
name:    s3b_pendidikan
label:   Apakah pendidikan terakhir Anda?
hint:    TUNJUKKAN KARTU BANTU
required: yes
relevant: [kondisi S0+S1+S3 lolos]
constraint: . != '1'
constraint_message: ⛔ STOP WAWANCARA — Pendidikan SD tidak memenuhi syarat. Tutup form sekarang.
```

**Choices list_pendidikan:** 1=SD atau sederajat (STOP), 2=SMP atau sederajat, 3=SMA atau sederajat, 4=Diploma (D1–D4), 5=S1, 6=S2, 7=S3

### S4 — Status rumah (tidak ada STOP, hanya data)
```
type:    select_one list_status_rumah
name:    s4_status_rumah
label:   Manakah yang sesuai dengan status rumah yang Anda tempati saat ini?
hint:    BACAKAN PILIHAN JAWABAN
required: yes
relevant: [kondisi S0+S1+S3+S3b lolos]
```

**Choices list_status_rumah:** 1=Milik sendiri, 2=Menempati rumah milik keluarga tanpa sewa, 3=Sewa dari orang lain

### S5 — Waktu renovasi terakhir (STOP jika > 12 bulan)
```
type:    select_one list_waktu_renovasi
name:    s5_waktu_renovasi
label:   Kapan Anda terakhir kali melakukan renovasi/pembangunan (yang menggunakan pipa) pada rumah yang Anda tempati sekarang?
hint:    TUNJUKKAN KARTU BANTU
required: yes
relevant: [kondisi S0–S3b lolos]
constraint: . != '3'
constraint_message: ⛔ STOP WAWANCARA — Renovasi terakhir lebih dari 12 bulan lalu. Tutup form sekarang.
```

**Choices list_waktu_renovasi:** 1=Kurang dari 3 bulan lalu (LANJUTKAN), 2=3–12 bulan lalu (LANJUTKAN), 3=Lebih dari 12 bulan lalu (STOP)

### S6 — Kota tempat tinggal (CEK KUOTA, tidak ada STOP)
```
type:    select_one list_kota
name:    s6_kota
label:   Kota tempat tinggal responden
hint:    Note: Mohon diisi sesuai tempat tinggal saat ini. CEK KUOTA.
required: yes
relevant: [kondisi S0–S5 lolos]
```

### S7 — Pekerjaan (STOP jika pelajar/mahasiswa atau tidak bekerja)
```
type:    select_one list_pekerjaan
name:    s7_pekerjaan
label:   Apa pekerjaan Anda saat ini?
hint:    TUNJUKKAN KARTU BANTU
required: yes
relevant: [kondisi S0–S6 lolos]
constraint: . != '20' and . != '21'
constraint_message: ⛔ STOP WAWANCARA — Pekerjaan tidak memenuhi syarat (pelajar/tidak bekerja). Tutup form sekarang.
```

**Choices list_pekerjaan:** 1=Buruh/Pekerja Pabrik, 2=Security, 3=Pedagang, 4=Tukang Ojek, 5=Asisten rumah tangga, 6=Driver, 7=Karyawan-Staff, 8=Karyawan-Manager/Supervisor, 9=Profesional (Dokter/Pengacara/Konsultan/Arsitek), 10=Guru/Pengajar, 11=Dosen, 12=Pegawai Negeri-Staff, 13=Pegawai Negeri-Kepala Bagian, 14=TNI/POLRI, 15=Perawat, 16=Bidan, 17=Memiliki usaha (dengan karyawan), 18=Memiliki usaha (tanpa karyawan), 19=Pensiun, 20=Pelajar/Mahasiswa (STOP), 21=Tidak bekerja (STOP)

---

## 📝 BLOK 3: PERTANYAAN SEC (SEC1–SEC7 + Klasifikasi)

### ⚠️ BAGIAN PALING KRITIS: SISTEM SKOR SES
SEC adalah sistem klasifikasi Socio-Economic Status. Cara kerjanya:
1. SEC1–SEC4 masing-masing menghasilkan SKOR
2. Skor SEC1–SEC4 dijumlahkan → `skor_sec_total`
3. `skor_sec_total` + kode SEC5 (kendaraan) + kondisi SEC6 (jalan 2 mobil) → menentukan `sec_final`
4. SEC_FINAL menentukan apakah responden boleh lanjut ke kuesioner utama

### SEC1 — Pengeluaran rutin bulanan (menghasilkan skor)
```
type:    select_one list_sec1_pengeluaran
name:    sec1_pengeluaran
label:   Berapa pengeluaran rutin rumah tangga Anda dalam satu bulan? (Termasuk makanan, pakaian, transportasi. TIDAK termasuk sewa rumah, cicilan, barang mewah)
hint:    TUNJUKKAN KARTU BANTU. Catat angka aktual, masukkan ke range.
required: yes
relevant: [kondisi screening lolos]

type:    calculate
name:    skor_sec1
calculation: if(${sec1_pengeluaran}='99', 0,
             if(${sec1_pengeluaran}='1', 1,
             if(${sec1_pengeluaran}='2', 2,
             if(${sec1_pengeluaran}='3' or ${sec1_pengeluaran}='4', 3,
             if(${sec1_pengeluaran}='5' or ${sec1_pengeluaran}='6', 4,
             if(${sec1_pengeluaran}='7' or ${sec1_pengeluaran}='8' or ${sec1_pengeluaran}='9', 5,
             if(${sec1_pengeluaran}='10' or ${sec1_pengeluaran}='11' or ${sec1_pengeluaran}='12', 6, 0)))))))
```

**Choices list_sec1_pengeluaran (skor dalam hint):**
99=Menolak (skor:0), 1=< Rp750.000 (skor:1), 2=750.001–900.000 (skor:2), 3=900.001–1.200.000 (skor:3), 4=1.200.001–1.750.000 (skor:3), 5=1.750.001–2.500.000 (skor:4), 6=2.500.001–4.000.000 (skor:4), 7=4.000.001–5.000.000 (skor:5), 8=5.000.001–6.000.000 (skor:5), 9=6.000.001–7.000.000 (skor:5), 10=7.000.001–10.000.000 (skor:5), 11=10.000.001–15.000.000 (skor:6), 12=Di atas 15.000.000 (skor:6)

### SEC2 — Jumlah anggota keluarga (menghasilkan skor)
```
type:    integer
name:    sec2_jml_keluarga
label:   Berapa jumlah anggota keluarga Anda di rumah (termasuk Anda)?
required: yes
relevant: [kondisi screening lolos]

type:    calculate
name:    skor_sec2
calculation: if(${sec2_jml_keluarga} <= 1, 6,
             if(${sec2_jml_keluarga} = 2, 5,
             if(${sec2_jml_keluarga} = 3, 5,
             if(${sec2_jml_keluarga} = 4, 4,
             if(${sec2_jml_keluarga} = 5, 4,
             if(${sec2_jml_keluarga} = 6, 3,
             if(${sec2_jml_keluarga} = 7, 2, 1)))))))
```

> **CATATAN:** Skor SEC2 mengikuti tabel baku riset — sesuaikan dengan tabel yang ada di dokumen kuesioner asli jika berbeda.

### SEC3 — Jenis bahan bakar memasak (menghasilkan skor)
```
type:    select_one list_sec3_bbm
name:    sec3_bahan_bakar
label:   Jenis bahan bakar apa yang paling sering Anda gunakan untuk memasak?
hint:    TUNJUKKAN KARTU BANTU
required: yes
relevant: [kondisi screening lolos]

type:    calculate
name:    skor_sec3
calculation: if(${sec3_bahan_bakar}='1', 5,
             if(${sec3_bahan_bakar}='2', 4,
             if(${sec3_bahan_bakar}='3' or ${sec3_bahan_bakar}='4', 2,
             1)))
```

**Choices list_sec3_bbm:** 1=Kompor Listrik (5), 2=Gas Elpiji 12kg/5kg/7kg (4), 3=Gas Elpiji 3kg (2), 4=Gas Alam/Kota (2), 5=Minyak Tanah (1), 6=Kayu Bakar (1), 7=Arang (1), 8=Briket (1), 9=Tidak memasak (1), 10=Lainnya (1)

### SEC4 — Sumber air minum (menghasilkan skor)
```
type:    select_one list_sec4_air
name:    sec4_sumber_air
label:   Jenis sumber air minum apa yang paling sering Anda konsumsi?
hint:    TUNJUKKAN KARTU BANTU
required: yes
relevant: [kondisi screening lolos]

type:    calculate
name:    skor_sec4
calculation: if(${sec4_sumber_air}='1', 8,
             if(${sec4_sumber_air}='2', 6,
             if(${sec4_sumber_air}='3', 5,
             if(${sec4_sumber_air}='4' or ${sec4_sumber_air}='5', 4,
             1))))
```

**Choices list_sec4_air:** 1=Air minum kemasan botol/galon bermerek (skor:8), 2=Air minum kemasan galon isi ulang (6), 3=Air PAM/PDAM (5), 4=Air keran non-PAM (4), 5=Sumur pompa (4), 6=Air sumur tampung (1), 7=Air sumur tidak ditampung (1), 8=Mata air ditampung (1), 9=Mata air tidak ditampung (1), 10=Air sungai (1), 11=Air hujan (1), 12=Lainnya (1)

### SEC5 — Watt listrik (menghasilkan skor)
```
type:    select_one list_sec5_listrik
name:    sec5_listrik
label:   Berapakah watt listrik di rumah Anda?
hint:    TUNJUKKAN KARTU BANTU. (S) — kode ini digunakan dalam tabel klasifikasi SEC.
required: yes
relevant: [kondisi screening lolos]

type:    calculate
name:    skor_sec5
calculation: if(${sec5_listrik}='1', 3,
             if(${sec5_listrik}='2', 4,
             if(${sec5_listrik}='3', 5,
             if(${sec5_listrik}='4', 6,
             if(${sec5_listrik}='5', 8, 1)))))
```

**Choices list_sec5_listrik:** 1=450 watt (skor:3), 2=900 watt (4), 3=1200/1300 watt (5), 4=2200 watt (6), 5=Lebih dari 2200 watt (8), 6=Tidak ada (1)

### SEC6 — Kepemilikan kendaraan (KODE untuk tabel klasifikasi)
```
type:    select_one list_sec6_kendaraan
name:    sec6_kendaraan
label:   Dari daftar berikut, alat transportasi mana yang dimiliki di rumah tangga Anda dan masih berfungsi baik?
hint:    TUNJUKKAN KARTU BANTU. PILIH YANG PALING TINGGI SKORNYA.
required: yes
relevant: [kondisi screening lolos]
```

**Choices list_sec6_kendaraan:** 1=Mobil produksi < 5 tahun lalu (kode A), 2=Mobil produksi > 5 tahun lalu (kode B), 3=Sepeda Motor (kode B), 4=Tidak ada satupun (kode C)

### SEC7 — Kondisi jalan rumah (TIDAK PERLU DITANYAKAN — Observasi interviewer)
```
type:    select_one ya_tidak
name:    sec7_jalan
label:   [INTERVIEWER OBSERVASI] Apakah rumah responden berada di jalan yang bisa dilalui dua mobil berpapasan?
hint:    ⚠️ JANGAN TANYAKAN — Interviewer cukup observasi dan isi sendiri.
required: yes
relevant: [kondisi screening lolos]
```

### KALKULASI TOTAL SKOR + KLASIFIKASI SEC_FINAL

```
type:        calculate
name:        skor_sec_total
calculation: ${skor_sec1} + ${skor_sec2} + ${skor_sec3} + ${skor_sec4}

type:        calculate
name:        sec_final
calculation: 
  if(${skor_sec_total} > 23 and ${sec6_kendaraan}='1' and ${sec7_jalan}='1', 'A1',
  if(${skor_sec_total} >= 20 and ${skor_sec_total} <= 23 and ${sec6_kendaraan}='1', 'A2',
  if(${skor_sec_total} >= 20 and ${skor_sec_total} <= 24 and (${sec6_kendaraan}='2' or ${sec6_kendaraan}='3'), 'B',
  if(${skor_sec_total} >= 17 and ${skor_sec_total} <= 19 and (${sec6_kendaraan}='1' or ${sec6_kendaraan}='2' or ${sec6_kendaraan}='3'), 'B',
  if(${skor_sec_total} >= 17 and ${skor_sec_total} <= 19 and ${sec6_kendaraan}='4', 'C1',
  if(${skor_sec_total} >= 14 and ${skor_sec_total} <= 16 and (${sec6_kendaraan}='1' or ${sec6_kendaraan}='2' or ${sec6_kendaraan}='3'), 'C1',
  if(${skor_sec_total} >= 14 and ${skor_sec_total} <= 16 and ${sec6_kendaraan}='4', 'C2',
  if(${skor_sec_total} >= 11 and ${skor_sec_total} <= 13, 'C2',
  if(${skor_sec_total} >= 7 and ${skor_sec_total} <= 10, 'D',
  'E')))))))))
```

> **Kelas yang LOLOS ke Kuesioner Utama:** A1, A2, B, C1 (Upper I, Upper II, Middle I)
> **Kelas yang STOP:** C2, D, E (Middle II, Lower I, Lower II)

```
type:        calculate
name:        ses_lolos
calculation: if(${sec_final}='A1' or ${sec_final}='A2' or ${sec_final}='B' or ${sec_final}='C1', 'ya', 'tidak')
```

---

## 📝 BLOK 4: GATE KUESIONER UTAMA + SCREENING LANJUTAN (S8a–S9)

```
type:     begin_group
name:     kuesioner_utama
label:    KUESIONER UTAMA
relevant: ${lolos_screening} = 'ya' and ${ses_lolos} = 'ya'
```

### S8a — Produk yang diketahui (PHOTOCARD)
```
type:    select_multiple list_material_bangunan
name:    s8a_diketahui
label:   Manakah dari barang-barang yang saya tunjukkan ini yang Anda ketahui?
hint:    TUNJUKKAN PHOTOCARD — kartu bergambar material bangunan
required: yes
```

### S8b — Produk yang pernah dibeli dan digunakan untuk renovasi (PHOTOCARD)
```
type:    select_multiple list_material_bangunan
name:    s8b_pernah_beli
label:   Manakah dari barang-barang yang saya tunjukkan ini yang pernah Anda beli dan gunakan untuk merenovasi rumah Anda?
hint:    TUNJUKKAN PHOTOCARD
required: yes
```

### S8c — Produk yang digunakan pada renovasi TERAKHIR (PHOTOCARD) — ADA CONSTRAINT STOP
```
type:    select_multiple list_material_bangunan
name:    s8c_renovasi_terakhir
label:   Manakah dari barang-barang yang saya tunjukkan ini yang pernah Anda beli dan gunakan untuk merenovasi rumah Anda TERAKHIR KALI?
hint:    TUNJUKKAN PHOTOCARD
required: yes
constraint: selected(., '1')
constraint_message: ⛔ STOP WAWANCARA — Responden tidak menggunakan Pipa PVC pada renovasi terakhir. Tutup form sekarang.
```

**Choices list_material_bangunan:** 1=Pipa PVC/Pipa plastik, 2=Fittings/Sambungan Pipa PVC, 3=Lem Pipa PVC, 4=Semen, 5=Besi, 6=Seng, 7=Kayu, 8=Triplek/Plywood, 9=Genteng, 10=Cat, 11=Keramik, 12=Homogeneous/Granit Tile, 13=Batu Alam, 14=Papan Silikat, 15=Papan Gypsum, 16=Papan Semen, 17=Lainnya

### S8d — Jenis Pipa Plastik yang diketahui
```
type:    select_multiple list_jenis_pipa_plastik
name:    s8d_jenis_diketahui
label:   Jenis Pipa Plastik apa yang Anda ketahui? Apa lagi? Apa lagi?
hint:    PROBE: Apa lagi? Apa lagi?
required: yes
```

### S8e — Jenis Pipa Plastik yang pernah digunakan
```
type:    select_multiple list_jenis_pipa_plastik
name:    s8e_jenis_digunakan
label:   Jenis Pipa Plastik apa saja yang pernah Anda gunakan untuk merenovasi rumah?
required: yes
```

**Choices list_jenis_pipa_plastik:** 1=PVC, 2=PP-R, 4=HDPE, 5=MDPE, 6=PE-RT, 7=PVC-O, 98=Lainnya, 99=Tidak Tahu

### S9 — Pengambil keputusan merek (STOP jika bukan responden/pasangan/kontraktor)
```
type:    select_one list_pengambil_keputusan
name:    s9_pengambil_keputusan
label:   Siapakah yang menentukan/menjadi pengambil keputusan untuk memilih merek produk yang digunakan untuk renovasi?
hint:    TUNJUKKAN KARTU BANTU
required: yes
constraint: . = '1' or . = '2' or . = '3'
constraint_message: ⛔ STOP WAWANCARA — Bukan pengambil keputusan yang relevan. Tutup form sekarang.
```

**Choices list_pengambil_keputusan:** 1=Saya sendiri (LANJUTKAN), 2=Saya dan pasangan (LANJUTKAN), 3=Saya dan Kontraktor/Mandor/Tukang (LANJUTKAN), 4=Pasangan saya (STOP), 5=Anggota keluarga selain saya dan pasangan (STOP)

---

## 📝 BLOK 5: KUESIONER UTAMA — AWARENESS (A1–A3)

### A1 — Awareness Merek Pipa PVC (Grid TOM + Spontan + Aided + Favorit + Sumber)

**A1a — TOM (Top of Mind)**
```
type:    text
name:    a1a_tom
label:   Apakah merek Pipa PVC yang PERTAMA KALI anda ingat?
hint:    SPONTAN — JANGAN tunjukkan kartu bantu dulu
required: yes
```

**A1b — Spontan lainnya**
```
type:    select_multiple list_merek_pipa
name:    a1b_spontan
label:   Merek Pipa PVC apalagi yang Anda ketahui? Apa lagi? Apa lagi?
hint:    PROBE: Apa lagi? Apa lagi? Apa lagi? — MASIH SPONTAN
required: no
```

**A1c — Aided recall (tampilkan kartu bantu)**
```
type:    select_multiple list_merek_pipa
name:    a1c_aided
label:   Selain yang sudah disebutkan, manakah merek Pipa PVC berikut yang Anda ketahui?
hint:    TUNJUKKAN KARTU BANTU. DP: Transfer jawaban A1a–A1b ke A1c.
required: yes
```

**A1d — Paling favorit**
```
type:    select_one list_merek_pipa
name:    a1d_favorit_utama
label:   Secara keseluruhan, merek Pipa PVC apakah yang menjadi PALING FAVORIT Anda?
required: yes
```

**A1e — Favorit kedua**
```
type:    select_one list_merek_pipa
name:    a1e_favorit_kedua
label:   Secara keseluruhan, merek Pipa PVC apakah yang menjadi FAVORIT KEDUA Anda?
required: no
relevant: ${a1d_favorit_utama} != ''
```

**A1f — Sumber tahu (per merek yang terlingkar di A1c)**
Karena ini adalah pertanyaan per merek, buat flat per merek:
```
[Untuk setiap merek di list_merek_pipa yang dipilih di a1c:]
type:    select_multiple list_sumber_tahu
name:    a1f_[nama_merek]
label:   Dalam 1 tahun terakhir, dari mana Anda melihat/mengetahui Pipa PVC merek [NAMA MEREK]?
hint:    TANYAKAN UNTUK MEREK YANG TERLINGKAR DI A1c
relevant: selected(${a1c_aided}, '[kode_merek]')
required: no
```
Buat 10 field: a1f_alderon, a1f_intilon, a1f_lesso, a1f_maspion, a1f_power, a1f_pralon, a1f_rucika, a1f_trilliun, a1f_vinilon, a1f_wavin

### A2 — Awareness Merek Fittings (struktur identik A1)
Prefiks: `a2a` sampai `a2f`. List merek: list_merek_fittings (Grest, Jaya, Power, Pralon, Rucika, SCG)
Buat: a2f_grest, a2f_jaya, a2f_power, a2f_pralon, a2f_rucika, a2f_scg

### A3 — Pengetahuan tentang Rucika (open ended)
```
type:    text
name:    a3_tentang_rucika
label:   Apa yang Anda ketahui tentang merek Rucika? Apalagi? Apalagi?
hint:    PROBE: Apalagi? Apalagi? Apalagi?
relevant: selected(${a1c_aided}, '7') or selected(${a2c_aided}, '5')
required: no
```

---

## 📝 BLOK 6: USAGE & ATTITUDE PIPA PVC (Q0–Q7d)

### Q0 — Ekspektasi produk Pipa PVC
```
type:    text
name:    q0_ekspektasi
label:   Apa yang Anda harapkan dari sebuah produk Pipa PVC? Apalagi? Apalagi?
hint:    PROBE: Apalagi? Apalagi? Apalagi?
required: yes
```

### Q1, Q2, Q3 — Pernah/1 tahun/terakhir gunakan
```
[Q1]
type:    select_multiple list_merek_pipa
name:    q1_pernah
label:   Merek Pipa PVC apa saja yang PERNAH Anda gunakan? Apalagi?
hint:    TUNJUKKAN KARTU BANTU
required: yes

[Q2]
type:    select_multiple list_merek_pipa
name:    q2_satu_tahun
label:   Merek Pipa PVC apa saja yang pernah Anda gunakan dalam SATU TAHUN TERAKHIR?
hint:    TUNJUKKAN KARTU BANTU
required: yes

[Q3]
type:    select_multiple list_merek_pipa
name:    q3_terakhir
label:   Merek Pipa PVC apa saja yang Anda gunakan pada PEMASANGAN ATAU RENOVASI TERAKHIR KALI?
hint:    TUNJUKKAN KARTU BANTU
required: yes
```

### Q1a, Q2a, Q3a — Alasan gunakan (berbeda per area, tanyakan untuk merek target)

Logika relevant tergantung **kota (s6_kota)** dan **merek yang dipilih**:

```
[Q1a]
type:    select_multiple list_alasan_gunakan
name:    q1a_alasan
label:   Mengapa Anda pernah menggunakan Pipa PVC merek [SEBUTKAN MEREK DI Q1]?
hint:    PROBE: Apalagi? Apalagi? Mengapa mengatakan demikian?
relevant:
  (Jabodetabek+Jabar, kota 1–7):
  (selected(${q1_pernah},'7') or selected(${q1_pernah},'10') or selected(${q1_pernah},'5'))
  and (${s6_kota}='1' or ${s6_kota}='2' or ${s6_kota}='3' or ${s6_kota}='4' or ${s6_kota}='5' or ${s6_kota}='6' or ${s6_kota}='7')
  
  ATAU (Jateng, kota 8–9):
  (selected(${q1_pernah},'7') or selected(${q1_pernah},'10') or selected(${q1_pernah},'4'))
  and (${s6_kota}='8' or ${s6_kota}='9')
  
  ATAU (Jatim, kota 10–11):
  (selected(${q1_pernah},'7') or selected(${q1_pernah},'8') or selected(${q1_pernah},'4'))
  and (${s6_kota}='10' or ${s6_kota}='11')
```
*(Ganti referensi q1 ke q2 untuk Q2a, ke q3 untuk Q3a)*

**Choices list_alasan_gunakan:** 1=Barangnya mudah didapat, 2=Penjualnya dekat rumah, 3=Harganya terjangkau, 4=Kualitas barangnya bagus, 5=Ukurannya lengkap, 6=Perusahaan yang membuat bonafid, 7=Direkomendasikan oleh toko, 8=Direkomendasikan oleh tukang/pemborong, 9=Ada garansi barang, 10=Ada diskon/promosi khusus, 11=Direkomendasikan oleh pemborong/kontraktor, 12=Direkomendasikan oleh orang-orang sekitar, 13=Merek yang bergengsi, 14=Populer di kalangan kerabat, 15=Tertarik dengan iklannya yang baru-baru ini, 16=Tampilan display produk yang menarik, 17=Materi visual promosi merek di toko yang menarik, 18=Produknya kuat dan tahan lama, 19=Mereknya diiklankan di TV, 98=Lainnya

### Q4a — Merek paling sering digunakan 1 tahun terakhir
```
type:    select_one list_merek_pipa
name:    q4a_bumo
label:   Merek Pipa PVC apa yang merupakan merek utama yang PALING SERING Anda gunakan dalam 1 tahun terakhir?
hint:    TUNJUKKAN KARTU BANTU. (S)
required: yes
```

### Q4b — Usia pertama kali beli merek Q4a
```
type:    integer
name:    q4b_usia_pertama
label:   Pada usia berapa Anda pertama kali membeli Pipa PVC merek ${q4a_bumo}?
hint:    DP: Tampilkan nama merek dari Q4a. Masukkan ke range usia.
required: yes
constraint: . >= 25 and . <= 60

type:    calculate
name:    q4b_range_usia
calculation: [rumus range usia sama seperti S3]
```

### Q4c — Merek yang digunakan sebelum Q4a
```
type:    select_one list_merek_pipa
name:    q4c_sebelumnya
label:   Merek Pipa PVC apa yang paling sering Anda gunakan SEBELUM menggunakan merek ${q4a_bumo}?
hint:    (S)
required: no
```

### Q4c1 — Alasan ganti merek
```
type:    select_multiple list_alasan_ganti
name:    q4c1_alasan_ganti
label:   Apa alasan Anda mengganti Pipa PVC merek ${q4c_sebelumnya} dengan merek ${q4a_bumo}?
hint:    PROBE: Apalagi? Apalagi? OE
relevant: ${q4c_sebelumnya} != ''
required: no
```

**Choices list_alasan_ganti:** (19 alasan — dimulai "Saya berganti ke merek saya saat ini karena..."): 1=lebih mudah dicari, 2=penjualnya lebih dekat, 3=merek sebelumnya mahal, 4=kualitas sebelumnya buruk, 5=ukuran/varian tidak lengkap, 6=perusahaan lebih bonafid, 7=direkomendasikan toko, 8=direkomendasikan tukang, 9=merek sebelumnya tidak ada garansi, 10=ada diskon/promosi, 11=direkomendasikan pemborong/kontraktor, 12=direkomendasikan orang sekitar, 13=merek lebih bergengsi, 14=lebih populer di kalangan kerabat, 15=iklannya lebih menarik, 16=display produk menarik, 17=materi visual promosi menarik, 18=produk sebelumnya tidak kuat/tahan lama, 19=diiklankan di TV, 98=Lainnya

### Q4d — Sejak kapan ganti merek
```
type:    select_one list_waktu_ganti
name:    q4d_waktu_ganti
relevant: ${q4c_sebelumnya} != ''
```

**Choices list_waktu_ganti:** 1=Di bawah 6 bulan lalu, 2=Di bawah 1 tahun lalu, 3=Di bawah 2 tahun lalu, 4=Di bawah 3 tahun lalu, 5=Di bawah 4 tahun lalu, 6=Lebih dari 4 tahun lalu

### Q4e — Pendorong pertama kali coba merek Q4a
```
type:    select_one list_alasan_gunakan
name:    q4e_pendorong_pertama
label:   Apa yang PALING mendorong Anda mencoba pertama kali Pipa PVC merek ${q4a_bumo}?
hint:    (SA)
required: yes
```

### Q5 — Merek terbaik
```
type:    select_one list_merek_pipa
name:    q5_terbaik
label:   Merek Pipa PVC apa yang menurut Anda merupakan MEREK TERBAIK?
hint:    TUNJUKKAN KARTU BANTU. Yang dimaksud merek terbaik adalah merek yang memberikan jaminan kualitas.
required: yes
```

### Q6a — Merek yang PALING direkomendasikan
```
type:    select_one list_merek_pipa
name:    q6a_rekomendasi
label:   Diantara merek PVC yang diketahui, merek Pipa PVC apa yang PALING Anda rekomendasikan untuk digunakan?
hint:    TUNJUKKAN KARTU BANTU
required: yes
```

### Q6a-1 — Alasan rekomendasikan
```
type:    select_multiple list_alasan_gunakan
name:    q6a1_alasan_rekomen
label:   Mengapa Anda paling merekomendasikan merek ${q6a_rekomendasi}?
hint:    PROBE: Apalagi? Apalagi? Mengapa mengatakan demikian? OE
relevant: ${q6a_rekomendasi} != ''
```

### Q6a-2 — Mengapa TIDAK rekomendasikan merek target (per area)
```
type:    select_multiple list_alasan_tidak_rekomen
name:    q6a2_tidak_rekomen
label:   Mengapa Anda TIDAK merekomendasikan merek [SEBUTKAN MEREK TARGET] untuk digunakan?
hint:    PROBE: Apalagi? Apalagi? Mengapa mengatakan demikian?
relevant:
  (Jabodetabek+Jabar): not(selected(${q6a_rekomendasi}, '7')) and [kondisi kota 1–7]
  (Jateng): not(selected(${q6a_rekomendasi}, '7')) and [kondisi kota 8–9]
  (Jatim): not(selected(${q6a_rekomendasi}, '7')) and [kondisi kota 10–11]
```

**Choices list_alasan_tidak_rekomen:** (19 versi negatif): 1=Barangnya sulit didapat, 2=Penjualnya tidak dekat, 3=Harganya mahal, 4=Kualitas tidak bagus, 5=Ukuran tidak lengkap, 6=Tidak bonafid, 7=Tidak direkomendasikan toko, 8=Tidak direkomendasikan tukang, 9=Tidak ada garansi, 10=Tidak ada diskon, 11=Tidak direkomendasikan kontraktor, 12=Tidak direkomendasikan orang sekitar, 13=Merek tidak bergengsi, 14=Tidak populer di kalangan kerabat, 15=Tidak tertarik iklannya, 16=Display produk tidak menarik, 17=Materi visual tidak menarik, 18=Produk tidak kuat, 19=Tidak diiklankan di TV, 98=Lainnya

### Q6b-1, Q6b-2, Q6c, Q6d — Brand funnel (pertimbangkan/tidak pertimbangkan)
*(Struktur identik Q6a-1 dan Q6a-2 — lihat dokumen asli untuk detail merek target per area)*

### Q7b, Q7c, Q7d — Alasan tidak gunakan Rucika (tanyakan jika tahu tapi tidak pakai)
```
[Q7b]
relevant: selected(${a1c_aided},'7') and not(selected(${q3_terakhir},'7'))

[Q7c]
relevant: selected(${q1_pernah},'7') and not(selected(${q2_satu_tahun},'7'))

[Q7d]
relevant: selected(${q1_pernah},'7') and not(selected(${q3_terakhir},'7'))
```

---

## 📝 BLOK 7: BRAND EQUITY PIPA PVC (Q8a–Q15b)

### Q8a — Brand proximity (seberapa dekat dengan merek) — Grid per merek
```
[Per merek yang ada di a1c_aided]
type:    select_one list_proximity
name:    q8a_[nama_merek]
label:   Seberapa dekat Anda dengan merek [NAMA MEREK] Pipa PVC?
hint:    TUNJUKKAN KARTU BANTU. ROTASIKAN MEREK mulai dari tanda [v].
relevant: selected(${a1c_aided}, '[kode_merek]')
```

**Choices list_proximity:** 1=Saya belum pernah tahu tentang merek ini sebelum hari ini, 2=Tahu namanya saja sebelumnya, 3=Tahu sedikit tentang merek itu tetapi belum pernah menggunakan, 4=Tahu banyak tentang merek itu tetapi belum pernah menggunakan, 5=Saya menggunakan/pernah menggunakan merek itu

Buat: q8a_alderon, q8a_intilon, q8a_lesso, q8a_maspion, q8a_power, q8a_pralon, q8a_rucika, q8a_trilliun, q8a_vinilon, q8a_wavin

### Q8b — Persepsi kualitas merek (skala 1–10) — Grid per merek
```
[Per merek yang ada di a1c_aided]
type:    select_one skala_10
name:    q8b_[nama_merek]
label:   Seberapa bagus kualitas dari merek [NAMA MEREK]?
hint:    Skala 1: Sangat tidak bagus — Skala 10: Sangat bagus
relevant: selected(${a1c_aided}, '[kode_merek]')
```
Buat: q8b_alderon ... q8b_wavin (10 field)

### Q8c — Persepsi harga merek — Grid per merek
```
[Per merek yang dipilih di q1_pernah]
type:    select_one list_persepsi_harga
name:    q8c_[nama_merek]
label:   Pernyataan mana yang paling tepat menggambarkan harga merek [NAMA MEREK]?
relevant: selected(${q1_pernah}, '[kode_merek]')
```

**Choices list_persepsi_harga:** 1=Harganya jauh lebih murah dibanding merek lain, 2=Harganya lebih murah dibanding merek lain, 3=Harganya wajar dibanding merek lain, 4=Harganya lebih mahal dibanding merek lain, 5=Harganya jauh lebih mahal dibanding merek lain

### Q9b — Tingkat kepentingan atribut (30 atribut × skala 1–10)
```
begin_group | grp_q9b | Tingkat Kepentingan Atribut Pipa PVC
appearance: field-list
hint: ⚠️ DP: ROTASIKAN ATRIBUT — mulai dari tanda [v]

[30 field select_one skala_10 — satu per atribut:]
q9b_tebal, q9b_kuat, q9b_tahan_lama, q9b_kualitas_teruji, q9b_varian_lengkap,
q9b_inovatif, q9b_bebas_timbal, q9b_ramah_lingkungan, q9b_produsen_terpercaya,
q9b_produsen_berpengalaman, q9b_mudah_pasang, q9b_harga_kualitas, q9b_harga_terjangkau,
q9b_ukuran_presisi, q9b_paling_direkomendasikan, q9b_tersedia_mana_mana,
q9b_merek_terkenal, q9b_generasi_ke_generasi, q9b_dipercaya_kenalan,
q9b_warisan_indonesia, q9b_dapat_diandalkan, q9b_pelopor, q9b_solusi_perpipaan,
q9b_modern, q9b_bergengsi, q9b_kualitas_dunia, q9b_cocok_kondisi_apapun,
q9b_cepat_kering, q9b_tidak_mudah_lepas, q9b_digunakan_setiap_rumah

end_group | grp_q9b
```

### Q10 — Penilaian merek BUMO terhadap 30 atribut (skala 1–10)
```
begin_group | grp_q10 | Penilaian Merek ${q4a_bumo} terhadap Atribut
hint: DP: ROTASIKAN ATRIBUT. Tanyakan untuk merek yang paling sering digunakan (Q4a).
appearance: field-list

[30 field select_one skala_10 — nama: q10_tebal, q10_kuat, dst. — identik Q9b]

end_group | grp_q10
```

### Q11 — Kepuasan overall terhadap merek Q4a
```
type:    select_one skala_10
name:    q11_kepuasan
label:   Secara keseluruhan seberapa puas Anda dengan merek ${q4a_bumo}?
hint:    TUNJUKKAN KARTU BANTU. Skala 1: sangat tidak puas — Skala 10: sangat puas
```

### Q12a — Kemungkinan pakai kembali merek Q4a
```
type:    select_one skala_10
name:    q12a_pakai_lagi
label:   Seberapa mungkin Anda untuk menggunakan kembali Pipa PVC merek ${q4a_bumo} di masa yang akan datang?
hint:    TUNJUKKAN KARTU BANTU
```

### Q12b — Kemungkinan pakai Rucika (untuk non-user Rucika)
```
type:    select_one skala_10
name:    q12b_pakai_rucika
label:   Seberapa mungkin Anda untuk menggunakan Pipa PVC merek RUCIKA di masa yang akan datang?
hint:    TUNJUKKAN KARTU BANTU
relevant: ${q4a_bumo} != '7'
```

### Q13 — NPS (kemungkinan rekomendasikan merek Q4a)
```
type:    select_one skala_0_10
name:    q13_nps
label:   Seberapa mungkin Anda untuk merekomendasikan Pipa PVC merek ${q4a_bumo} kepada teman/keluarga/kerabat?
hint:    Skala 0: sangat tidak mungkin — Skala 10: sangat mungkin
```

### Q14a — Asosiasi warna dengan merek
```
begin_group | grp_q14a | Asosiasi Warna Merek
hint: TUNJUKKAN KARTU WARNA. ROTASIKAN WARNA.

[5 pertanyaan select_multiple list_merek_pipa — satu per warna:]
q14a_biru_tua, q14a_biru_muda, q14a_merah, q14a_orange, q14a_hitam

end_group | grp_q14a
```

### Q14b — Asosiasi bentuk logo
```
begin_group | grp_q14b
[3 pertanyaan select_multiple list_merek_pipa — satu per bentuk logo:]
q14b_oval, q14b_wajik, q14b_kotak
end_group | grp_q14b
```

### Q14c — Brand image (30 atribut × pilih merek) 
```
begin_group | grp_q14c
hint: TUNJUKKAN KARTU BANTU. Untuk setiap pernyataan, responden pilih merek yang sesuai (bisa lebih dari 1).

[30 pertanyaan select_multiple list_merek_pipa_dengan_tt — nama:
q14c_tebal, q14c_kuat, q14c_tahan_lama, ... (30 field identik nama atribut Q9b)]

end_group | grp_q14c
```

**Choices list_merek_pipa_dengan_tt:** tambahkan 99=TT/TA ke list_merek_pipa

### Q15a — Brand personality (11 sifat × pilih merek)
```
begin_group | grp_q15a
[11 pertanyaan select_multiple list_merek_pipa_dengan_tt:]
q15a_tangguh, q15a_kuat, q15a_dapat_dipercaya, q15a_inovatif, q15a_ramah,
q15a_modern, q15a_ahli, q15a_asik, q15a_berjiwa_muda, q15a_petualang, q15a_gaya
end_group | grp_q15a
```

### Q15b — Ranking usia merek (ordering)
```
type:    text
name:    q15b_ranking_usia
label:   Mohon urutkan merek Pipa PVC berikut dari yang tertua hingga yang termuda.
hint:    TUNJUKKAN KARTU BANTU. (SA per posisi urutan)
```
> *Alternatif: buat 10 field select_one list_merek_pipa untuk posisi 1–10*

---

## 📝 BLOK 8: SLOGAN (Q16–Q24b + Q26)

Pola berulang untuk SETIAP slogan (ulangi untuk Q16, Q17, Q18, Q19, Q20, Q22, Q23):

```
[QXXa]
type:    select_one ya_tidak
name:    q[xx]a_pernah_dengar
label:   Apakah Anda pernah mendengar/membaca slogan "[TEKS SLOGAN]"?

[QXXb]
type:    select_one list_merek_pipa_dengan_tt
name:    q[xx]b_merek_slogan
label:   Untuk merek apa slogan tersebut?
relevant: ${q[xx]a_pernah_dengar} = '1'

[QXXc]
type:    select_one skala_10
name:    q[xx]c_kesesuaian
label:   Seberapa sesuai slogan tersebut untuk sebuah merek pipa?
hint:    TUNJUKKAN KARTU BANTU. Skala 1: sangat tidak sesuai — Skala 10: sangat sesuai
relevant: ${q[xx]a_pernah_dengar} = '1'
```

**Daftar slogan:**
- Q16: "Dimana air mengalir sampai jauh"
- Q17: "Solusi Total Sistem Perpipaan"
- Q18: "Kebanggaan Indonesia Kualitas Dunia"
- Q19: "Konsistensi Kemurnian Kualitas"
- Q20: "Pipa Putih Kualitas Dunia"
- Q22: "Pipa Kuat Tanpa Timbal"
- Q23: "Kuat dan Lentur"

### Q24a — Slogan paling sesuai
```
type:    select_one list_slogan
name:    q24a_slogan_terbaik
label:   Menurut Anda, manakah slogan yang paling sesuai untuk sebuah produk Pipa PVC?
hint:    TUNJUKKAN KARTU BANTU. (S)
```

**Choices list_slogan:** 1=Dimana air mengalir sampai jauh, 2=Solusi total sistem perpipaan, 3=Kebanggaan Indonesia Kualitas Dunia, 4=Konsistensi Kemurnian Kualitas, 5=Pipa Putih Kualitas Dunia, 6=Pipa Kuat Tanpa Timbal, 7=Kuat dan Lentur, 9=Tidak Tahu, 10=Tidak ada yang sesuai

### Q24b — Alasan pilih slogan terbaik
```
type:    text
name:    q24b_alasan_slogan
label:   Apa alasan Anda menyebutkan slogan tersebut paling sesuai untuk sebuah produk pipa PVC?
relevant: ${q24a_slogan_terbaik} != ''
```

### Q25a — Tipe pengambil keputusan produk pipa
```
type:    select_one list_tipe_pengambil
name:    q25a_tipe_pengambil
label:   Manakah pernyataan yang paling menggambarkan diri Anda dalam kaitannya dengan produk Pipa PVC?
hint:    TUNJUKKAN KARTU BANTU
```

**Choices list_tipe_pengambil:** 1=Saya selalu meminta saran orang yang lebih ahli, 2=Saya sendiri termasuk orang yang ahli, 3=Hampir semua merek pipa sama — beli yang sesuai anggaran, 4=Saya lebih suka pipa terbaik yang biasanya termahal

### Q25b — Cara menentukan merek yang digunakan
```
type:    select_one list_cara_tentukan_merek
name:    q25b_cara_tentukan
label:   Manakah pernyataan berikut yang paling menggambarkan Anda dalam pemilihan merek Pipa PVC?
hint:    TUNJUKKAN KARTU BANTU
```

**Choices list_cara_tentukan_merek:** 1=Saya menentukan sendiri merek, 2=Belum tentukan — minta rekomendasi anggota keluarga/teman, 3=Belum tentukan — minta rekomendasi tukang/mandor, 4=Belum tentukan — minta rekomendasi penjual/toko

### Q26 — Rucika dan Wavin satu merek?
```
type:    select_one ya_tidak
name:    q26_rucika_wavin_sama
label:   Menurut Anda, apakah RUCIKA dan WAVIN adalah merek yang sama?
```

---

## 📝 BLOK 9: PURCHASE HABIT PIPA PVC (P1–P7b)

### P1 — Kebiasaan membeli Pipa PVC
```
type:    select_one list_kebiasaan_beli_eu
name:    p1_kebiasaan_beli
label:   Bagaimana kebiasaan Anda saat membeli produk Pipa PVC?
hint:    TUNJUKKAN KARTU BANTU
```

**Choices list_kebiasaan_beli_eu:** 1=Saya sendiri ke toko, 2=Pasangan yang ke toko, 3=Anggota keluarga/teman yang ke toko, 4=Tukang/mandor yang ke toko, 5=Saya menghubungi toko untuk dikirim ke lokasi

### P2 — Alasan tidak jadi beli di toko
```
type:    select_multiple list_alasan_tidak_beli
name:    p2_alasan_tidak_beli
label:   Hal-hal apa yang dapat membuat Anda tidak jadi membeli merek Pipa PVC di toko tersebut?
hint:    TUNJUKKAN KARTU BANTU. PROBE: Apa lagi? Apa lagi?
```

**Choices list_alasan_tidak_beli:** 1=Merek tersebut tidak tersedia, 2=Terlalu mahal, 3=Memutuskan beli di tempat lain, 4=Tidak ada promosi menarik untuk merek yang diinginkan, 5=Merek tersedia tapi ukuran yang dicari tidak ada, 99=Lainnya

### P3 — Tindakan jika merek tidak tersedia
```
type:    select_multiple list_tindakan_tidak_tersedia
name:    p3_tindakan
label:   Ketika Anda membeli Pipa PVC namun merek yang Anda cari tidak tersedia di toko tersebut, apa yang Anda lakukan?
hint:    TUNJUKKAN KARTU BANTU. PROBE: Apa lagi?
```

**Choices list_tindakan_tidak_tersedia:** 1=Pergi ke toko lainnya, 2=Menunggu hingga barang tersedia kemudian kembali, 3=Membeli produk sejenis merek lain, 4=Membatalkan pembelian, 99=Lainnya

### P3a-1 — Pernah kehabisan stok merek Q4a
```
type:    select_one ya_tidak
name:    p3a1_kehabisan_stok_pipa
label:   Dalam 6 bulan terakhir, apakah Anda pernah tidak menemukan/kehabisan stok ketika akan membeli Pipa PVC merek ${q4a_bumo}?
```

### P3b-2 — Di mana kehabisan stok (hanya jika p3a1 = Ya)
```
type:    select_multiple list_tempat_beli_eu
name:    p3b2_tempat_kehabisan_pipa
label:   Di mana tempat Anda melakukan pembelian tetapi pernah kehabisan stok Pipa PVC merek ${q4a_bumo}?
relevant: ${p3a1_kehabisan_stok_pipa} = '1'
```

**Choices list_tempat_beli_eu:** 1=Toko bangunan dekat rumah, 2=Supermarket bangunan (Mitra10/BMJ/dll), 3=Online di E-Commerce (Tokopedia/Bukalapak/Shopee/dll), 4=Distributor merek tersebut, 99=Lainnya

### P4 — Promosi yang menarik
```
type:    select_multiple list_promosi_menarik_eu
name:    p4_promosi_menarik
label:   Promosi apa yang menurut Anda menarik ketika membeli Pipa PVC?
hint:    TUNJUKKAN KARTU BANTU
```

**Choices list_promosi_menarik_eu:** 1=Diskon/Potongan harga, 2=Insentif berupa barang/produk yang sama, 3=Insentif berupa hadiah

### P4a — Pernah ditawarkan promosi oleh sales toko
```
type:    select_one ya_tidak
name:    p4a_pernah_promo
label:   Apakah Anda pernah ditawarkan atau diberikan promosi pembelian produk dari merek Pipa PVC apapun oleh Sales Toko?
```

### P4b — Merek yang memberikan promosi (hanya jika p4a = Ya)
```
type:    select_multiple list_merek_pipa_lengkap
name:    p4b_merek_promo
label:   Merek Pipa PVC apa saja yang memberikan promosi tersebut?
relevant: ${p4a_pernah_promo} = '1'
```

**Choices list_merek_pipa_lengkap:** 1=Alderon, 2=Indra Sari, 3=Insar, 4=Intilon, 5=Invilon, 6=Lesso, 7=Maspion, 8=Multilon, 9=Power, 10=Pralon, 11=Rucika, 12=SLG, 13=Trilliun, 14=Vinilon, 15=Vinlon, 16=Wavin, 99=Lainnya

### P5 — Ukuran pipa yang pernah dibeli
```
type:    select_multiple list_ukuran_pipa
name:    p5_ukuran_dipakai
label:   Dari beberapa ukuran pipa di bawah ini, pipa PVC ukuran mana saja yang pernah Anda beli dan gunakan?
```

**Choices list_ukuran_pipa:** 1=½ inchi, 2=¾ inchi, 3=1 inchi, 4=1¼ inchi, 5=1½ inchi, 6=2 inchi, 7=2½ inchi, 8=3 inchi, 9=4 inchi, 10=5 inchi, 11=6 inchi, 99=Tidak tahu

### P6 — Persepsi harga (PSM — Van Westendorp)
```
Tanyakan untuk 3 ukuran: ½" AW, 4" D, 3" D
Masing-masing 4 field integer (Terlalu Murah, Murah, Mahal, Terlalu Mahal):

p6a_terlalu_murah_setengah, p6b_murah_setengah, p6c_mahal_setengah, p6d_terlalu_mahal_setengah
p6a_terlalu_murah_4in, p6b_murah_4in, p6c_mahal_4in, p6d_terlalu_mahal_4in
p6a_terlalu_murah_3in, p6b_murah_3in, p6c_mahal_3in, p6d_terlalu_mahal_3in

[Untuk pengguna Wavin/Rucika — jika selected(q1_pernah,'7') or selected(q1_pernah,'10')]
p6e_terlalu_murah_setengah_rucika, ... (format identik, suffix per merek)
```

> Semua field P6 adalah `select_one list_rentang_harga_[ukuran]` menggunakan kartu bantu harga yang tersedia di dokumen.

### P7a — Pernah mengalami kebocoran pipa
```
type:    select_one ya_tidak
name:    p7a_pernah_bocor
label:   Apakah Anda pernah mengalami kebocoran pipa?
```

### P7b — Merek pipa yang bocor
```
type:    select_one list_merek_pipa
name:    p7b_merek_bocor
label:   Apa merek pipa yang dipasang yang mengalami kebocoran tersebut?
hint:    (S) DP: Gunakan list merek pipa sebagai pilihan jawaban.
relevant: ${p7a_pernah_bocor} = '1'
```

---

## 📝 BLOK 10: FITTINGS/SAMBUNGAN PIPA PVC (V0–V14 + P3a-2 + P3b-2)

> **Bungkus dalam sub-group:**
```
begin_group | bagian_fittings | Bagian: Fittings/Sambungan Pipa PVC
relevant: selected(${s8c_renovasi_terakhir}, '2')
```

**Struktur identik dengan Pipa PVC (Q0–Q7d + P1–P7).** Perbedaan utama:
- Prefix variabel: `v` (bukan `q`)
- List merek: `list_merek_fittings` (Grest=1, Jaya=2, Power=3, Pralon=4, Rucika=5, SCG=6)
- Merek target semua area: Grest (kode 1), Jaya (kode 2), Rucika (kode 5)
- NPS field: `v10_nps` (skala 0–10)
- Ada V11 — skala setuju/tidak setuju (6 pernyataan × skala_10):
  ```
  v11_merek_sama_pipa, v11_saran_penjual, v11_saran_tukang, 
  v11_termahal_terbaik, v11_tidak_peduli_merek, v11_tidak_peduli_diskon
  ```
- Slogan fittings hanya 1: V13 "Sambung Menyambung Jadi Satu" (pola sama Q16–Q23)
- V14 — Slogan Rucika fittings (relevant: v4a = '5'):
  ```
  type:    select_one list_slogan_fittings
  name:    v14_slogan_rucika
  label:   Manakah slogan yang merupakan slogan Rucika (fittings)?
  relevant: ${v4a_bumo_fittings} = '5'
  ```
  Choices: 1=Sambung Menyambung Jadi Satu, 2=Dimana Air Mengalir Sampai Jauh, 9=Tidak Tahu
- Purchase habit fittings: P3a-2 dan P3b-2 (identik P3a-1 dan P3b-2 pipa)

```
end_group | bagian_fittings
```

---

## 📝 BLOK 11: LEM PIPA PVC (Y0–Z11c + P3a-3 + P3b-3)

> **Bungkus dalam sub-group:**
```
begin_group | bagian_lem | Bagian: Lem Pipa PVC
relevant: selected(${s8c_renovasi_terakhir}, '3')
```

**Struktur identik.** Perbedaan:
- Bagian Awareness: prefix `y` (Y0=ekspektasi, Y1a–Y1f=awareness grid)
- Bagian Usage: prefix `z` (Z1–Z11)
- List merek: `list_merek_lem` (Asahi=1, Isarplas=2, RUGlue=3, Tangit=4, Vinilon=5, Viplas=6)
- Merek target: RUGlue (kode 3) — untuk Z9 (kemungkinan pakai RUGlue)
- Slogan lem: Z11 "Rekat Sempurna" (pola sama Q16–Q23)
- Purchase habit lem: P3a-3 dan P3b-3

```
end_group | bagian_lem
```

---

## 📝 BLOK 12: EVALUASI IKLAN TVC (E1–E8) — 3 iklan

```
[DP: Rotasikan 3 iklan — Iklan A (Rucika), Iklan B (Power), Iklan C (Alderon)]
[Jangan tampilkan nama merek ke responden — tampilkan sebagai "Iklan A/B/C"]
```

Buat 3 group terpisah (iklan_a, iklan_b, iklan_c), masing-masing:
```
begin_group | iklan_[a/b/c] | Evaluasi Iklan [A/B/C]
hint: PUTAR VIDEO IKLAN. Jangan sebutkan nama merek.

e1_[a] → select_one ya_tidak | label: Apakah Anda pernah melihat iklan tersebut sebelumnya?
e2_[a] → select_one list_merek_pipa | relevant: e1='1' | label: Untuk merek apa iklan tersebut?
e3a_[a] → text | label: Apa pesan yang Anda tangkap dari iklan tersebut? (PROBE: Apalagi?)
e3b_[a] → text | label: Hal apa yang PALING Anda ingat dari iklan tersebut? (1 hal utama)
e3c_[a] → text | label: Hal apa LAGI yang Anda ingat dari iklan tersebut? (PROBE: Apa lagi?)

[begin_group grp_e5_[a] — appearance: field-list]
e5_mencoba_[a]    → select_one skala_10 | label: Membuat Anda ingin mencoba produknya
e5_baru_[a]       → select_one skala_10 | label: Memberitahukan sesuatu yang baru
e5_menghibur_[a]  → select_one skala_10 | label: Menghibur (entertaining)
e5_unik_[a]       → select_one skala_10 | label: Membuat Anda berpikir produk ini berbeda
e5_mudah_[a]      → select_one skala_10 | label: Jalan ceritanya mudah dimengerti
e5_kreatif_[a]    → select_one skala_10 | label: Iklan yang kreatif
e5_terpercaya_[a] → select_one skala_10 | label: Dapat dipercaya
[end_group grp_e5_[a]]

e4_[a]  → select_one skala_10 | label: Seberapa suka Anda dengan iklan tersebut? (hint: TUNJUKKAN KARTU BANTU)
e6_[a]  → select_one skala_10 | label: Setelah melihat iklan tersebut, seberapa ingin membeli Pipa PVC merek ...?
e7_[a]  → select_one skala_10 | relevant: e1='1' | label: Seberapa sering Anda pernah melihat iklan tersebut?
e8_[a]  → select_multiple list_media_tviklan | relevant: e1='1' | label: Di mana Anda pernah melihat iklan tersebut?

end_group | iklan_[a]
```

**Choices list_media_tviklan:** 1=Iklan di TV, 2=Facebook, 3=Instagram, 4=Youtube, 5=Portal berita

---

## 📝 BLOK 13: EVALUASI BANNER (F1–F4) — 3 banner

```
[DP: Rotasikan 3 banner Rucika — Banner A, B, C]
```

Buat 3 group (banner_a, banner_b, banner_c):
```
begin_group | banner_[a/b/c] | Evaluasi Banner [A/B/C]

f1_[a] → select_one ya_tidak | label: Apakah Anda pernah melihat iklan tersebut sebelumnya?
f2_[a] → select_multiple list_media_banner | relevant: f1='1' | label: Di mana Anda pernah melihat iklan tersebut?
f3_[a] → select_one skala_10 | label: Seberapa suka Anda dengan iklan tersebut?
f4_[a] → select_one skala_10 | label: Setelah melihat iklan tersebut, seberapa ingin membeli Pipa PVC merek Rucika?

end_group | banner_[a]
```

**Choices list_media_banner:** 1=Media cetak (Koran/Majalah), 2=Billboard di pinggir jalan, 3=Papan nama di toko bangunan, 4=Spanduk/Baliho di toko bangunan, 5=Spanduk/Baliho di pinggir jalan, 6=Facebook, 7=Instagram, 8=Youtube, 9=Portal berita, 10=Lainnya

---

## 📝 BLOK 14: MEDIA HABIT (M1–M12)

### M1 — Kegiatan media yang dilakukan + frekuensi
```
[M1a — kegiatan yang pernah dilakukan: select_multiple list_media_habit]
type:    select_multiple list_media_habit
name:    m1a_media_dilakukan
label:   Kegiatan apa saja yang pernah Anda lakukan dari kegiatan di bawah ini?

[M1b — frekuensi per kegiatan yang dipilih di M1a, buat per item:]
begin_group | grp_m1b | Frekuensi Media
  m1b_tv → select_one list_frekuensi_media | relevant: selected(m1a,'1') | label: Seberapa sering menonton TV Mainstream?
  m1b_radio → select_one list_frekuensi_media | relevant: selected(m1a,'2')
  m1b_koran → select_one list_frekuensi_media | relevant: selected(m1a,'3')
  m1b_majalah → select_one list_frekuensi_media | relevant: selected(m1a,'4')
  m1b_portal → select_one list_frekuensi_media | relevant: selected(m1a,'5')
  m1b_browsing → select_one list_frekuensi_media | relevant: selected(m1a,'6')
  m1b_blog → select_one list_frekuensi_media | relevant: selected(m1a,'7')
  m1b_sosmed_laptop → select_one list_frekuensi_media | relevant: selected(m1a,'8')
  m1b_sosmed_hp → select_one list_frekuensi_media | relevant: selected(m1a,'9')
  m1b_youtube → select_one list_frekuensi_media | relevant: selected(m1a,'10')
end_group | grp_m1b
```

**Choices list_media_habit:** 1=Menonton TV Mainstream, 2=Mendengarkan Radio, 3=Membaca surat kabar, 4=Membaca majalah/tabloid, 5=Mengakses portal berita online, 6=Browsing internet, 7=Mengunjungi blog, 8=Mengunjungi media sosial via laptop/komputer, 9=Mengunjungi media sosial via smartphone/tablet, 10=Mengakses Youtube

**Choices list_frekuensi_media:** 1=Beberapa kali dalam sehari, 2=Sekali sehari, 3=Beberapa kali seminggu, 4=Satu kali seminggu, 5=2–3 kali dalam sebulan, 6=Satu kali dalam sebulan, 7=Kurang dari satu kali sebulan

### M2 — Stasiun TV yang paling sering ditonton
```
type:    select_one list_stasiun_tv
name:    m2_stasiun_tv
relevant: selected(${m1a_media_dilakukan}, '1')
label:   Stasiun Televisi apakah yang paling sering Anda tonton?
```

**Choices list_stasiun_tv:** 1=RCTI, 2=SCTV, 3=INDOSIAR, 4=TRANS7, 5=TV ONE, 6=METRO TV, 7=GLOBAL TV, 8=MNC TV, 9=ANTV, 10=TRANS TV, 11=TVRI, 12=JAKTV, 13=NET TV, 14=KOMPAS TV, 15=ELSHINTA TV, 16=O CHANNEL, 98=Lainnya, 99=Tidak pernah menonton TV

### M3 — Provider TV berlangganan
```
type:    select_multiple list_provider_tv
name:    m3_provider_tv
relevant: selected(${m1a_media_dilakukan}, '1')
hint:    TUNJUKKAN KARTU BANTU
```

**Choices list_provider_tv:** 1=Indihome, 2=Indovision, 3=First Media, 4=MNC Play, 5=Bisnet Home, 6=TransVision, 7=CBN Fiber, 8=XL Home, 98=Lainnya, 99=Tidak ada/tidak berlangganan

### M4 — Media streaming berlangganan
```
type:    select_multiple list_streaming
name:    m4_streaming
relevant: selected(${m1a_media_dilakukan}, '1')
hint:    TUNJUKKAN KARTU BANTU
```

**Choices list_streaming:** 1=Netflix, 2=HBOGO, 3=Disney+, 4=MolaTV, 5=Vidio, 6=Viu, 7=Lionsgate Play, 8=Prime Video, 98=Lainnya, 99=Tidak ada/tidak berlangganan

### M5 — Jenis acara TV yang paling sering ditonton
```
type:    select_one list_acara_tv
name:    m5_acara_tv
relevant: selected(${m1a_media_dilakukan}, '1')
```

### M6 — Stasiun radio
```
type:    select_one list_stasiun_radio
name:    m6_stasiun_radio
relevant: selected(${m1a_media_dilakukan}, '2')
```

### M12 — Perhatian terhadap media informasi Pipa PVC (skala 1–10)
```
begin_group | grp_m12 | Perhatian terhadap Media Informasi Pipa PVC
hint: TUNJUKKAN KARTU BANTU. ROTASIKAN. Skala 1: tidak memperhatikan — 10: sangat memperhatikan.

[17 field select_one skala_10:]
m12_tv, m12_koran_majalah, m12_radio, m12_billboard, m12_papan_nama_toko,
m12_internet_website, m12_facebook, m12_instagram, m12_youtube, m12_twitter,
m12_aplikasi_online, m12_search_engine, m12_brosur, m12_transportasi_umum,
m12_spanduk_toko, m12_display_produk, m12_tempat_umum

end_group | grp_m12
```

---

## 📝 BLOK 15: MEDIA DIGITAL HABIT (MD1–MD26c)

### MD1 — Awareness + penggunaan media sosial (grid 4 kolom)
```
[Buat 4 set select_multiple — masing-masing satu kolom:]
md1a_diketahui    → select_multiple list_sosmed | label: Media sosial yang Anda ketahui?
md1b_3bulan       → select_multiple list_sosmed | label: Media sosial yang Anda akses dalam 3 BULAN TERAKHIR?
md1c_1minggu      → select_multiple list_sosmed | label: Media sosial yang Anda akses dalam 1 MINGGU TERAKHIR?
md1d_setiap_hari  → select_multiple list_sosmed | label: Media sosial yang Anda akses minimal 1 kali per hari?
```

**Choices list_sosmed:** 1=WhatsApp, 2=Line Messenger, 3=WeChat, 4=Facebook Messenger, 5=Facebook, 6=Instagram, 7=Twitter, 8=Youtube, 9=TikTok, 10=Pinterest, 11=Email, 12=Website, 99=Lainnya

### MD2 — Frekuensi akses media sosial
```
type:    select_one list_frekuensi_sosmed
name:    md2_frekuensi_sosmed
label:   Seberapa sering Anda mengakses media sosial ${md1c_1minggu}?
hint:    Sebutkan jawaban MD1c
```

**Choices list_frekuensi_sosmed:** 1=Sangat Jarang, 2=Jarang, 3=Agak Sering, 4=Sering, 5=Sangat Sering

### MD3a — Pernah belanja online
```
type:    select_one ya_tidak
name:    md3a_belanja_online
label:   Apakah Anda pernah berbelanja online menggunakan digital platform?
```

### MD3b — Barang yang biasanya dibeli online (jika md3a = Ya)
```
type:    select_multiple list_barang_online
name:    md3b_barang_online
relevant: ${md3a_belanja_online} = '1'
```

### MD4 — Portal berita online (jika akses portal)
```
type:    select_one list_portal_berita
name:    md4_portal_berita
relevant: selected(${m1a_media_dilakukan}, '5')
```

### MD5 — Informasi menarik di media sosial
```
type:    text
name:    md5_info_menarik
relevant: selected(${m1a_media_dilakukan}, '8') or selected(${m1a_media_dilakukan}, '9')
```

### MD6 — Kegiatan internet 1 minggu terakhir
```
type:    select_multiple list_kegiatan_internet
name:    md6_kegiatan_internet
hint:    TUNJUKKAN KARTU BANTU
```

### MD7 — Akun media sosial yang masih aktif
```
type:    select_multiple list_akun_aktif
name:    md7_akun_aktif
hint:    TUNJUKKAN KARTU BANTU
```

### MD8 — Pengaruh media sosial terhadap pencarian hal baru
```
begin_group | grp_md8 | Pengaruh Media Sosial
hint: TUNJUKKAN KARTU BANTU. Tanyakan untuk media sosial yang dimiliki di MD7.

[Per platform sosmed yang dipilih di md7 — relevant per kode:]
md8_facebook  → select_one skala_10 | relevant: selected(md7,'1')
md8_twitter   → select_one skala_10 | relevant: selected(md7,'2')
md8_instagram → select_one skala_10 | relevant: selected(md7,'3')
md8_linkedin  → select_one skala_10 | relevant: selected(md7,'4')
md8_line      → select_one skala_10 | relevant: selected(md7,'5')
md8_whatsapp  → select_one skala_10 | relevant: selected(md7,'6')
md8_youtube   → select_one skala_10 | relevant: selected(md7,'7')
md8_tiktok    → select_one skala_10 | relevant: selected(md7,'8')
md8_pinterest → select_one skala_10 | relevant: selected(md7,'9')

end_group | grp_md8
```

### MD9 — Pernah akses sosmed produk Pipa PVC (1 tahun terakhir)
```
type:    select_one ya_tidak
name:    md9_akses_sosmed_pipa
```

### MD10 — Awareness + favorit sosmed merek Pipa PVC (jika md9 = Ya)
```
[Struktur identik A1 (TOM + Spontan + Aided + Favorit 1 + Favorit 2)]
Merek sosmed:
1=wavinindonesia, 2=pralon.official, 3=vinilon.group, 
4=hidroponikbersamapower, 5=trilliun.official, 6=alderon.pipa, 99=Tidak tahu
relevant: ${md9_akses_sosmed_pipa} = '1'
```

### MD11 — Akses sosmed pipa per periode + BUMO
```
[4 set select_multiple — P1Y, P6M, P1M, BUMO]
relevant: ${md9_akses_sosmed_pipa} = '1'
```

### MD12 — NPS sosmed merek pipa (skala 0–10)
### MD13 — Konten yang paling sering diakses + tidak disukai
```
md13a → select_one list_konten | label: Konten yang paling sering diakses
md13b → select_multiple list_konten | label: Konten yang paling tidak disukai
```

**Choices list_konten:** 1=Podcast, 2=Talkshow, 3=Sitkom, 4=Bisnis info, 5=Tips & Tricks, 6=Kuis/Games/Challenge, 7=Do It Yourself (DIY), 8=Learning aplikasi produk, 9=Pengetahuan produk, 10=Komedi, 11=Project Reference, 12=Award, 13=Company Profile, 14=CSR, 15=Promo produk, 16=Info e-commerce, 17=Event, 18=Greetings, 99=Lainnya

### MD14 — Alasan suka konten (MD13a)
### MD15 — Alasan tidak suka konten (MD13b)

### MD16 — Pernah akses website produk Pipa PVC
```
type:    select_one ya_tidak
name:    md16_akses_website_pipa
```

### MD17 — Awareness + favorit website merek (identik MD10, jika md16 = Ya)
Merek website: 1=wavin, 2=pralon, 3=vinilon, 4=power, 5=trilliun, 6=alderon, 7=maspion, 99=Tidak tahu

### MD18 — Akses website per periode + BUMO (identik MD11)
### MD19 — NPS website merek (skala 0–10)
### MD20 — Konten website yang sering diakses + tidak disukai (identik MD13)
### MD21 — Alasan suka konten website (identik MD14)
### MD22 — Alasan tidak suka konten website (identik MD15)

### MD23–MD25 — Evaluasi konten YouTube (3 konten, rotasi)
```
[Buat 3 group: konten_a (Podcast Biru/Rucika), konten_b (Jam Pulang Kantor/Rucika), konten_c (Sketsa Vini/Vinilon)]

begin_group | konten_[a/b/c]
hint: PUTAR KONTEN YOUTUBE. Jangan sebutkan nama merek.

md23_[a] → select_one ya_tidak | label: Apakah Anda pernah melihat konten tersebut?
md24_[a] → select_one list_merek_pipa | relevant: md23='1' | label: Untuk merek apa konten tersebut?
md25_[a] → text | label: [INTERVIEWER: Konten ini dari merek Rucika/Vinilon] Hal apa yang PALING Anda ingat?

end_group | konten_[a]
```

### MD26a — Penilaian konten YouTube (9 konten × skala suka)
```
begin_group | grp_md26 | Penilaian Konten YouTube

[9 field select_one skala_10:]
md26a_podcast_biru, md26a_jam_pulang, md26a_diy, md26a_cerita_rucika,
md26a_installer_campaign, md26a_product_knowledge_wavin,
md26a_project_vini, md26a_vini_hacks, md26a_sketsa_vini

[Choices: Sangat Tidak Suka (1) sampai Sangat Suka (10)]

end_group | grp_md26
```

---

## 📝 PENUTUP GROUP KUESIONER UTAMA

```
end_group | kuesioner_utama
```

---

## 📦 DAFTAR LENGKAP CHOICES (Sheet `choices`)

| list_name | Isi lengkap |
|-----------|-------------|
| `list_merek_pipa` | 1=Alderon, 2=Intilon, 3=Lesso, 4=Maspion, 5=Power, 6=Pralon, 7=Rucika, 8=Trilliun, 9=Vinilon, 10=Wavin, 97=Lainnya, 98=Tidak ada, 99=Tidak tahu |
| `list_merek_pipa_dengan_tt` | Sama seperti list_merek_pipa + 99=TT/TA |
| `list_merek_fittings` | 1=Grest, 2=Jaya, 3=Power, 4=Pralon, 5=Rucika, 6=SCG, 97=Lainnya, 98=Tidak ada, 99=Tidak tahu |
| `list_merek_lem` | 1=Asahi, 2=Isarplas, 3=RUGlue, 4=Tangit, 5=Vinilon, 6=Viplas, 97=Lainnya, 98=Tidak ada, 99=Tidak tahu |
| `list_kota` | 1=Jakarta, 2=Bogor, 3=Depok, 4=Tangerang, 5=Bekasi, 6=Bandung, 7=Cirebon, 8=Semarang, 9=Tegal, 10=Surabaya, 11=Madiun |
| `list_material_bangunan` | 1=Pipa PVC/Pipa plastik, 2=Fittings/Sambungan Pipa PVC, 3=Lem Pipa PVC, 4=Semen, 5=Besi, 6=Seng, 7=Kayu, 8=Triplek/Plywood, 9=Genteng, 10=Cat, 11=Keramik, 12=Homogeneous/Granit Tile, 13=Batu Alam, 14=Papan Silikat, 15=Papan Gypsum, 16=Papan Semen, 17=Lainnya |
| `list_jenis_pipa_plastik` | 1=PVC, 2=PP-R, 4=HDPE, 5=MDPE, 6=PE-RT, 7=PVC-O, 98=Lainnya, 99=Tidak Tahu |
| `list_pengambil_keputusan` | 1=Saya sendiri, 2=Saya dan pasangan, 3=Saya dan Kontraktor/Mandor/Tukang, 4=Pasangan saya (STOP), 5=Anggota keluarga selain saya dan pasangan (STOP) |
| `list_gender` | 1=Pria, 2=Wanita |
| `list_range_usia` | 1=Di bawah 25 tahun, 2=25–29 tahun, 3=30–34 tahun, 4=35–39 tahun, 5=40–44 tahun, 6=45–49 tahun, 7=50–54 tahun, 8=55–59 tahun, 9=Di atas 60 tahun |
| `list_pendidikan` | 1=SD (STOP), 2=SMP, 3=SMA, 4=Diploma D1–D4, 5=S1, 6=S2, 7=S3 |
| `list_status_rumah` | 1=Milik sendiri, 2=Menempati rumah keluarga tanpa sewa, 3=Sewa dari orang lain |
| `list_waktu_renovasi` | 1=Kurang dari 3 bulan lalu, 2=3–12 bulan lalu, 3=Lebih dari 12 bulan lalu (STOP) |
| `list_pekerjaan` | 1–19 [lihat daftar di S7], 20=Pelajar/Mahasiswa (STOP), 21=Tidak bekerja (STOP) |
| `ya_tidak` | 1=Ya, 2=Tidak |
| `skala_10` | 1, 2, 3, 4, 5, 6, 7, 8, 9, 10 |
| `skala_0_10` | 0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10 |
| `list_sumber_tahu` | 1=TV, 2=Radio, 3=Media cetak, 4=Billboard, 5=Papan nama toko, 6=Baliho, 7=Facebook, 8=Instagram, 9=Youtube, 10=Portal berita, 11=Spanduk toko, 12=Rak produk, 13=Search engine, 14=Teman/keluarga, 15=Tukang/mandor, 16=Pemborong, 17=Lihat produk di toko, 18=Pameran konstruksi, 19=Seminar perusahaan, 20=Poster toko, 21=Stiker toko, 22=Contoh produk toko, 23=Iklan transportasi umum, 24=Iklan tempat makan, 25=TikTok, 26=Website merek, 27=Iklan mesin pencari, 28=Lainnya |
| `list_alasan_gunakan` | 1=Mudah didapat, 2=Penjual dekat rumah, 3=Harga terjangkau, 4=Kualitas bagus, 5=Ukuran lengkap, 6=Perusahaan bonafid, 7=Direkomendasikan toko, 8=Direkomendasikan tukang/pemborong, 9=Ada garansi, 10=Ada diskon/promosi, 11=Direkomendasikan kontraktor, 12=Direkomendasikan orang sekitar, 13=Merek bergengsi, 14=Populer di kalangan kerabat, 15=Tertarik iklannya, 16=Display produk menarik, 17=Materi visual promosi menarik, 18=Produk kuat dan tahan lama, 19=Diiklankan di TV, 98=Lainnya |
| `list_alasan_tidak_rekomen` | 1=Sulit didapat, 2=Penjual tidak dekat, 3=Harga mahal, 4=Kualitas tidak bagus, 5=Ukuran tidak lengkap, 6=Tidak bonafid, 7=Tidak direkomendasikan toko, 8=Tidak direkomendasikan tukang, 9=Tidak ada garansi, 10=Tidak ada diskon, 11=Tidak direkomendasikan kontraktor, 12=Tidak direkomendasikan orang sekitar, 13=Merek tidak bergengsi, 14=Tidak populer, 15=Tidak tertarik iklannya, 16=Display tidak menarik, 17=Materi visual tidak menarik, 18=Produk tidak kuat, 19=Tidak diiklankan di TV, 98=Lainnya |
| `list_alasan_ganti` | 1–19 [lihat detail Q4c1] + 98=Lainnya |
| `list_waktu_ganti` | 1=Di bawah 6 bulan lalu, 2=Di bawah 1 tahun lalu, 3=Di bawah 2 tahun lalu, 4=Di bawah 3 tahun lalu, 5=Di bawah 4 tahun lalu, 6=Lebih dari 4 tahun lalu |
| `list_proximity` | 1=Belum pernah tahu sebelum hari ini, 2=Tahu namanya saja, 3=Tahu sedikit belum pakai, 4=Tahu banyak belum pakai, 5=Pernah menggunakan |
| `list_persepsi_harga` | 1=Jauh lebih murah, 2=Lebih murah, 3=Wajar/sama, 4=Lebih mahal, 5=Jauh lebih mahal |
| `list_slogan` | 1=Dimana air mengalir sampai jauh, 2=Solusi total sistem perpipaan, 3=Kebanggaan Indonesia Kualitas Dunia, 4=Konsistensi Kemurnian Kualitas, 5=Pipa Putih Kualitas Dunia, 6=Pipa Kuat Tanpa Timbal, 7=Kuat dan Lentur, 9=Tidak Tahu, 10=Tidak ada yang sesuai |
| `list_tipe_pengambil` | 1=Minta saran ahli, 2=Saya sendiri ahli, 3=Semua merek sama, 4=Suka yang terbaik/termahal |
| `list_cara_tentukan_merek` | 1=Menentukan sendiri, 2=Belum tentukan — minta rekomendasi keluarga/teman, 3=Belum tentukan — minta rekomendasi tukang/mandor, 4=Belum tentukan — minta rekomendasi penjual/toko |
| `list_kebiasaan_beli_eu` | 1=Saya sendiri ke toko, 2=Pasangan ke toko, 3=Keluarga/teman ke toko, 4=Tukang/mandor ke toko, 5=Saya hubungi toko untuk dikirim |
| `list_alasan_tidak_beli` | 1=Merek tidak tersedia, 2=Terlalu mahal, 3=Beli di tempat lain, 4=Tidak ada promosi menarik, 5=Merek ada tapi ukuran tidak ada, 99=Lainnya |
| `list_tindakan_tidak_tersedia` | 1=Pergi ke toko lain, 2=Menunggu barang tersedia, 3=Beli merek lain, 4=Batalkan pembelian, 99=Lainnya |
| `list_tempat_beli_eu` | 1=Toko bangunan dekat rumah, 2=Supermarket bangunan, 3=Online E-Commerce, 4=Distributor merek, 99=Lainnya |
| `list_promosi_menarik_eu` | 1=Diskon/Potongan harga, 2=Insentif barang/produk sama, 3=Insentif hadiah |
| `list_ukuran_pipa` | 1=½ inchi, 2=¾ inchi, 3=1 inchi, 4=1¼ inchi, 5=1½ inchi, 6=2 inchi, 7=2½ inchi, 8=3 inchi, 9=4 inchi, 10=5 inchi, 11=6 inchi, 99=Tidak tahu |
| `list_media_habit` | 1=TV Mainstream, 2=Radio, 3=Surat kabar, 4=Majalah/tabloid, 5=Portal berita online, 6=Browsing internet, 7=Blog, 8=Sosmed via laptop/komputer, 9=Sosmed via smartphone/tablet, 10=Youtube |
| `list_frekuensi_media` | 1=Beberapa kali sehari, 2=Sekali sehari, 3=Beberapa kali seminggu, 4=Satu kali seminggu, 5=2–3 kali sebulan, 6=Satu kali sebulan, 7=Kurang dari satu kali sebulan |
| `list_sosmed` | 1=WhatsApp, 2=Line, 3=WeChat, 4=Facebook Messenger, 5=Facebook, 6=Instagram, 7=Twitter, 8=Youtube, 9=TikTok, 10=Pinterest, 11=Email, 12=Website, 99=Lainnya |
| `list_konten` | 1=Podcast, 2=Talkshow, 3=Sitkom, 4=Bisnis info, 5=Tips & Tricks, 6=Kuis/Games/Challenge, 7=DIY, 8=Learning aplikasi produk, 9=Pengetahuan produk, 10=Komedi, 11=Project Reference, 12=Award, 13=Company Profile, 14=CSR, 15=Promo produk, 16=Info e-commerce, 17=Event, 18=Greetings, 99=Lainnya |
| `list_media_tviklan` | 1=Iklan di TV, 2=Facebook, 3=Instagram, 4=Youtube, 5=Portal berita |
| `list_media_banner` | 1=Media cetak, 2=Billboard pinggir jalan, 3=Papan nama toko, 4=Spanduk/Baliho toko, 5=Spanduk/Baliho pinggir jalan, 6=Facebook, 7=Instagram, 8=Youtube, 9=Portal berita, 10=Lainnya |
| `list_slogan_fittings` | 1=Sambung Menyambung Jadi Satu, 2=Dimana Air Mengalir Sampai Jauh, 9=Tidak Tahu |

---

## ⚠️ ATURAN TAMBAHAN

1. **Nama variabel**: huruf kecil, underscore, max 64 karakter, tidak ada duplikat
2. **Tanda `.` dalam constraint**: merujuk pada nilai field itu sendiri
3. **Rotasi pertanyaan** (Q8a, Q9b, Q10, Q14, Q15, Q14a, Q14b, M12, evaluasi iklan/banner/konten): tambahkan di `hint`: "⚠️ ROTASIKAN — mulai dari tanda [v]"
4. **KARTU BANTU**: Semua instruksi "TUNJUKKAN KARTU BANTU" → kolom `hint`, BUKAN dijadikan baris note tersendiri
5. **KARTU BANTU TUNJUKKAN PHOTOCARD** (S8a, S8b, S8c): taruh di `hint`
6. **Instruksi INTERVIEWER** (seperti instruksi observasi SEC7): jadikan sebagai field dengan hint yang jelas
7. **PROBE**: Semua "PROBE: Apalagi?" → kolom `hint`
8. **DP Instructions** (instruksi untuk digital platform): jadikan `hint` atau `note` di awal bagian
9. **Tipe `start` dan `end`**: wajib ada di baris 1 dan 2 untuk timestamp otomatis KoboToolbox

---

## ✅ CHECKLIST VALIDASI WAJIB SEBELUM UPLOAD

- [ ] **S0** punya `constraint: . = '99'` dan `constraint_message` STOP
- [ ] **S1** punya `constraint: . = '2'` dan `constraint_message` STOP
- [ ] **S3** (tanggal lahir) punya `constraint: usia >= 25 and usia <= 60` dan `constraint_message` STOP
- [ ] **S3b** punya `constraint: . != '1'` dan `constraint_message` STOP
- [ ] **S5** punya `constraint: . != '3'` dan `constraint_message` STOP
- [ ] **S7** punya `constraint: . != '20' and . != '21'` dan `constraint_message` STOP
- [ ] **S8c** punya `constraint: selected(., '1')` dan `constraint_message` STOP
- [ ] **S9** punya `constraint: . = '1' or . = '2' or . = '3'` dan `constraint_message` STOP
- [ ] Field `calculate lolos_screening` ada SETELAH `end_group screening`
- [ ] Field `calculate skor_sec_total` dan `calculate sec_final` dan `calculate ses_lolos` ada
- [ ] `begin_group kuesioner_utama` punya `relevant: ${lolos_screening}='ya' and ${ses_lolos}='ya'`
- [ ] **S8a, S8b, S8c, S8d, S8e, S9** berada DI DALAM `begin_group kuesioner_utama`
- [ ] Semua bagian fittings dibungkus `relevant: selected(${s8c_renovasi_terakhir}, '2')`
- [ ] Semua bagian lem dibungkus `relevant: selected(${s8c_renovasi_terakhir}, '3')`
- [ ] Semua `list_name` di sheet survey ada pasangannya di sheet choices
- [ ] Tidak ada `name` duplikat di sheet survey
- [ ] Semua `begin_group` diakhiri `end_group`
- [ ] Syntax `${}` benar di semua `relevant`, `constraint`, `calculation`
- [ ] Kalkulasi SEC (skor_sec1 s/d sec_final) mengikuti tabel di dokumen kuesioner asli

---

## 🔄 PANDUAN WORKFLOW PEMBUATAN (Seksi per Seksi)

Karena kuesioner ini sangat panjang (~100+ pertanyaan), buat dalam urutan berikut:

**Sesi 1:** Informasi Responden + Screening (S0–S9) + kalkulasi SEC + gate lolos
**Sesi 2:** Awareness A1–A3
**Sesi 3:** Usage & Attitude Pipa PVC Q0–Q7d
**Sesi 4:** Brand Equity Q8a–Q15b
**Sesi 5:** Slogan Q16–Q26
**Sesi 6:** Purchase Habit Pipa PVC P1–P7b
**Sesi 7:** Fittings V0–V14 + Purchase Habit Fittings
**Sesi 8:** Lem Pipa PVC Y0–Z11c + Purchase Habit Lem
**Sesi 9:** Evaluasi Iklan TVC E1–E8 + Banner F1–F4
**Sesi 10:** Media Habit M1–M12 + Digital Habit MD1–MD26c
**Sesi 11:** Tutup semua group, validasi lengkap, periksa checklist

> ⚠️ Di akhir setiap sesi, minta AI untuk **verifikasi** apakah ada `begin_group` yang belum di-`end_group`, dan apakah ada field yang `name`-nya duplikat.
