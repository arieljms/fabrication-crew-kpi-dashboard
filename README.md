# Kru Mana yang Tertinggal? Dashboard KPI Mingguan Kru Fabrikasi

Laporan KPI mingguan (Excel dan Power BI) untuk Fabrication Manager yang ingin tahu kru mana yang produktivitasnya turun, sejak kapan, dan berapa jam yang habis untuk rework.

> **Synthetic data, not company data.** Semua data hasil simulasi (seed 42). Perusahaan, kru, dan supervisornya fiktif.

![Dashboard Excel, minggu 22 Juni 2026](docs/excel_1_dashboard.png)

## Pertanyaan bisnis

Ada 6 kru dari 3 disiplin (pipe spool, structural steel, blasting dan painting), minggu ISO 1-26 tahun 2026.

| Pertanyaan | Jawaban singkat (dari data sintetis) |
|---|---|
| Kru mana di bawah target, dan sejak kapan? | **STR-2**: PF mingguan di bawah 0,95 terus sejak minggu 19 (4 Mei). Total 26 minggu masih 0,97, jadi angka total saja menyembunyikannya |
| Berapa jam hilang karena rework, dan siapa penyumbang terbesar? | **2.689,2 jam**. Terbesar STR-2 (696,1 jam), dan 390,5 jam di antaranya karena revisi gambar |
| Lembur menaikkan output, atau dibarengi rework? | **PIPE-1** lemburnya paling tinggi (16,0%, target 15%). Pada kru ini lembur dan rework naik bersama; pada seluruh kru tidak terlihat hubungan |
| Minggu mana yang perlu diperhatikan? | **Minggu libur.** Di minggu 12 (2 hari kerja) Plan Achievement hanya 42,5%, sedangkan PF tetap sekitar 1 |

## Temuan

Pola berikut **sengaja ditanam** oleh generator data. Yang ditunjukkan di sini adalah workbook dan dashboard berhasil mendeteksinya, bukan temuan tentang bengkel nyata.

- **STR-2 memburuk bertahap.** PF bulanan turun dari 1,01 (Januari) ke 0,91 (Mei) dan 0,89 (Juni), sementara Rework % naik dari 3,0% ke 12,1% (Juni).
- **Sepuluh kru-minggu dengan Rework % tertinggi semuanya STR-2**, puncaknya minggu 26 dengan 13,8%.
- **Alasan rework terbesar** adalah `WELD_REPAIR` (790,2 jam, 29,4%), lalu `COATING_DEFECT` (611,9 jam) dan `DRAWING_REV` (539,0 jam).
- **Lembur PIPE-1 naik di minggu sibuk** (23,3% pada Maret, 21,4% pada Mei). Korelasi OT % dan Rework % per minggu 0,87 untuk PIPE-1, tetapi -0,02 untuk semua kru (dihitung di notebook). Ini bukan bukti sebab-akibat.

## Definisi KPI

Output tiap disiplin beda satuan (diameter-inch, ton, m²), jadi tidak bisa dijumlah atau dibandingkan sebagai "unit per jam". Karena itu output diubah dulu menjadi **earned hours**: jam yang "seharusnya" dibutuhkan menurut norma.

| KPI | Rumus | Target |
|---|---|---|
| Earned Hours (EH) | output x norma jam per unit | - |
| Actual Hours (AH) | jam reguler + lembur | - |
| Performance Factor (PF) | EH ÷ AH | minimal 0,95 |
| Rework % | jam rework ÷ AH | maksimal 5% |
| Overtime % | jam lembur ÷ jam reguler | maksimal 15% |
| Attendance | jam reguler ÷ jam rencana | minimal 95% |
| Plan Achievement | EH ÷ Planned EH | minimal 100% |

- **Semua rasio dihitung dari jumlah** (ΣEH ÷ ΣAH), bukan rata-rata rasio mingguan.
- **Status warna:** hijau memenuhi target, kuning meleset sampai 10%, merah meleset lebih dari 10%. Untuk Rework % dan Overtime %, makin rendah makin baik.
- **Baris tanpa output** (1 baris) tidak diisi tebakan. Baris itu dikeluarkan dari PF dan Plan Achievement, tetapi tetap dihitung di KPI berbasis jam.

## Workbook Excel

[excel/kpi_workbook.xlsx](excel/kpi_workbook.xlsx) disusun oleh `src/build_excel.ps1` (otomasi Excel). Perlu Excel 365 atau 2021.

| Sheet | Fungsi |
|---|---|
| `README` | Tujuan, cara pakai, definisi KPI |
| `Raw` | Data mentah apa adanya |
| `Clean` | Hasil Power Query sebagai Table `tblLog`, plus kolom hitung |
| `Teams`, `Norms` | Tabel lookup dan sel bernama untuk target |
| `Pivot_Team` | PF, Rework %, OT % per kru per bulan, dengan slicer disiplin |
| `Pivot_Rework` | Jam rework per alasan dan kru, sumber grafik Pareto |
| `Dashboard` | Pilih minggu, lalu kartu KPI per kru, sparkline, dan 4 grafik |
| `Checks` | 7 uji data, semuanya `TRUE` |

Teknik yang dipakai: Power Query, Excel Table, `XLOOKUP`, `SUMIFS`, `LET`, PivotTable dengan Calculated Field, slicer, conditional formatting, data validation, sparkline.

![PF, Rework % dan OT % per kru per bulan](docs/excel_2_pivot_team.png)
![Jam rework per alasan dan kru](docs/excel_3_pivot_rework.png)
![Sheet Checks](docs/excel_4_checks.png)

## Dashboard Power BI

[dashboard/kpi_dashboard.pbix](dashboard/kpi_dashboard.pbix): tabel fakta `fact_weekly_log` dengan dimensi `dim_team`, `dim_date`, dan `dim_norm`, dari CSV bersih di `dashboard/data/`.

![Overview](docs/dashboard_1_overview.png)
![Perbandingan kru](docs/dashboard_2_team.png)
![Analisis rework](docs/dashboard_3_rework.png)
![Lembur dan kapasitas](docs/dashboard_4_overtime.png)

### Measure DAX

| Kelompok | Measure |
|---|---|
| Jam | `Actual Hours`, `Actual Hours (valid)`, `Planned Hours`, `Rework Hours`, `Earned Hours`, `Planned EH (valid)` |
| KPI | `PF`, `Rework %`, `OT %`, `Attendance`, `Plan Achievement`, `Rework Cum %` |
| Target | `Target PF`, `Target Rework %`, `Target OT %`, `Target Attendance`, `Target Plan Achievement`, `Tolerance` |
| Status dan warna | `... vs Target`, `Status ...`, `Color ...`, `Color ... Text` untuk PF, Rework, OT, Attendance, Plan |

Contoh inti:

```
Earned Hours =
SUMX(
    fact_weekly_log,
    fact_weekly_log[output_qty] * RELATED(dim_norm[norm_hours_per_unit])
)

Actual Hours (valid) = CALCULATE([Actual Hours], fact_weekly_log[has_output] = TRUE())

PF = DIVIDE([Earned Hours], [Actual Hours (valid)])
```

## Pengecekan silang

Angka yang sama dihitung tiga kali, dengan rumus Excel, DAX, dan pandas. Excel dan notebook membersihkan data mentah sendiri-sendiri. Power BI memakai CSV bersih keluaran notebook, jadi yang diuji di sana adalah rumusnya, bukan pembersihannya.

| Angka | Excel | Power BI | Notebook |
|---|---|---|---|
| Total jam rework, 26 minggu | 2.689,2 | 2.689,2 | 2.689,2 |
| Rework % STR-2, total | 6,7% | 6,7% | 6,7% |
| OT % PIPE-1, total | 16,0% | 16,0% | 16,0% |
| Rework % STR-2, minggu 26 | 13,8% | 13,8% | 13,8% |
| Jam rework STR-2, minggu 26 | 61,6 | 61,6 | 61,6 |

## Cara analisisnya

1. **Membuat data.** `src/generate_data.py` menulis 157 baris log, termasuk masalah yang sengaja disuntik: penulisan `team_id` tidak konsisten, angka berkoma desimal tersimpan sebagai teks, satu baris dobel, satu output kosong, dan satu lembur 10 kali lipat.
2. **Membersihkan data.** Power Query di Excel dan pandas di notebook, masing-masing dari CSV mentah. Hasil akhirnya 156 baris.
3. **Memverifikasi.** [notebooks/analysis.ipynb](notebooks/analysis.ipynb) membandingkan hasil bersih dengan `data/clean_reference/` dan menghitung angka acuan.

## Fakta dan asumsi

| Parameter | Nilai | Status |
|---|---|---|
| Jam kerja | 8 jam/hari, 5 hari/minggu | Fakta (ketentuan ketenagakerjaan Indonesia) |
| Batas lembur | 18 jam/minggu per orang | Fakta |
| Libur nasional dan cuti bersama 2026 | SKB 3 Menteri | Fakta |
| Produktivitas welder shop | 25-40 DI per welder per hari | Fakta (EPCLand) |
| Norma PIPE | 0,74 jam per DI (32,5 DI, 3 orang per welder) | **Asumsi** |
| Norma STRUCTURAL | 30 jam per ton | **Asumsi** |
| Norma PAINTING | 0,45 jam per m² | **Asumsi** |
| Target KPI dan toleransi 10% | lihat definisi KPI | **Asumsi** |
| Rework 2-8%, absen 2-6% | | **Asumsi** |

## Keterbatasan

- Data sintetis. Output dibangkitkan memakai norma yang sama dengan yang dipakai menghitung PF, jadi PF di sekitar 1 adalah hasil desain, bukan bukti bahwa normanya tepat.
- Korelasi lembur dan rework bukan bukti sebab-akibat.
- Tidak ada data biaya, data harian per orang, atau safety KPI.
- Grafik PF di Excel sengaja putus pada PIPE-1 minggu 13 (baris tanpa output). Sel sumbernya berisi `#N/A` supaya tidak digambar sebagai nol.
- Workbook dan file Power BI menyimpan alamat CSV di komputer pembuatnya. Untuk memuat ulang data di komputer lain, ubah alamat sumber datanya lebih dulu.

## Menjalankan ulang

Diuji dengan Python 3.14 di Windows.

```powershell
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt

python src/generate_data.py --seed 42
```

Lalu buka `notebooks/analysis.ipynb` dan pilih **Run All**. Untuk menyusun ulang workbook (perlu Excel terpasang):

```powershell
powershell -ExecutionPolicy Bypass -File src\build_excel.ps1
```

## Struktur folder

```
data/        CSV sintetis, versi bersih acuan, angka acuan
src/         generator data, penyusun workbook Excel
notebooks/   analysis.ipynb
excel/       kpi_workbook.xlsx
dashboard/   file Power BI, data CSV untuk Power BI, tema
docs/        screenshot Excel dan Power BI
```

## Sumber

- [Project Production Institute, Performance Factor](https://projectproduction.org/glossary/performance-factor/)
- [PMI, A summary measurement of engineering productivity](https://www.pmi.org/learning/library/performance-metrics-standardized-benchmarking-system-6532)
- [EPCLand, Pipe Fabrication Shops Guide](https://epcland.com/pipe-fabrication-shops-guide/)
- [L&E Global, working conditions in Indonesia](https://leglobal.law/countries/indonesia/employment-law/employment-law-overview-indonesia/working-conditions-in-indonesia/)
- [Setneg, SKB 3 Menteri libur 2026](https://www.setneg.go.id/baca/index/inilah_skb_3_menteri_libur_nasional_dan_cuti_bersama_2026)

## Proyek pendamping

[Di Mana Waktunya Hilang? Analisis Bottleneck Fabrikasi Pipe Spool](https://github.com/arieljms/fabrication-bottleneck-analysis)

---

Proyek portofolio oleh Ariel James, 2026.
