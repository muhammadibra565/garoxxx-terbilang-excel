# Simpel donwload Add-in Terbilang Excel

| Rumus | Hasil |
|---|---|
| `=TERBILANG(1500)` | Seribu lima ratus rupiah |
| `=TERBILANG(1500,1)` | SERIBU LIMA RATUS RUPIAH |
| `=TERBILANG(1500,2)` | Seribu Lima Ratus Rupiah |

Jika Excel memakai format Indonesia, ganti koma dengan titik koma.

## Membuat file add-in (sekali saja)
1. Buka Excel kosong, tekan Alt+F11.
2. File > Import File, pilih `Terbilang.bas`.
3. Tekan Alt+Q, lalu Save As > Excel Add-In (.xlam), nama `Terbilang`.

## Memasang di komputer lain
1. Unduh `Terbilang.xlam`, simpan di folder tetap.
2. Windows: klik kanan file > Properties > centang Unblock.
3. Excel: File > Options > Add-ins > Go > Browse > pilih file > OK.

Hanya untuk Excel desktop. Tidak berjalan di Excel HP maupun Excel web.

## Unduh dan Kode Sumber
- [Unduh add-in (Terbilang.xlam)](https://github.com/muhammadibra565/ibra-terbilang-excel/raw/main/Terbilang.xlam)
- [Lihat kode VBA (Terbilang.bas)](https://github.com/muhammadibra565/ibra-terbilang-excel/blob/main/Terbilang.bas)
- [Lihat repositori di GitHub](https://github.com/muhammadibra565/ibra-terbilang-excel)
