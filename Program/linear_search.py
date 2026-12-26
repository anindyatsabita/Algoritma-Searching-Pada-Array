"""
Data Mahasiswa dengan Linear Search (Array berisi Dictionary)
Operasi : Insert, Search, Update, Delete, Sort berdasarkan NIM

Kebutuhan : pip install openpyxl
Jalankan  : python crud_linear_search_sederhana.py
"""
import os
from openpyxl import load_workbook

# File Excel dicari di folder yang sama dengan file program ini
FILE_EXCEL = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                          "dataset_prediksi_kelulusan.xlsx")


# Membaca file Excel menjadi array (list) yang berisi dictionary.
def muat_data(nama_file):
    baris = load_workbook(nama_file, data_only=True).active.values
    h = list(next(baris))  # baris pertama = nama kolom
    data = []
    for b in baris:
        data.append({
            "nim": str(b[h.index("NIM")]),
            "nama_mahasiswa": b[h.index("Nama_Mahasiswa")],
            "jam_organisasi_per_bulan": int(b[h.index("Jam_Organisasi_Per_Bulan")]),
            "persentase_kehadiran": int(b[h.index("Persentase_Kehadiran")]),
            "ipk_kelulusan": float(b[h.index("IPK_Kelulusan")]),
        })
    return data


def tampilkan(data):
    print(f"\n{'No':<4}{'NIM':<12}{'Nama':<22}{'Jam Org':>8}{'Hadir %':>9}{'IPK':>7}")
    for no, m in enumerate(data, start=1):
        print(f"{no:<4}{m['nim']:<12}{m['nama_mahasiswa']:<22}"
              f"{m['jam_organisasi_per_bulan']:>8}{m['persentase_kehadiran']:>9}"
              f"{m['ipk_kelulusan']:>7.2f}")
    print(f"Total: {len(data)} mahasiswa")


# ---------- LINEAR SEARCH ----------
# Mengecek elemen satu per satu dari awal. Hasil: indeks, atau -1 jika tidak ada.
def linear_search(data, nim):
    for i in range(len(data)):
        if data[i]["nim"] == nim:
            return i
    return -1


# ---------- INSERT ----------
def insert(data, nim, nama, jam, hadir, ipk):
    if not nim.isdigit():
        print("NIM harus berupa angka.")
    elif linear_search(data, nim) != -1:
        print("NIM sudah terdaftar.")
    else:
        data.append({"nim": nim, "nama_mahasiswa": nama,
                     "jam_organisasi_per_bulan": jam,
                     "persentase_kehadiran": hadir, "ipk_kelulusan": ipk})
        print("Data berhasil ditambahkan.")


# ---------- SEARCH ----------
def search(data, nim):
    i = linear_search(data, nim)
    if i == -1:
        print("NIM tidak ditemukan.")
    else:
        print(f"Ditemukan di indeks {i}:")
        tampilkan([data[i]])


# ---------- UPDATE ----------
def update(data, nim):
    i = linear_search(data, nim)
    if i == -1:
        print("NIM tidak ditemukan.")
        return
    m = data[i]
    print("Tekan Enter jika kolom tidak ingin diubah.")
    nama = input(f"Nama [{m['nama_mahasiswa']}]: ") or m["nama_mahasiswa"]
    jam = int(input(f"Jam organisasi [{m['jam_organisasi_per_bulan']}]: ")
              or m["jam_organisasi_per_bulan"])
    hadir = int(input(f"Kehadiran % [{m['persentase_kehadiran']}]: ")
                or m["persentase_kehadiran"])
    ipk = float(input(f"IPK [{m['ipk_kelulusan']}]: ").replace(",", ".")
                or m["ipk_kelulusan"])
    # Data baru diubah setelah semua input berhasil dibaca
    m["nama_mahasiswa"], m["jam_organisasi_per_bulan"] = nama, jam
    m["persentase_kehadiran"], m["ipk_kelulusan"] = hadir, ipk
    print("Data berhasil diubah.")


# ---------- DELETE ----------
def delete(data, nim):
    i = linear_search(data, nim)
    if i == -1:
        print("NIM tidak ditemukan.")
        return

    # Menampilkan data yang ditemukan, lalu meminta verifikasi pengguna
    print("Data yang akan dihapus: ")
    tampilkan([data[i]])
    konfirmasi = input("Yakin ingin menghapus data ini? (y/n): ").strip().lower()

    if konfirmasi in ("y", "ya", "yes"):
        dihapus = data.pop(i)
        print(f"Data {dihapus['nama_mahasiswa']} berhasil dihapus.")
    else:
        print("Penghapusan dibatalkan.")

        
# ---------- SORT (Insertion Sort, urut NIM dari kecil ke besar) ----------
def sort_by_nim(data):
    for i in range(1, len(data)):
        kunci = data[i]
        j = i - 1
        while j >= 0 and int(data[j]["nim"]) > int(kunci["nim"]):
            data[j + 1] = data[j]  # geser elemen yang lebih besar ke kanan
            j -= 1
        data[j + 1] = kunci
    print("Data berhasil diurutkan berdasarkan NIM.")


# ---------- MENU ----------
def main():
    data = muat_data(FILE_EXCEL)
    print(f"{len(data)} data mahasiswa berhasil dimuat.")

    while True:
        print("\n------- Menu yang Tersedia ------\n1. Tampilkan data \n2. Insert \n3. Search \n4. Update \n5. Delete \n6. Sort \n0. Keluar \n-------------")
        pilihan = input("Pilih menu: ")
        try:
            if pilihan == "1":
                tampilkan(data)
            elif pilihan == "2":
                insert(data,
                       input("NIM: ").strip(),
                       input("Nama: ").strip(),
                       int(input("Jam organisasi per bulan: ")),
                       int(input("Persentase kehadiran: ")),
                       float(input("IPK kelulusan: ").replace(",", ".")))
            elif pilihan == "3":
                search(data, input("NIM yang dicari: ").strip())
            elif pilihan == "4":
                update(data, input("NIM yang diubah: ").strip())
            elif pilihan == "5":
                delete(data, input("NIM yang dihapus: ").strip())
            elif pilihan == "6":
                sort_by_nim(data)
            elif pilihan == "0":
                break
            else:
                print("Pilihan tidak valid.")
        except ValueError:
            print("Input tidak valid: jam, kehadiran, dan IPK harus berupa angka.")


if __name__ == "__main__":
    main()
