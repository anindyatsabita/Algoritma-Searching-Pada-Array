import math
import os
from datetime import datetime
from openpyxl import load_workbook

# File Excel dicari di folder yang sama dengan file program ini
FILE_EXCEL = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                          "dataset_isbn13.xlsx")


def muat_data(nama_file):
    # Membaca file Excel menjadi array (list) yang berisi dictionary.
    baris = load_workbook(nama_file, data_only=True).active.values
    h = list(next(baris))  # baris pertama = nama kolom
    data = []
    for b in baris:
        data.append({
            "book_id": int(b[h.index("book_id")]),
            "isbn": str(b[h.index("isbn")]),
            "title": b[h.index("title")],
            "authors": b[h.index("authors")],
            "publisher": b[h.index("publisher")],
            "publication_date": b[h.index("publication_date")].date(),  # datetime -> date
        })
    return data


def baca_tanggal(teks):
    # Mengubah teks 'YYYY-MM-DD' menjadi tipe date. ValueError jika formatnya salah.
    return datetime.strptime(teks.strip(), "%Y-%m-%d").date()


def potong(teks, panjang):
    # Memotong teks yang terlalu panjang agar tabel tetap rapi.
    return teks if len(teks) <= panjang else teks[:panjang - 3] + "..."


def tampilkan(data, batas=20):
    # Menampilkan tabel. Karena datanya ribuan, hanya 'batas' baris pertama yang dicetak.
    print(f"\n{'No':<4}{'Book ID':<8}{'ISBN':<14}{'Judul':<26}"
          f"{'Penulis':<18}{'Penerbit':<18}{'Terbit':<10}")
    for no, b in enumerate(data[:batas], start=1):
        print(f"{no:<4}{b['book_id']:<8}{b['isbn']:<14}{potong(b['title'], 24):<26}"
              f"{potong(b['authors'], 16):<18}{potong(b['publisher'], 16):<18}"
              f"{str(b['publication_date']):<10}")
    if len(data) > batas:
        print(f"... menampilkan {batas} dari {len(data)} buku")
    else:
        print(f"Total: {len(data)} buku")


def tampilkan_detail(b):
    # Menampilkan satu buku lengkap (judul tidak dipotong).
    print(f"  Book ID        : {b['book_id']}")
    print(f"  ISBN           : {b['isbn']}")
    print(f"  Judul          : {b['title']}")
    print(f"  Penulis        : {b['authors']}")
    print(f"  Penerbit       : {b['publisher']}")
    print(f"  Tanggal terbit : {b['publication_date']}")


# ---------- JUMP SEARCH ----------
def jump_search(data, isbn):
    n = len(data)
    if n == 0:
        return -1

    langkah = int(math.sqrt(n))   # ukuran blok / panjang lompatan
    awal = 0                      # batas kiri blok
    akhir = langkah               # batas kanan blok (tidak ikut)

    # Fase 1: lompat selama elemen terakhir blok masih LEBIH KECIL dari ISBN dicari
    while awal < n and data[min(akhir, n) - 1]["isbn"] < isbn:
        awal = akhir
        akhir += langkah

    # Fase 2: linear search di dalam blok [awal, akhir)
    for i in range(awal, min(akhir, n)):
        if data[i]["isbn"] == isbn:
            return i
    return -1


# ---------- SORT (Insertion Sort, urut ISBN dari kecil ke besar) ----------
def sort_by_isbn(data):
    # ISBN selalu 13 digit, jadi membandingkannya sebagai teks = membandingkan sebagai angka
    for i in range(1, len(data)):
        kunci = data[i]
        j = i - 1
        while j >= 0 and data[j]["isbn"] > kunci["isbn"]:
            data[j + 1] = data[j]  # geser elemen yang lebih besar ke kanan
            j -= 1
        data[j + 1] = kunci


# ---------- INSERT ----------
def book_id_terpakai(data, book_id):
    for b in data:
        if b["book_id"] == book_id:
            return True
    return False


def insert(data, book_id, isbn, title, authors, publisher, tanggal):
    if len(isbn) != 13 or not isbn.isdigit():
        print("ISBN harus berupa 13 digit angka.")
    elif jump_search(data, isbn) != -1:
        print("ISBN sudah terdaftar.")
    elif book_id_terpakai(data, book_id):
        print("Book ID sudah terdaftar.")
    else:
        data.append({"book_id": book_id, "isbn": isbn, "title": title,
                     "authors": authors, "publisher": publisher,
                     "publication_date": tanggal})
        sort_by_isbn(data)  # jaga agar data tetap terurut untuk Jump Search
        print("Data berhasil ditambahkan.")


# ---------- SEARCH ----------
def search(data, isbn):
    i = jump_search(data, isbn)
    if i == -1:
        print("ISBN tidak ditemukan.")
    else:
        print(f"Ditemukan di indeks {i}:")
        tampilkan_detail(data[i])


# ---------- UPDATE ----------
def update(data, isbn):
    i = jump_search(data, isbn)
    if i == -1:
        print("ISBN tidak ditemukan.")
        return
    b = data[i]
    print("Data saat ini:")
    tampilkan_detail(b)
    print("Tekan Enter jika kolom tidak ingin diubah.")
    title = input("Judul baru: ") or b["title"]
    authors = input("Penulis baru: ") or b["authors"]
    publisher = input("Penerbit baru: ") or b["publisher"]
    teks_tanggal = input("Tanggal terbit baru (YYYY-MM-DD): ")
    tanggal = baca_tanggal(teks_tanggal) if teks_tanggal else b["publication_date"]
    # Data baru diubah setelah semua input berhasil dibaca
    b["title"], b["authors"], b["publisher"] = title, authors, publisher
    b["publication_date"] = tanggal
    print("Data berhasil diubah.")


# ---------- DELETE (dengan konfirmasi) ----------
def delete(data, isbn):
    i = jump_search(data, isbn)
    if i == -1:
        print("ISBN tidak ditemukan.")
        return

    # Tampilkan data yang ditemukan, lalu minta verifikasi pengguna
    print("Data yang akan dihapus:")
    tampilkan_detail(data[i])
    konfirmasi = input("Yakin ingin menghapus data ini? (y/n): ").strip().lower()

    if konfirmasi in ("y", "ya"):
        dihapus = data.pop(i)
        print(f"Buku '{dihapus['title']}' berhasil dihapus.")
    else:
        print("Penghapusan dibatalkan.")


# ---------- MENU ----------
def main():
    data = muat_data(FILE_EXCEL)
    sort_by_isbn(data)  # pastikan syarat Jump Search terpenuhi
    print(f"{len(data)} data buku berhasil dimuat dan diurutkan berdasarkan ISBN.")

    while True:
        print("\n1. Tampilkan data   2. Insert   3. Search")
        print("4. Update           5. Delete   6. Sort   0. Keluar")
        pilihan = input("Pilih menu: ")
        try:
            if pilihan == "1":
                tampilkan(data)
            elif pilihan == "2":
                insert(data,
                       int(input("Book ID: ")),
                       input("ISBN (13 digit): ").strip(),
                       input("Judul: ").strip(),
                       input("Penulis: ").strip(),
                       input("Penerbit: ").strip(),
                       baca_tanggal(input("Tanggal terbit (YYYY-MM-DD): ")))
            elif pilihan == "3":
                search(data, input("ISBN yang dicari: ").strip())
            elif pilihan == "4":
                update(data, input("ISBN yang diubah: ").strip())
            elif pilihan == "5":
                delete(data, input("ISBN yang dihapus: ").strip())
            elif pilihan == "6":
                sort_by_isbn(data)
                print("Data berhasil diurutkan berdasarkan ISBN.")
            elif pilihan == "0":
                break
            else:
                print("Pilihan tidak valid.")
        except ValueError:
            print("Input tidak valid: Book ID harus berupa angka dan "
                  "tanggal harus berformat YYYY-MM-DD (contoh: 2023-09-05).")


if __name__ == "__main__":
    main()
