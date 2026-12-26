"""
PENTING : Binary Search hanya benar jika data TERURUT menaik berdasarkan ISBN.
          Program ini menjaga syarat itu:
            - data diurutkan saat dimuat dari Excel
            - setelah Insert, data diurutkan kembali
            - Delete tidak merusak urutan, dan Update tidak boleh mengubah ISBN
"""
import os
from datetime import datetime
from openpyxl import load_workbook

# File Excel dicari di folder yang sama dengan file program ini
FILE_EXCEL = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                          "dataset_isbn13.xlsx")


# Membaca file Excel menjadi array (list) yang berisi dictionary.
def muat_data(nama_file):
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


# Mengubah teks 'YYYY-MM-DD' menjadi tipe date. ValueError jika formatnya salah.
def baca_tanggal(teks):
    return datetime.strptime(teks.strip(), "%Y-%m-%d").date()


# Memotong teks yang terlalu panjang agar tabel tetap rapi.
def potong(teks, panjang):
    return teks if len(teks) <= panjang else teks[:panjang - 3] + "..."


def tampilkan(data, batas=20):
    #Menampilkan tabel. Karena datanya ribuan, hanya 'batas' baris pertama yang dicetak."""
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


# Menampilkan satu buku lengkap (judul tidak dipotong).
def tampilkan_detail(b):
    print(f"  Book ID        : {b['book_id']}")
    print(f"  ISBN           : {b['isbn']}")
    print(f"  Judul          : {b['title']}")
    print(f"  Penulis        : {b['authors']}")
    print(f"  Penerbit       : {b['publisher']}")
    print(f"  Tanggal terbit : {b['publication_date']}")


# ---------- BINARY SEARCH ----------
     # SYARAT: data sudah terurut menaik berdasarkan ISBN. 
     # Cek elemen tengah, lalu buang separuh bagian yang pasti tidak berisi ISBN itu. Hasil: indeks, atau -1 jika tidak ada.
def binary_search(data, isbn):
    low = 0
    high = len(data) - 1
    while low <= high:
        mid = (low + high) // 2
        if data[mid]["isbn"] == isbn:
            return mid                  # ketemu di tengah
        elif data[mid]["isbn"] < isbn:
            low = mid + 1               # ISBN dicari lebih besar -> cari di kanan
        else:
            high = mid - 1              # ISBN dicari lebih kecil -> cari di kiri
    return -1


# ---------- SORT (Insertion Sort, urut ISBN dari kecil ke besar) ----------
# ISBN selalu 13 digit, jadi membandingkannya sebagai teks = membandingkan sebagai angka
def sort_by_isbn(data):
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
    elif binary_search(data, isbn) != -1:
        print("ISBN sudah terdaftar.")
    elif book_id_terpakai(data, book_id):
        print("Book ID sudah terdaftar.")
    else:
        data.append({"book_id": book_id, "isbn": isbn, "title": title,
                     "authors": authors, "publisher": publisher,
                     "publication_date": tanggal})
        sort_by_isbn(data)  # jaga agar data tetap terurut untuk Binary Search
        print("Data berhasil ditambahkan.")


# ---------- SEARCH ----------
def search(data, isbn):
    i = binary_search(data, isbn)
    if i == -1:
        print("ISBN tidak ditemukan.")
    else:
        print(f"Ditemukan di indeks {i}:")
        tampilkan_detail(data[i])


# ---------- UPDATE ----------
def update(data, isbn):
    i = binary_search(data, isbn)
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
    i = binary_search(data, isbn)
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
    sort_by_isbn(data)  # pastikan syarat Binary Search terpenuhi
    print(f"{len(data)} data buku berhasil dimuat dan diurutkan berdasarkan ISBN.")

    while True:
        print("\n1. Tampilkan data \n2. Insert \n3. Search \n4. Update \n5. Delete \n6. Sort \n0. Keluar")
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
