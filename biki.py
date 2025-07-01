import tkinter as tk
from tkinter import messagebox
from tkinter import ttk
from datetime import datetime, timedelta
import mysql.connector

# Koneksi ke MySQL
db = mysql.connector.connect(
    host="localhost",
    user="root",       # Ganti dengan user MySQL Anda
    password="",       # Ganti dengan password Anda
    database="peminjaman"
)
cursor = db.cursor()

# ======================= FUNGSI =======================

def load_data():
    tree.delete(*tree.get_children())
    cursor.execute("SELECT nama, judul_buku, tanggal_pinjam, IFNULL(tanggal_kembali, '-') FROM buku")
    for row in cursor.fetchall():
        tree.insert("", "end", values=row)

def tambah_peminjaman():
    nama = entry_nama.get().strip()
    buku = entry_buku.get().strip()
    tanggal = entry_tanggal.get().strip()

    if not nama or not buku or not tanggal:
        messagebox.showerror("Input Salah", "Semua kolom harus diisi!")
        return

    try:
        datetime.strptime(tanggal, "%d-%m-%Y")
    except ValueError:
        messagebox.showerror("Format Tanggal Salah", "Gunakan format: DD-MM-YYYY")
        return

    # Simpan ke database
    sql = "INSERT INTO buku (nama, judul_buku, tanggal_pinjam, tanggal_kembali) VALUES (%s, %s, %s, NULL)"
    val = (nama, buku, tanggal)
    cursor.execute(sql, val)
    db.commit()

    load_data()
    entry_nama.delete(0, tk.END)
    entry_buku.delete(0, tk.END)
    entry_tanggal.delete(0, tk.END)

def hapus_data():
    selected_item = tree.selection()
    if not selected_item:
        messagebox.showwarning("Tidak Ada Pilihan", "Pilih data yang ingin dikembalikan.")
        return

    for item in selected_item:
        values = tree.item(item)["values"]
        if values[3] != "-":
            messagebox.showinfo("Sudah Dikembalikan", f"Buku '{values[1]}' sudah dikembalikan.")
            continue

        tanggal_kembali = datetime.today().strftime("%d-%m-%Y %H:%M")

        sql = """
            UPDATE buku 
            SET tanggal_kembali = %s 
            WHERE nama = %s AND judul_buku = %s AND tanggal_pinjam = %s AND tanggal_kembali IS NULL
        """
        val = (tanggal_kembali, values[0], values[1], values[2])
        cursor.execute(sql, val)
        db.commit()

        messagebox.showinfo("Buku Dikembalikan", f"Buku '{values[1]}' oleh {values[0]} dikembalikan pada {tanggal_kembali}.")
    load_data()

# ======================= GUI =======================

root = tk.Tk()
root.title("Aplikasi Peminjaman Buku")
root.geometry("700x450")

# Frame Input
frame_input = tk.Frame(root)
frame_input.pack(pady=10)

tk.Label(frame_input, text="Nama Peminjam").grid(row=0, column=0, sticky="e", padx=5, pady=5)
entry_nama = tk.Entry(frame_input, width=30)
entry_nama.grid(row=0, column=1, padx=5)

tk.Label(frame_input, text="Judul Buku").grid(row=1, column=0, sticky="e", padx=5, pady=5)
entry_buku = tk.Entry(frame_input, width=30)
entry_buku.grid(row=1, column=1, padx=5)

tk.Label(frame_input, text="Tanggal Pinjam").grid(row=2, column=0, sticky="e", padx=5, pady=5)
entry_tanggal = tk.Entry(frame_input, width=30)
entry_tanggal.grid(row=2, column=1, padx=5)

# Tombol
frame_btn = tk.Frame(root)
frame_btn.pack(pady=10)

btn_tambah = tk.Button(frame_btn, text="Pinjam Buku", width=20, command=tambah_peminjaman)
btn_tambah.grid(row=0, column=0, padx=10)

btn_hapus = tk.Button(frame_btn, text="Kembalikan Buku", width=20, command=hapus_data)
btn_hapus.grid(row=0, column=1, padx=10)

# Treeview / Tabel
tree_frame = tk.Frame(root)
tree_frame.pack(pady=10)

kolom = ("Nama", "Judul Buku", "Tanggal Pinjam", "Tanggal Kembali")
tree = ttk.Treeview(tree_frame, columns=kolom, show="headings")
for kol in kolom:
    tree.heading(kol, text=kol)
    tree.column(kol, width=160, anchor="center")
tree.pack()

# Load data saat aplikasi dibuka
load_data()

root.mainloop()