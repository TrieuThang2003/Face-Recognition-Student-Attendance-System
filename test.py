############################################# IMPORTING ################################################
import tkinter as tk
from tkinter import ttk
from tkcalendar import DateEntry
from tkinter import messagebox as mess
import tkinter.simpledialog as tsd
import cv2
import os
import numpy as np
from PIL import Image
import datetime
import time
import sqlite3
from tkinter import END
import openpyxl
from tkinter import filedialog
import unicodedata
import glob
import subprocess
import json
from gtts import gTTS
import playsound
import threading
import hashlib
import sys

# ===================================================================
# BIẾN TOÀN CỤC
# ===================================================================
current_user = {"role": None, "full_name": None, "username": None}

window = None
clock  = None
datef  = None

# Widget chỉ dành cho Giảng viên
tv              = None
course_var      = None
course_dropdown = None
txt             = None
txt2            = None
message         = None
message1        = None

# ===================================================================
# KHỞI TẠO THƯ MỤC & DATABASE
# ===================================================================
for _d in ("Proof", "Dataset", "Models"):
    os.makedirs(_d, exist_ok=True)

def create_all_tables():
    conn = sqlite3.connect("students.db")
    c = conn.cursor()
    c.execute('''CREATE TABLE IF NOT EXISTS users (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    username TEXT UNIQUE NOT NULL,
                    password TEXT NOT NULL,
                    full_name TEXT NOT NULL,
                    role TEXT DEFAULT 'lecturer')''')
    c.execute('''CREATE TABLE IF NOT EXISTS students (
                    student_id TEXT PRIMARY KEY,
                    name TEXT NOT NULL)''')
    c.execute('''CREATE TABLE IF NOT EXISTS courses (
                    course_id TEXT PRIMARY KEY,
                    course_name TEXT NOT NULL)''')
    c.execute('''CREATE TABLE IF NOT EXISTS lecturer_courses (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    username TEXT NOT NULL,
                    course_id TEXT NOT NULL,
                    UNIQUE(username, course_id))''')
    c.execute('''CREATE TABLE IF NOT EXISTS attendance (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    student_id TEXT,
                    name TEXT,
                    course_id TEXT,
                    date TEXT,
                    time TEXT,
                    status TEXT DEFAULT 'Co mat')''')
    c.execute("PRAGMA table_info(attendance)")
    if 'status' not in [r[1] for r in c.fetchall()]:
        c.execute("ALTER TABLE attendance ADD COLUMN status TEXT DEFAULT 'Co mat'")
    admin_hash = hashlib.md5("admin123".encode()).hexdigest()
    c.execute("SELECT COUNT(*) FROM users WHERE username='admin'")
    if c.fetchone()[0] == 0:
        c.execute("INSERT INTO users (username,password,full_name,role) VALUES (?,?,?,?)",
                  ("admin", admin_hash, "Quan tri vien", "admin"))
    for cid, cname in [("IT001","Lap trinh Python"),("IT002","Co so du lieu"),
                        ("AI001","Tri tue nhan tao"),("WEB01","Lap trinh Web"),("ML001","Machine Learning")]:
        c.execute("INSERT OR IGNORE INTO courses (course_id,course_name) VALUES (?,?)", (cid, cname))
    conn.commit()
    conn.close()

create_all_tables()

# ===================================================================
# TIEN ICH CHUNG
# ===================================================================
def assure_path_exists(path):
    d = os.path.dirname(path)
    if d and not os.path.exists(d):
        os.makedirs(d)

def remove_accents(s):
    return ''.join(c for c in unicodedata.normalize('NFKD', s) if not unicodedata.combining(c))

def check_haarcascadefile():
    if not os.path.isfile("haarcascade_frontalface_default.xml"):
        mess.showerror('Thieu file', 'Khong tim thay haarcascade_frontalface_default.xml!')
        return False
    return True

def speak_vietnamese(text):
    def run():
        try:
            tts = gTTS(text=text, lang='vi', slow=False)
            tts.save("temp_tts.mp3")
            playsound.playsound("temp_tts.mp3")
            os.remove("temp_tts.mp3")
        except:
            pass
    threading.Thread(target=run, daemon=True).start()

def open_proof_folder():
    p = os.path.abspath("Proof")
    if os.name == 'nt':
        subprocess.Popen(f'explorer "{p}"')
    elif sys.platform == 'darwin':
        subprocess.Popen(['open', p])
    else:
        subprocess.Popen(['xdg-open', p])

def update_time():
    if clock:
        now = datetime.datetime.now()
        clock.config(text=now.strftime("%H:%M:%S"))
        datef.config(text=now.strftime("%d/%m/%Y"))
        clock.after(1000, update_time)

def _ttv_style():
    style = ttk.Style()
    style.theme_use('clam')
    style.configure("Treeview", background="#1e1e2e", foreground="white",
                    fieldbackground="#1e1e2e", font=("Arial",11), rowheight=36)
    style.configure("Treeview.Heading", background="#8e2de2", foreground="white",
                    font=("Montserrat",12,"bold"))
    style.configure("TNotebook",     background="#0f0f1e", borderwidth=0)
    style.configure("TNotebook.Tab", background="#16213e", foreground="#aaa",
                    font=("Montserrat",13,"bold"), padding=[22,10])
    style.map("TNotebook.Tab",
              background=[("selected","#8e2de2")],
              foreground=[("selected","white")])

# ===================================================================
# MAN HINH DANG NHAP
# ===================================================================
def login_screen():
    win = tk.Tk()
    win.title("DANG NHAP")
    win.geometry("780x720")
    win.configure(bg="#0f0f1e")
    win.resizable(False, False)

    tk.Label(win, text="HE THONG DIEM DANH AI",
             font=("Montserrat", 40, "bold"), fg="#00ff9d", bg="#0f0f1e").pack(pady=(80,10))
    tk.Label(win, text="Nhan dien khuon mat thong minh",
             font=("Arial", 17, "italic"), fg="#a0ffe0", bg="#0f0f1e").pack()

    frm = tk.Frame(win, bg="#0f0f1e")
    frm.pack(pady=50)

    def lbl(text, r):
        tk.Label(frm, text=text, font=("Arial",17,"bold"), fg="#00d4aa",
                 bg="#0f0f1e").grid(row=r, column=0, sticky="e", padx=(0,20), pady=22)

    lbl("Tai khoan:", 0)
    u_e = tk.Entry(frm, font=("Arial",17), width=30, bg="#1e1e2e", fg="white",
                   insertbackground="#00d4aa", relief="flat", bd=8, justify="center")
    u_e.grid(row=0, column=1, ipady=8)
    u_e.focus()

    lbl("Mat khau:", 1)
    p_e = tk.Entry(frm, font=("Arial",17), width=30, bg="#1e1e2e", fg="white",
                   insertbackground="#00d4aa", relief="flat", bd=8, justify="center", show="*")
    p_e.grid(row=1, column=1, ipady=8)

    err = tk.Label(win, text="", font=("Arial",13), fg="#ff7675", bg="#0f0f1e")
    err.pack()

    def check_login(event=None):
        u  = u_e.get().strip()
        ph = hashlib.md5(p_e.get().encode()).hexdigest()
        row = sqlite3.connect("students.db").execute(
            "SELECT full_name,role FROM users WHERE username=? AND password=?", (u,ph)).fetchone()
        if row:
            current_user.update(full_name=row[0], role=row[1], username=u)
            win.destroy()
            if current_user["role"] == "admin":
                create_admin_window()
            else:
                create_teacher_window()
        else:
            err.config(text="  Sai tai khoan hoac mat khau!")

    p_e.bind("<Return>", check_login)
    btn = tk.Button(frm, text="DANG NHAP", command=check_login,
                    font=("Montserrat",19,"bold"), fg="white", bg="#00b894",
                    relief="flat", cursor="hand2", height=2, width=26)
    btn.grid(row=2, column=0, columnspan=2, pady=45)
    btn.bind("<Enter>", lambda e: btn.config(bg="#00ff9d"))
    btn.bind("<Leave>", lambda e: btn.config(bg="#00b894"))

    tk.Label(win, text="Tai khoan mau:  admin  /  admin123",
             font=("Arial",12), fg="#74b9ff", bg="#0f0f1e").pack(side="bottom", pady=40)
    tk.Label(win, text="2025 - Do an Nhan dien khuon mat AI",
             font=("Arial",9), fg="#57606f", bg="#0f0f1e").pack(side="bottom")
    win.mainloop()

# ===================================================================
# ADMIN WINDOW (6 TABS)
# ===================================================================
def create_admin_window():
    global window, clock, datef
    BG = "#0f0f1e"; HDR = "#1a1a2e"; ACC = "#00ff9d"; ACC2 = "#8e2de2"

    window = tk.Tk()
    window.title("ADMIN - HE THONG DIEM DANH AI")
    window.state('zoomed')
    window.configure(bg=BG)
    _ttv_style()

    # HEADER
    hdr = tk.Frame(window, bg=HDR, height=110)
    hdr.pack(fill="x"); hdr.pack_propagate(False)

    tk.Label(hdr, text="BANG DIEU KHIEN QUAN TRI",
             font=("Montserrat",30,"bold"), fg=ACC, bg=HDR).place(x=40, y=18)
    tk.Label(hdr, text=f"ADMIN  |  {current_user['full_name']}",
             font=("Arial",15), fg="#fdcb6e", bg=HDR).place(x=45, y=72)

    tf = tk.Frame(hdr, bg=HDR); tf.place(relx=1.0, x=-300, y=15)
    clock = tk.Label(tf, font=("DS-Digital",38,"bold"), fg=ACC, bg=HDR); clock.pack()
    datef = tk.Label(tf, font=("Arial",15), fg="#a0ffe0", bg=HDR); datef.pack()
    update_time()

    tk.Button(hdr, text="Doi mat khau", command=change_pass,
              bg="#fdcb6e", fg="black", font=("Arial",11,"bold"),
              relief="flat", cursor="hand2", width=14).place(relx=1.0, x=-180, y=72, anchor="ne")
    tk.Button(hdr, text="THOAT", command=window.destroy,
              bg="#e17055", fg="white", font=("Arial",12,"bold"),
              relief="flat", cursor="hand2", width=10).place(relx=1.0, x=-30, y=65, anchor="ne")

    # NOTEBOOK
    nb = ttk.Notebook(window)
    nb.pack(fill="both", expand=True, padx=18, pady=12)

    tabs = [
        ("  Tong quan  ",      _build_admin_dashboard),
        ("  Giang vien ",      _build_lecturer_tab),
        ("  Mon hoc    ",      _build_course_tab),
        ("  Phan mon   ",      _build_assign_tab),
        ("  Sinh vien  ",      _build_student_tab),
        ("  Diem danh  ",      _build_admin_attendance_tab),
    ]
    for label, builder in tabs:
        frame = tk.Frame(nb, bg=BG)
        nb.add(frame, text=label)
        builder(frame, "#16213e", ACC, ACC2)

    window.mainloop()

# ──────────────────────────────────────────────────────────────────
# NOI DUNG TUNG TAB ADMIN
# ──────────────────────────────────────────────────────────────────
def _stat_card(parent, title, value_fn, color):
    f = tk.Frame(parent, bg=color, width=230, height=120)
    f.pack_propagate(False)
    tk.Label(f, text=title, font=("Arial",12,"bold"), fg="white", bg=color).pack(pady=(18,4))
    lbl = tk.Label(f, text="...", font=("Montserrat",34,"bold"), fg="white", bg=color)
    lbl.pack()
    def refresh():
        try: lbl.config(text=str(value_fn()))
        except: lbl.config(text="-")
    refresh()
    return f, refresh

def _build_admin_dashboard(parent, CARD, ACC, ACC2):
    BG = parent["bg"]
    tk.Label(parent, text="TONG QUAN HE THONG",
             font=("Montserrat",22,"bold"), fg=ACC, bg=BG).pack(pady=(25,15))

    card_row = tk.Frame(parent, bg=BG); card_row.pack(pady=10)
    today_str = datetime.date.today().strftime('%d-%m-%Y')
    refreshers = []
    for title, sql, color in [
        ("Tong sinh vien",    "SELECT COUNT(*) FROM students",                                "#6c5ce7"),
        ("Tong giang vien",   "SELECT COUNT(*) FROM users WHERE role='lecturer'",              "#00b894"),
        ("Tong mon hoc",      "SELECT COUNT(*) FROM courses",                                  "#0984e3"),
        ("Diem danh hom nay", f"SELECT COUNT(*) FROM attendance WHERE date='{today_str}'",     "#e17055"),
    ]:
        fn = (lambda s: lambda: sqlite3.connect("students.db").execute(s).fetchone()[0])(sql)
        c, ref = _stat_card(card_row, title, fn, color)
        c.pack(side="left", padx=18)
        refreshers.append(ref)

    tk.Button(parent, text="Lam moi thong ke", command=lambda: [r() for r in refreshers],
              bg=ACC2, fg="white", font=("Arial",13,"bold"),
              relief="flat", cursor="hand2", width=22, height=2).pack(pady=18)

    tk.Label(parent, text="20 BAN GHI DIEM DANH MOI NHAT",
             font=("Montserrat",14,"bold"), fg=ACC, bg=BG).pack(pady=(18,5))
    tf = tk.Frame(parent, bg=BG); tf.pack(fill="both", expand=True, padx=28, pady=8)
    cols = ('student_id','name','course','date','time','status')
    tree = ttk.Treeview(tf, columns=cols, show='headings')
    for col, w, h in [('student_id',120,'MSSV'),('name',240,'Ho ten'),('course',110,'Mon'),
                       ('date',110,'Ngay'),('time',90,'Gio'),('status',110,'Trang thai')]:
        tree.heading(col, text=h); tree.column(col, width=w, anchor='center')
    tree.pack(side="left", fill="both", expand=True)
    ttk.Scrollbar(tf, orient="vertical", command=tree.yview).pack(side="right", fill="y")

    def load_recent():
        for r in tree.get_children(): tree.delete(r)
        rows = sqlite3.connect("students.db").execute(
            "SELECT student_id,name,course_id,date,time,status FROM attendance ORDER BY id DESC LIMIT 20"
        ).fetchall()
        for r in rows:
            tag = "late" if r[5] == "Di muon" else "ok"
            tree.insert('','end', values=r, tags=(tag,))
        tree.tag_configure("late", foreground="#ff9500")
        tree.tag_configure("ok",   foreground="#00ff9d")
    load_recent()
    tk.Button(parent, text="Tai lai", command=load_recent,
              bg="#636e72", fg="white", font=("Arial",11), relief="flat", width=12).pack(pady=6)


def _build_lecturer_tab(parent, CARD, ACC, ACC2):
    BG = parent["bg"]

    # ── Tiêu đề ─────────────────────────────────────────────────────
    tk.Label(parent, text="QUAN LY TAI KHOAN GIANG VIEN",
             font=("Montserrat",20,"bold"), fg=ACC, bg=BG).pack(pady=(18,8))

    # ── Form nhập (cố định phía trên) ───────────────────────────────
    form_outer = tk.Frame(parent, bg="#1e2a3a", bd=1, relief="solid")
    form_outer.pack(fill="x", padx=28, pady=(0,10))

    tk.Label(form_outer, text="THEM GIANG VIEN MOI",
             font=("Arial",11,"bold"), fg="#fdcb6e", bg="#1e2a3a").grid(
             row=0, column=0, columnspan=6, pady=(10,6), padx=12, sticky="w")

    frm = tk.Frame(form_outer, bg="#1e2a3a"); frm.grid(row=1, column=0, padx=12, pady=(0,10))

    def lbl(t, c):
        tk.Label(frm, text=t, bg="#1e2a3a", fg="white",
                 font=("Arial",12,"bold")).grid(row=0, column=c, padx=(16,4), sticky="e")

    lbl("Tai khoan:", 0)
    e_u = tk.Entry(frm, width=16, font=("Arial",12), bg="#0f0f1e", fg="white",
                   insertbackground="white", relief="flat", bd=6)
    e_u.grid(row=0, column=1, padx=(0,16))

    lbl("Mat khau:", 2)
    e_p = tk.Entry(frm, width=16, font=("Arial",12), bg="#0f0f1e", fg="white",
                   insertbackground="white", relief="flat", bd=6, show="*")
    e_p.grid(row=0, column=3, padx=(0,16))

    lbl("Ho ten:", 4)
    e_n = tk.Entry(frm, width=26, font=("Arial",12), bg="#0f0f1e", fg="white",
                   insertbackground="white", relief="flat", bd=6)
    e_n.grid(row=0, column=5, padx=(0,16))

    # ── Bảng danh sách (phần còn lại) ───────────────────────────────
    tf = tk.Frame(parent, bg=BG); tf.pack(fill="both", expand=True, padx=28)

    tree = ttk.Treeview(tf, columns=("user","name","courses"), show="headings")
    tree.heading("user",    text="Tai khoan")
    tree.heading("name",    text="Ho ten")
    tree.heading("courses", text="So mon duoc phan")
    tree.column("user",    width=220)
    tree.column("name",    width=360)
    tree.column("courses", width=160, anchor="center")
    tree.pack(side="left", fill="both", expand=True)
    sb = ttk.Scrollbar(tf, orient="vertical", command=tree.yview)
    sb.pack(side="right", fill="y")
    tree.configure(yscrollcommand=sb.set)

    # ── Nút bấm (cố định phía dưới) ─────────────────────────────────
    bf = tk.Frame(parent, bg=BG); bf.pack(pady=12)

    def load():
        for i in tree.get_children(): tree.delete(i)
        conn = sqlite3.connect("students.db")
        rows = conn.execute(
            "SELECT username,full_name FROM users WHERE role='lecturer' ORDER BY full_name"
        ).fetchall()
        conn.close()
        if not rows:
            # Hiển thị placeholder khi chưa có GV nào
            tree.insert("", "end", values=("(Chua co giang vien nao)", "Dung nut 'Them GV' phia duoi", "—"))
            return
        conn = sqlite3.connect("students.db")
        for u, n in rows:
            cnt = conn.execute(
                "SELECT COUNT(*) FROM lecturer_courses WHERE username=?", (u,)
            ).fetchone()[0]
            tree.insert("", "end", values=(u, n, cnt))
        conn.close()

    def add():
        u = e_u.get().strip()
        p = e_p.get().strip()
        n = e_n.get().strip()
        if not u or not p or not n:
            mess.showwarning("Thieu thong tin",
                             "Vui long dien day du:\n• Tai khoan\n• Mat khau\n• Ho ten")
            return
        if len(p) < 4:
            mess.showwarning("Mat khau yeu", "Mat khau phai co it nhat 4 ky tu!")
            return
        try:
            conn = sqlite3.connect("students.db")
            conn.execute(
                "INSERT INTO users (username,password,full_name,role) VALUES (?,?,?,?)",
                (u, hashlib.md5(p.encode()).hexdigest(), n, "lecturer")
            )
            conn.commit(); conn.close()
            mess.showinfo("Thanh cong", f"Da them giang vien:\n  Ho ten : {n}\n  Tai khoan: {u}\n  Mat khau : {p}")
            e_u.delete(0, END); e_p.delete(0, END); e_n.delete(0, END)
            load()
        except sqlite3.IntegrityError:
            mess.showerror("Trung tai khoan", f"Tai khoan '{u}' da ton tai!\nVui long chon ten khac.")

    def delete():
        sel = tree.selection()
        if not sel:
            mess.showwarning("Chua chon", "Hay click chon mot giang vien trong bang!"); return
        vals = tree.item(sel[0], "values")
        if vals[0].startswith("("):   # placeholder row
            return
        u = vals[0]
        if mess.askyesno("Xac nhan xoa",
                          f"Xoa giang vien '{u}'?\n(Cac phan cong mon cua GV nay cung bi xoa)"):
            conn = sqlite3.connect("students.db")
            conn.execute("DELETE FROM users WHERE username=? AND role='lecturer'", (u,))
            conn.execute("DELETE FROM lecturer_courses WHERE username=?", (u,))
            conn.commit(); conn.close()
            mess.showinfo("Da xoa", f"Da xoa giang vien '{u}'")
            load()

    def reset_pass():
        sel = tree.selection()
        if not sel:
            mess.showwarning("Chua chon", "Hay click chon mot giang vien trong bang!"); return
        vals = tree.item(sel[0], "values")
        if vals[0].startswith("("): return
        u = vals[0]
        new_p = tsd.askstring("Dat lai mat khau",
                               f"Nhap mat khau moi cho giang vien '{u}':", show="*")
        if new_p:
            if len(new_p) < 4:
                mess.showwarning("Mat khau yeu", "Mat khau phai co it nhat 4 ky tu!"); return
            conn = sqlite3.connect("students.db")
            conn.execute("UPDATE users SET password=? WHERE username=?",
                         (hashlib.md5(new_p.encode()).hexdigest(), u))
            conn.commit(); conn.close()
            mess.showinfo("Thanh cong", f"Da dat lai mat khau cho '{u}'!")

    for txt_b, cmd, color, fc in [
        ("➕  Them GV",    add,        "#00d4aa", "white"),
        ("🗑  Xoa GV",     delete,     "#e74c3c", "white"),
        ("🔑  Dat lai MK", reset_pass, "#fdcb6e", "black"),
        ("🔄  Lam moi",    load,       "#636e72", "white"),
    ]:
        tk.Button(bf, text=txt_b, command=cmd, bg=color, fg=fc,
                  font=("Arial",12,"bold"), width=16, height=2,
                  relief="flat", cursor="hand2").pack(side="left", padx=10)

    load()


def _build_course_tab(parent, CARD, ACC, ACC2):
    BG = parent["bg"]
    tk.Label(parent, text="QUAN LY MON HOC",
             font=("Montserrat",20,"bold"), fg=ACC, bg=BG).pack(pady=(18,8))

    # Form nhập cố định phía trên
    form_outer = tk.Frame(parent, bg="#1e2a3a", bd=1, relief="solid")
    form_outer.pack(fill="x", padx=28, pady=(0,10))
    tk.Label(form_outer, text="THEM MON HOC MOI",
             font=("Arial",11,"bold"), fg="#fdcb6e", bg="#1e2a3a").grid(
             row=0, column=0, columnspan=6, pady=(10,6), padx=12, sticky="w")

    frm = tk.Frame(form_outer, bg="#1e2a3a"); frm.grid(row=1, column=0, padx=12, pady=(0,10))
    tk.Label(frm, text="Ma mon:", bg="#1e2a3a", fg="white",
             font=("Arial",12,"bold")).grid(row=0, column=0, padx=(0,6), sticky="e")
    e_id = tk.Entry(frm, width=14, font=("Arial",12), bg="#0f0f1e", fg="white",
                    insertbackground="white", relief="flat", bd=6)
    e_id.grid(row=0, column=1, padx=(0,20))
    tk.Label(frm, text="Ten mon:", bg="#1e2a3a", fg="white",
             font=("Arial",12,"bold")).grid(row=0, column=2, padx=(0,6), sticky="e")
    e_nm = tk.Entry(frm, width=48, font=("Arial",12), bg="#0f0f1e", fg="white",
                    insertbackground="white", relief="flat", bd=6)
    e_nm.grid(row=0, column=3, padx=(0,16))

    # Bảng danh sách
    tf = tk.Frame(parent, bg=BG); tf.pack(fill="both", expand=True, padx=28)
    tree = ttk.Treeview(tf, columns=("id","name","lecs"), show="headings")
    tree.heading("id",   text="Ma mon")
    tree.heading("name", text="Ten mon")
    tree.heading("lecs", text="Giang vien phu trach")
    tree.column("id",   width=140)
    tree.column("name", width=380)
    tree.column("lecs", width=300)
    tree.pack(side="left", fill="both", expand=True)
    sb = ttk.Scrollbar(tf, orient="vertical", command=tree.yview)
    sb.pack(side="right", fill="y")
    tree.configure(yscrollcommand=sb.set)

    # Nút bấm cố định phía dưới
    bf = tk.Frame(parent, bg=BG); bf.pack(pady=12)

    def load():
        for i in tree.get_children(): tree.delete(i)
        conn = sqlite3.connect("students.db")
        rows = conn.execute(
            "SELECT course_id,course_name FROM courses ORDER BY course_id"
        ).fetchall()
        if not rows:
            tree.insert("","end", values=("—","(Chua co mon hoc nao. Dung nut Them mon phia duoi)","—"))
            conn.close(); return
        for cid, cname in rows:
            lecs = conn.execute(
                """SELECT u.full_name FROM users u
                   JOIN lecturer_courses lc ON u.username=lc.username
                   WHERE lc.course_id=?""", (cid,)
            ).fetchall()
            lec_str = ", ".join(r[0] for r in lecs) if lecs else "Chua phan"
            tree.insert("","end", values=(cid, cname, lec_str))
        conn.close()

    def add():
        cid   = e_id.get().strip()
        cname = e_nm.get().strip()
        if not cid or not cname:
            mess.showwarning("Thieu thong tin", "Nhap day du Ma mon va Ten mon!"); return
        try:
            conn = sqlite3.connect("students.db")
            conn.execute("INSERT INTO courses (course_id,course_name) VALUES (?,?)", (cid, cname))
            conn.commit(); conn.close()
            e_id.delete(0, END); e_nm.delete(0, END)
            mess.showinfo("Thanh cong", f"Da them mon: {cname} ({cid})")
            load()
        except sqlite3.IntegrityError:
            mess.showerror("Trung ma", f"Ma mon '{cid}' da ton tai!")

    def delete():
        sel = tree.selection()
        if not sel:
            mess.showwarning("Chua chon", "Hay click chon mot mon trong bang!"); return
        vals = tree.item(sel[0], "values")
        if vals[0] == "—": return
        cid = vals[0]
        if mess.askyesno("Xac nhan xoa",
                          f"Xoa mon '{cid}'?\n(Phan cong GV cho mon nay cung bi xoa.\nDu lieu diem danh khong bi xoa.)"):
            conn = sqlite3.connect("students.db")
            conn.execute("DELETE FROM courses WHERE course_id=?", (cid,))
            conn.execute("DELETE FROM lecturer_courses WHERE course_id=?", (cid,))
            conn.commit(); conn.close()
            mess.showinfo("Da xoa", f"Da xoa mon '{cid}'")
            load()

    for txt_b, cmd, color in [
        ("➕  Them mon", add,    "#00cec9"),
        ("🗑  Xoa mon",  delete, "#e17055"),
        ("🔄  Lam moi",  load,   "#636e72"),
    ]:
        tk.Button(bf, text=txt_b, command=cmd, bg=color, fg="white",
                  font=("Arial",12,"bold"), width=16, height=2,
                  relief="flat", cursor="hand2").pack(side="left", padx=10)
    load()


def _build_assign_tab(parent, CARD, ACC, ACC2):
    BG = parent["bg"]
    tk.Label(parent, text="PHAN MON HOC CHO GIANG VIEN",
             font=("Montserrat",20,"bold"), fg=ACC, bg=BG).pack(pady=(18,8))

    # Form phân môn cố định phía trên
    form_outer = tk.Frame(parent, bg="#1e2a3a", bd=1, relief="solid")
    form_outer.pack(fill="x", padx=28, pady=(0,10))
    tk.Label(form_outer, text="PHAN MON MOI",
             font=("Arial",11,"bold"), fg="#fdcb6e", bg="#1e2a3a").pack(
             anchor="w", padx=14, pady=(10,4))

    frm = tk.Frame(form_outer, bg="#1e2a3a"); frm.pack(anchor="w", padx=14, pady=(0,12))

    tk.Label(frm, text="Giang vien:", bg="#1e2a3a", fg="white",
             font=("Arial",12,"bold")).grid(row=0, column=0, padx=(0,8), sticky="e")
    lec_var = tk.StringVar()
    lec_cb  = ttk.Combobox(frm, textvariable=lec_var, state="readonly",
                            width=30, font=("Arial",12))
    lec_cb.grid(row=0, column=1, padx=(0,24))

    tk.Label(frm, text="Mon hoc:", bg="#1e2a3a", fg="white",
             font=("Arial",12,"bold")).grid(row=0, column=2, padx=(0,8), sticky="e")
    crs_var = tk.StringVar()
    crs_cb  = ttk.Combobox(frm, textvariable=crs_var, state="readonly",
                            width=50, font=("Arial",12))
    crs_cb.grid(row=0, column=3, padx=(0,16))

    # Bảng hiển thị phân công hiện tại
    tf = tk.Frame(parent, bg=BG); tf.pack(fill="both", expand=True, padx=28)
    tree = ttk.Treeview(tf, columns=("lec","course"), show="headings")
    tree.heading("lec",    text="Giang vien")
    tree.heading("course", text="Mon hoc duoc phan")
    tree.column("lec",    width=320)
    tree.column("course", width=460)
    tree.pack(side="left", fill="both", expand=True)
    sb = ttk.Scrollbar(tf, orient="vertical", command=tree.yview)
    sb.pack(side="right", fill="y")
    tree.configure(yscrollcommand=sb.set)

    # Nút bấm cố định phía dưới
    bf = tk.Frame(parent, bg=BG); bf.pack(pady=12)

    def load():
        conn = sqlite3.connect("students.db")
        lecs = conn.execute(
            "SELECT username,full_name FROM users WHERE role='lecturer' ORDER BY full_name"
        ).fetchall()
        crs  = conn.execute(
            "SELECT course_id,course_name FROM courses ORDER BY course_id"
        ).fetchall()
        conn.close()

        lec_cb['values']  = [f"{r[0]} - {r[1]}" for r in lecs]
        crs_cb['values']  = [f"{r[0]} - {r[1]}" for r in crs]
        if not lec_cb['values']: lec_cb.set("(Chua co giang vien nao)")
        if not crs_cb['values']: crs_cb.set("(Chua co mon hoc nao)")

        for i in tree.get_children(): tree.delete(i)
        rows = sqlite3.connect("students.db").execute(
            """SELECT u.full_name, c.course_name
               FROM lecturer_courses lc
               JOIN users u    ON lc.username  = u.username
               JOIN courses c  ON lc.course_id = c.course_id
               ORDER BY u.full_name"""
        ).fetchall()
        if not rows:
            tree.insert("","end", values=("(Chua co phan cong nao)", "Dung nut 'Phan mon' phia duoi de tao"))
        else:
            for row in rows:
                tree.insert("","end", values=row)

    def assign():
        if not lec_var.get() or "(Chua" in lec_var.get():
            mess.showwarning("Chua chon", "Vui long chon giang vien!"); return
        if not crs_var.get() or "(Chua" in crs_var.get():
            mess.showwarning("Chua chon", "Vui long chon mon hoc!"); return
        u = lec_var.get().split(" - ")[0]
        c = crs_var.get().split(" - ")[0]
        try:
            conn = sqlite3.connect("students.db")
            conn.execute("INSERT INTO lecturer_courses (username,course_id) VALUES (?,?)", (u, c))
            conn.commit(); conn.close()
            mess.showinfo("Thanh cong", f"Da phan mon '{c}' cho '{u}'")
            load()
        except sqlite3.IntegrityError:
            mess.showinfo("Da co", "Giang vien nay da duoc phan mon nay roi!")

    def remove():
        sel = tree.selection()
        if not sel:
            mess.showwarning("Chua chon", "Hay click chon mot dong trong bang!"); return
        gv, mh = tree.item(sel[0], "values")
        if "(Chua" in gv: return
        if mess.askyesno("Xac nhan", f"Huy phan cong:\n  GV : {gv}\n  Mon: {mh}"):
            conn = sqlite3.connect("students.db")
            conn.execute(
                """DELETE FROM lecturer_courses
                   WHERE username=(SELECT username FROM users WHERE full_name=?)
                   AND course_id=(SELECT course_id FROM courses WHERE course_name=?)""",
                (gv, mh)
            )
            conn.commit(); conn.close()
            load()

    for txt_b, cmd, color in [
        ("🔗  Phan mon",      assign, "#00b894"),
        ("❌  Huy phan cong", remove, "#d63031"),
        ("🔄  Lam moi",       load,   "#636e72"),
    ]:
        tk.Button(bf, text=txt_b, command=cmd, bg=color, fg="white",
                  font=("Arial",12,"bold"), width=18, height=2,
                  relief="flat", cursor="hand2").pack(side="left", padx=10)
    load()


def _build_student_tab(parent, CARD, ACC, ACC2):
    BG = parent["bg"]
    tk.Label(parent, text="QUAN LY SINH VIEN",
             font=("Montserrat",20,"bold"), fg=ACC, bg=BG).pack(pady=(20,10))

    tf = tk.Frame(parent, bg=BG); tf.pack(fill="both", expand=True, padx=28)
    tree = ttk.Treeview(tf, columns=("id","name","cnt"), show="headings")
    tree.heading("id","MSSV"); tree.heading("name","Ho ten"); tree.heading("cnt","So lan diem danh")
    tree.column("id",width=160); tree.column("name",width=380); tree.column("cnt",width=160,anchor="center")
    tree.pack(side="left", fill="both", expand=True)
    ttk.Scrollbar(tf, orient="vertical", command=tree.yview).pack(side="right", fill="y")

    def load():
        for i in tree.get_children(): tree.delete(i)
        conn = sqlite3.connect("students.db")
        for sid,sname in conn.execute("SELECT student_id,name FROM students ORDER BY student_id"):
            cnt = conn.execute("SELECT COUNT(*) FROM attendance WHERE student_id=?",(sid,)).fetchone()[0]
            tree.insert("","end",values=(sid,sname,cnt))
        conn.close()

    def delete():
        sel = tree.selection()
        if not sel: mess.showwarning("Chua chon","Chon sinh vien!"); return
        sid,sname = tree.item(sel[0],"values")[:2]
        if not mess.askyesno("Xac nhan",f"Xoa sinh vien {sname} ({sid})?"): return
        conn = sqlite3.connect("students.db")
        try:
            conn.execute("DELETE FROM attendance WHERE student_id=?",(sid,))
            conn.execute("DELETE FROM students WHERE student_id=?",(sid,))
            conn.commit()
            for img in glob.glob(f"Dataset/*.{sid}.*.jpg"): os.remove(img)
            mess.showinfo("OK","Da xoa sinh vien!")
        except Exception as e:
            mess.showerror("Loi",str(e))
        finally:
            conn.close()
        load()

    bf = tk.Frame(parent, bg=BG); bf.pack(pady=10)
    tk.Button(bf,text="Xoa sinh vien",command=delete,bg="#e74c3c",fg="white",
              font=("Arial",12,"bold"),width=18,height=2,relief="flat").pack(side="left",padx=10)
    tk.Button(bf,text="Lam moi",command=load,bg="#636e72",fg="white",
              font=("Arial",12,"bold"),width=18,height=2,relief="flat").pack(side="left",padx=10)
    load()


def _build_admin_attendance_tab(parent, CARD, ACC, ACC2):
    BG = parent["bg"]
    tk.Label(parent, text="XEM & QUAN LY DIEM DANH",
             font=("Montserrat",20,"bold"), fg=ACC, bg=BG).pack(pady=(20,10))

    flt = tk.Frame(parent, bg=BG); flt.pack(fill="x", padx=28, pady=5)
    tk.Label(flt,text="Ngay:",bg=BG,fg="white",font=("Arial",13,"bold")).pack(side="left",padx=8)
    d_e = DateEntry(flt, width=12, background=ACC2, foreground='white', date_pattern='yyyy-mm-dd')
    d_e.pack(side="left", padx=8)
    tk.Label(flt,text="Mon:",bg=BG,fg="white",font=("Arial",13,"bold")).pack(side="left",padx=8)
    crs_flt_var = tk.StringVar()
    crs_flt_cb  = ttk.Combobox(flt,textvariable=crs_flt_var,state="readonly",width=35,font=("Arial",12))
    crs_flt_cb.pack(side="left", padx=8)

    def reload_filter():
        crs_flt_cb['values'] = ["Tat ca"] + [
            f"{r[0]} - {r[1]}" for r in sqlite3.connect("students.db")
            .execute("SELECT course_id,course_name FROM courses ORDER BY course_id").fetchall()]
        if crs_flt_cb['values']: crs_flt_cb.current(0)
    reload_filter()

    tf = tk.Frame(parent, bg=BG); tf.pack(fill="both", expand=True, padx=28, pady=8)
    cols = ('student_id','name','course','date','time','status')
    tree = ttk.Treeview(tf, columns=cols, show='headings')
    for col,w,h in [('student_id',130,'MSSV'),('name',250,'Ho ten'),('course',110,'Mon'),
                     ('date',110,'Ngay'),('time',90,'Gio'),('status',110,'Trang thai')]:
        tree.heading(col,text=h); tree.column(col,width=w,anchor='center')
    tree.pack(side="left", fill="both", expand=True)
    ttk.Scrollbar(tf, orient="vertical", command=tree.yview).pack(side="right", fill="y")

    def load_att():
        for r in tree.get_children(): tree.delete(r)
        sel_d = datetime.datetime.strptime(d_e.get(),'%Y-%m-%d').strftime('%d-%m-%Y')
        sel_c = crs_flt_var.get()
        conn  = sqlite3.connect("students.db")
        if sel_c and sel_c != "Tat ca":
            cid = sel_c.split(" - ")[0]
            rows = conn.execute("SELECT student_id,name,course_id,date,time,status FROM attendance WHERE date=? AND course_id=? ORDER BY time DESC",(sel_d,cid)).fetchall()
        else:
            rows = conn.execute("SELECT student_id,name,course_id,date,time,status FROM attendance WHERE date=? ORDER BY time DESC",(sel_d,)).fetchall()
        conn.close()
        for r in rows:
            tag = "late" if r[5] and "muon" in r[5].lower() else "ok"
            tree.insert('','end',values=r,tags=(tag,))
        tree.tag_configure("late",foreground="#ff9500")
        tree.tag_configure("ok",  foreground="#00ff9d")

    bf = tk.Frame(parent, bg=BG); bf.pack(pady=8)
    tk.Button(bf,text="Loc / Tim kiem",command=load_att,bg=ACC2,fg="white",
              font=("Arial",12,"bold"),width=16,height=2,relief="flat").pack(side="left",padx=10)
    tk.Button(bf,text="Xuat Excel",
              command=lambda: _export_excel_core(d_e.get(), crs_flt_var.get()),
              bg="#00b894",fg="white",font=("Arial",12,"bold"),width=16,height=2,relief="flat").pack(side="left",padx=10)
    load_att()


# ===================================================================
# BULK CAPTURE WINDOW - chụp ảnh hàng loạt
# ===================================================================
class BulkCaptureWindow:
    """Cửa sổ chụp ảnh lần lượt từng sinh viên trong danh sách."""

    PHOTOS_PER_STUDENT = 80   # số ảnh mỗi SV

    def __init__(self, parent, student_list, on_done=None):
        """
        student_list: [(mssv, name), ...]  — chỉ những SV chưa tồn tại trong DB
        on_done: callback gọi sau khi hoàn tất
        """
        self.parent       = parent
        self.students     = list(student_list)   # copy
        self.on_done      = on_done
        self.idx          = 0        # SV hiện tại
        self.phase        = "countdown"  # countdown | capturing | done
        self.countdown    = 3
        self.captured     = 0
        self.cam          = None
        self.detector     = cv2.CascadeClassifier("haarcascade_frontalface_default.xml")
        self.results      = []   # [(mssv,name,photos_taken,status)]

        self._build_ui()
        self._next_student()

    def _build_ui(self):
        self.win = tk.Toplevel(self.parent)
        self.win.title("CHUP ANH HANG LOAT")
        self.win.geometry("700x600")
        self.win.configure(bg="#0f0f1e")
        self.win.resizable(False, False)
        self.win.transient(self.parent)
        self.win.protocol("WM_DELETE_WINDOW", self._on_close)

        BG = "#0f0f1e"; ACC = "#00ff9d"; ACC2 = "#8e2de2"

        tk.Label(self.win, text="DANG KY SINH VIEN HANG LOAT",
                 font=("Montserrat",16,"bold"), fg=ACC, bg=BG).pack(pady=(18,4))

        # Thanh tiến độ tổng
        prog_f = tk.Frame(self.win, bg=BG); prog_f.pack(fill="x", padx=30, pady=(0,6))
        self.lbl_progress = tk.Label(prog_f, text="", font=("Arial",11),
                                     fg="#a0ffe0", bg=BG)
        self.lbl_progress.pack(anchor="w")
        self.prog_total = ttk.Progressbar(prog_f, length=640, mode="determinate")
        self.prog_total.pack(fill="x", pady=4)

        # Tên SV hiện tại
        self.lbl_name = tk.Label(self.win, text="",
                                  font=("Montserrat",22,"bold"), fg="#fdcb6e", bg=BG)
        self.lbl_name.pack(pady=(8,0))

        self.lbl_mssv = tk.Label(self.win, text="",
                                  font=("Arial",13), fg="#a0ffe0", bg=BG)
        self.lbl_mssv.pack()

        # Canvas hiển thị camera
        self.canvas = tk.Canvas(self.win, width=400, height=300, bg="black",
                                 highlightthickness=2, highlightbackground=ACC2)
        self.canvas.pack(pady=10)

        # Trạng thái + progress SV hiện tại
        self.lbl_status = tk.Label(self.win, text="",
                                    font=("Arial",13,"bold"), fg="#00ff9d", bg=BG)
        self.lbl_status.pack()

        self.prog_sv = ttk.Progressbar(self.win, length=400, mode="determinate",
                                        maximum=self.PHOTOS_PER_STUDENT)
        self.prog_sv.pack(pady=6)

        # Nút
        bf = tk.Frame(self.win, bg=BG); bf.pack(pady=8)
        self.btn_skip = tk.Button(bf, text="⏭  Bo qua SV nay",
                                   command=self._skip,
                                   bg="#fdcb6e", fg="black",
                                   font=("Arial",11,"bold"), width=18, height=2,
                                   relief="flat", cursor="hand2")
        self.btn_skip.pack(side="left", padx=12)
        tk.Button(bf, text="✖  Dung lai",
                  command=self._on_close,
                  bg="#636e72", fg="white",
                  font=("Arial",11,"bold"), width=14, height=2,
                  relief="flat", cursor="hand2").pack(side="left", padx=12)

    def _next_student(self):
        """Chuyển sang SV tiếp theo hoặc kết thúc."""
        if self.idx >= len(self.students):
            self._finish()
            return

        mssv, name = self.students[self.idx]
        total = len(self.students)

        self.lbl_name.config(text=name)
        self.lbl_mssv.config(text=f"MSSV: {mssv}   ({self.idx+1}/{total})")
        self.prog_total["maximum"] = total
        self.prog_total["value"]   = self.idx
        self.lbl_progress.config(
            text=f"Tong tien do: {self.idx}/{total} sinh vien hoan tat"
        )
        self.prog_sv["value"] = 0
        self.captured  = 0
        self.phase     = "countdown"
        self.countdown = 3

        # Mở camera
        if self.cam:
            self.cam.release()
        self.cam = cv2.VideoCapture(0)
        self._camera_loop()

    def _camera_loop(self):
        if not self.win.winfo_exists():
            return
        if self.cam is None or not self.cam.isOpened():
            return

        ret, frame = self.cam.read()
        if not ret:
            self.win.after(50, self._camera_loop)
            return

        frame = cv2.flip(frame, 1)
        mssv, name = self.students[self.idx]

        if self.phase == "countdown":
            # Hiện countdown lên ảnh
            cv2.putText(frame, f"Chuan bi: {self.countdown}",
                        (80, 160), cv2.FONT_HERSHEY_SIMPLEX, 3,
                        (0, 255, 255), 6)
            self.lbl_status.config(
                text=f"Chuan bi chup... {self.countdown}s", fg="#fdcb6e"
            )
            self._show_frame(frame)
            self.countdown -= 1
            if self.countdown < 0:
                self.phase = "capturing"
            self.win.after(1000, self._camera_loop)

        elif self.phase == "capturing":
            gray  = cv2.cvtColor(frame, cv2.COLOR_BGR2GRAY)
            faces = self.detector.detectMultiScale(gray, 1.3, 5)

            for (x, y, w, h) in faces:
                cv2.rectangle(frame, (x, y), (x+w, y+h), (0, 255, 0), 2)
                if self.captured < self.PHOTOS_PER_STUDENT:
                    self.captured += 1
                    cv2.imwrite(
                        f"Dataset/{name}.{mssv}.{self.captured}.jpg",
                        gray[y:y+h, x:x+w]
                    )

            pct = int(self.captured / self.PHOTOS_PER_STUDENT * 100)
            self.lbl_status.config(
                text=f"Dang chup: {self.captured}/{self.PHOTOS_PER_STUDENT} anh  ({pct}%)",
                fg="#00ff9d"
            )
            self.prog_sv["value"] = self.captured
            self._show_frame(frame)

            if self.captured >= self.PHOTOS_PER_STUDENT:
                self.phase = "done"
                # Lưu DB
                conn = sqlite3.connect("students.db")
                conn.execute(
                    "INSERT OR IGNORE INTO students (student_id,name) VALUES (?,?)",
                    (mssv, name)
                )
                conn.commit(); conn.close()
                self.results.append((mssv, name, self.captured, "Hoan tat"))
                self.idx += 1
                self.win.after(600, self._next_student)
                return

            self.win.after(80, self._camera_loop)

    def _show_frame(self, frame):
        """Hiển thị frame OpenCV lên Canvas Tkinter."""
        try:
            rgb   = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
            resized = cv2.resize(rgb, (400, 300))
            img   = Image.fromarray(resized)
            from PIL import ImageTk
            photo = ImageTk.PhotoImage(image=img)
            self.canvas.create_image(0, 0, anchor="nw", image=photo)
            self.canvas._photo = photo   # giữ tham chiếu
        except:
            pass

    def _skip(self):
        if self.idx >= len(self.students): return
        mssv, name = self.students[self.idx]
        self.results.append((mssv, name, self.captured, "Bo qua"))
        self.idx += 1
        self._next_student()

    def _finish(self):
        if self.cam:
            self.cam.release(); self.cam = None

        ok   = sum(1 for r in self.results if r[3] == "Hoan tat")
        skip = sum(1 for r in self.results if r[3] == "Bo qua")

        # Hiển thị kết quả
        self.canvas.delete("all")
        self.lbl_name.config(text="HOAN TAT!", fg="#00ff9d")
        self.lbl_mssv.config(text="")
        self.lbl_status.config(text=f"Hoan tat: {ok}  |  Bo qua: {skip}", fg="#a0ffe0")
        self.prog_total["value"] = len(self.students)
        self.btn_skip.config(state="disabled")

        msg = f"Da chup anh cho {ok} sinh vien.\nBo qua: {skip} sinh vien.\n\nNhan 'Luu Ho So' de train model!"
        mess.showinfo("Hoan tat chup anh", msg, parent=self.win)

        if self.on_done:
            self.on_done()
        self.win.destroy()

    def _on_close(self):
        if self.cam:
            self.cam.release(); self.cam = None
        if self.win.winfo_exists():
            self.win.destroy()


# ===================================================================
# TEACHER WINDOW
# ===================================================================
def create_teacher_window():
    global window, clock, datef, tv, course_var, course_dropdown, txt, txt2, message, message1
    BG = "#0f0f1e"; HDR = "#1a1a2e"; CARD = "#16213e"
    ACC = "#00d4aa"; ACC2 = "#8e2de2"; TEXT = "#ffffff"

    window = tk.Tk()
    window.title("HE THONG DIEM DANH AI - GIANG VIEN")
    window.state('zoomed')
    window.configure(bg=BG)
    _ttv_style()

    # HEADER
    hdr = tk.Frame(window, bg=HDR, height=110)
    hdr.pack(fill="x"); hdr.pack_propagate(False)

    tk.Label(hdr, text="HE THONG DIEM DANH SINH VIEN",
             font=("Montserrat",30,"bold"), fg="#00ff9d", bg=HDR).place(x=40, y=18)
    tk.Label(hdr, text=f"GIANG VIEN  |  {current_user['full_name']}",
             font=("Arial",15), fg="#a0ffe0", bg=HDR).place(x=45, y=72)

    tf2 = tk.Frame(hdr, bg=HDR); tf2.place(relx=1.0, x=-300, y=15)
    clock = tk.Label(tf2, font=("DS-Digital",38,"bold"), fg="#00ff9d", bg=HDR); clock.pack()
    datef = tk.Label(tf2, font=("Arial",15), fg="#a0ffe0", bg=HDR); datef.pack()
    update_time()

    # Menu nho goc phai
    mb = tk.Menubutton(hdr, text="=", relief="flat", bg=HDR, fg="#aaa",
                       font=("Arial",26,"bold"), cursor="hand2")
    mb.place(relx=1.0, x=-35, y=35, anchor="ne")
    m = tk.Menu(mb, tearoff=0, bg=HDR, fg="white", font=("Arial",12), activebackground=ACC2)
    mb["menu"] = m
    m.add_command(label="Mon hoc cua toi", command=view_my_courses)
    m.add_command(label="Doi mat khau",    command=change_pass)
    m.add_separator()
    m.add_command(label="Thoat",           command=window.destroy)

    # NOI DUNG CHINH
    content = tk.Frame(window, bg=BG)
    content.pack(fill="both", expand=True, padx=28, pady=18)

    left = tk.LabelFrame(content, text=" DIEM DANH SINH VIEN ",
                         font=("Montserrat",17,"bold"), bg=CARD, fg=ACC,
                         highlightbackground=ACC, highlightthickness=2)
    right = tk.LabelFrame(content, text=" DANG KY SINH VIEN MOI ",
                          font=("Montserrat",17,"bold"), bg=CARD, fg=ACC,
                          highlightbackground=ACC2, highlightthickness=2)
    left.grid(row=0, column=0, sticky="nsew", padx=(0,14))
    right.grid(row=0, column=1, sticky="nsew", padx=(14,0))
    content.grid_columnconfigure(0, weight=3)
    content.grid_columnconfigure(1, weight=2)
    content.grid_rowconfigure(0, weight=1)

    # TRAI - DIEM DANH
    top = tk.Frame(left, bg=CARD); top.pack(fill="x", padx=18, pady=14)
    tk.Label(top,text="Chon ngay:",font=("Montserrat",13,"bold"),bg=CARD,fg=TEXT).grid(row=0,column=0,padx=8)
    d_ent = DateEntry(top, width=12, background=ACC2, foreground='white',
                      font=("Arial",12), date_pattern='yyyy-mm-dd')
    d_ent.grid(row=0, column=1, padx=8)
    tk.Button(top, text="THONG KE",
              command=lambda: fetch_attendance_by_date(d_ent.get()),
              bg=ACC2, fg="white", font=("Montserrat",12,"bold"), width=13, height=2).grid(row=0,column=2,padx=8)
    tk.Button(top, text="XUAT EXCEL",
              command=lambda: export_to_excel(d_ent.get()),
              bg=ACC, fg="white", font=("Montserrat",12,"bold"), width=13, height=2).grid(row=0,column=3,padx=8)

    tk.Label(left,text="Mon hoc:",font=("Montserrat",13,"bold"),bg=CARD,fg=TEXT).pack(anchor="w",padx=18,pady=(8,4))
    course_var      = tk.StringVar()
    course_dropdown = ttk.Combobox(left, textvariable=course_var,
                                   font=("Arial",12), state='readonly', width=66)
    course_dropdown.pack(anchor="w", padx=18, pady=4)
    load_courses_to_dropdown()

    # Nut CONG TAC DIEM DANH
    def show_attendance_menu():
        mw = tk.Toplevel(window)
        mw.title("CONG TAC DIEM DANH")
        mw.geometry("500x520"); mw.configure(bg="#1a1a2e")
        mw.resizable(False,False); mw.transient(window); mw.grab_set()
        mw.geometry(f"+{window.winfo_screenwidth()//2-250}+{window.winfo_screenheight()//2-260}")

        tk.Label(mw, text="CONG TAC DIEM DANH",
                 font=("Montserrat",24,"bold"), fg="#00ff9d", bg="#1a1a2e").pack(pady=32)
        bf = tk.Frame(mw, bg="#1a1a2e"); bf.pack(expand=True, pady=8)

        for txt_b, late, bg_c in [("DUNG GIO", False, "#00d4aa"),
                                    ("DI MUON",  True,  "#ff9500"),
                                    ("XEM BANG CHUNG", None, "#e17055")]:
            def mk(l=late, w=mw):
                if l is None: w.destroy(); open_proof_folder()
                else: w.destroy(); TrackImages(late=l)
            tk.Button(bf, text=txt_b, command=mk,
                      font=("Montserrat",17,"bold"), fg="white", bg=bg_c,
                      width=22, height=3, cursor="hand2", relief="flat").pack(pady=7)

        tk.Button(mw, text="Dong", command=mw.destroy,
                  bg="#636e72", fg="white", font=("Arial",13,"bold"), width=18, height=2).pack(pady=18)

    tk.Button(left, text="CONG TAC\nDIEM DANH",
              command=show_attendance_menu,
              font=("Montserrat",26,"bold"), fg="white", bg=ACC2,
              width=24, height=3, relief="flat", cursor="hand2").pack(pady=18)

    # Treeview diem danh
    trf = tk.Frame(left, bg=CARD); trf.pack(fill="both", expand=True, padx=18, pady=12)
    tv = ttk.Treeview(trf, columns=('name','date','time','status'), show='headings')
    for col,w,h in [('name',280,'Ho ten'),('date',115,'Ngay'),('time',110,'Gio'),('status',120,'Trang thai')]:
        tv.heading(col,text=h); tv.column(col,width=w,anchor='center')
    tv.column('name', anchor='w')
    tv.pack(side="left", fill="both", expand=True)
    ttk.Scrollbar(trf, orient="vertical", command=tv.yview).pack(side="right", fill="y")

    # PHAI - NOTEBOOK 3 TABS
    nb_right = ttk.Notebook(right)
    nb_right.pack(fill="both", expand=True, padx=8, pady=8)

    tab_single = tk.Frame(nb_right, bg=CARD)
    tab_bulk   = tk.Frame(nb_right, bg=CARD)
    tab_manual = tk.Frame(nb_right, bg=CARD)
    nb_right.add(tab_single, text="  Dang ky 1 SV  ")
    nb_right.add(tab_bulk,   text="  Nhap Excel  ")
    nb_right.add(tab_manual, text="  Diem danh thu cong  ")

    # ── TAB 1: Đăng ký 1 SV ──────────────────────────────────────────
    frm = tk.Frame(tab_single, bg=CARD); frm.pack(pady=30, padx=30)

    tk.Label(frm, text="Ma so sinh vien", font=("Montserrat",14,"bold"),
             bg=CARD, fg=TEXT).grid(row=0, column=0, sticky="w", pady=10)
    txt = tk.Entry(frm, font=("Arial",13), width=38, bg="#1e1e2e", fg="white",
                   insertbackground="white", relief="flat", bd=10)
    txt.grid(row=1, column=0, pady=6)

    tk.Label(frm, text="Ho va ten", font=("Montserrat",14,"bold"),
             bg=CARD, fg=TEXT).grid(row=2, column=0, sticky="w", pady=10)
    txt2 = tk.Entry(frm, font=("Arial",13), width=38, bg="#1e1e2e", fg="white",
                    insertbackground="white", relief="flat", bd=10)
    txt2.grid(row=3, column=0, pady=6)

    message1 = tk.Label(frm, text="1) Nhap thong tin  2) Chup anh  3) Luu ho so",
                        font=("Arial",11), fg="#a0ffe0", bg=CARD)
    message1.grid(row=4, column=0, pady=18)

    bf_s = tk.Frame(frm, bg=CARD); bf_s.grid(row=5, column=0, pady=10)
    tk.Button(bf_s, text="CHUP ANH",  command=TakeImages,  bg=ACC2, fg="white",
              font=("Montserrat",12,"bold"), width=15, height=2).grid(row=0,column=0,padx=10)
    tk.Button(bf_s, text="LUU HO SO", command=TrainImages, bg=ACC,  fg="white",
              font=("Montserrat",12,"bold"), width=15, height=2).grid(row=0,column=1,padx=10)
    tk.Button(bf_s, text="XEM DANH SACH SINH VIEN", command=psw,
              bg="#2d3436", fg="white", font=("Montserrat",11,"bold"),
              width=32, height=2).grid(row=1, column=0, columnspan=2, pady=12)

    # ── TAB 2: Nhập Excel hàng loạt ──────────────────────────────────
    tk.Label(tab_bulk, text="NHAP SINH VIEN HANG LOAT TU EXCEL",
             font=("Montserrat",13,"bold"), fg="#fdcb6e", bg=CARD).pack(pady=(18,6))

    # Hướng dẫn định dạng
    guide_f = tk.Frame(tab_bulk, bg="#1e2a3a", bd=1, relief="solid")
    guide_f.pack(fill="x", padx=18, pady=(0,10))
    tk.Label(guide_f, text="Dinh dang file Excel / CSV yeu cau:",
             font=("Arial",10,"bold"), fg="#74b9ff", bg="#1e2a3a").pack(anchor="w", padx=12, pady=(8,2))
    tk.Label(guide_f, text="  Cot A: MSSV (10 chu so)     Cot B: Ho va ten     (dong 1 la tieu de, bo qua)",
             font=("Arial",10), fg="#a0ffe0", bg="#1e2a3a").pack(anchor="w", padx=12, pady=(0,8))

    # Bảng preview
    prev_f = tk.Frame(tab_bulk, bg=CARD)
    prev_f.pack(fill="both", expand=True, padx=18, pady=(0,6))

    prev_tree = ttk.Treeview(prev_f,
                              columns=("stt","mssv","name","status"),
                              show="headings", height=10)
    prev_tree.heading("stt",    text="#")
    prev_tree.heading("mssv",   text="MSSV")
    prev_tree.heading("name",   text="Ho ten")
    prev_tree.heading("status", text="Trang thai")
    prev_tree.column("stt",    width=40,  anchor="center")
    prev_tree.column("mssv",   width=130, anchor="center")
    prev_tree.column("name",   width=210)
    prev_tree.column("status", width=140, anchor="center")
    prev_tree.pack(side="left", fill="both", expand=True)
    ttk.Scrollbar(prev_f, orient="vertical", command=prev_tree.yview).pack(side="right", fill="y")

    bulk_status = tk.Label(tab_bulk, text="Chua chon file",
                           font=("Arial",11), fg="#a0ffe0", bg=CARD)
    bulk_status.pack(pady=4)

    # Lưu danh sách đã parse để dùng khi chụp ảnh
    bulk_list = []   # [(mssv, name), ...]

    def browse_excel():
        nonlocal bulk_list
        path = filedialog.askopenfilename(
            title="Chon file Excel hoac CSV",
            filetypes=[("Excel/CSV", "*.xlsx *.xls *.csv"), ("All", "*.*")]
        )
        if not path:
            return

        # Đọc file
        rows_raw = []
        try:
            if path.lower().endswith(".csv"):
                import csv as _csv
                with open(path, encoding="utf-8-sig", errors="ignore") as f:
                    reader = _csv.reader(f)
                    rows_raw = list(reader)
            else:
                wb = openpyxl.load_workbook(path, data_only=True)
                ws = wb.active
                rows_raw = [[str(c.value or "").strip() for c in row] for row in ws.iter_rows()]
        except Exception as e:
            mess.showerror("Loi doc file", str(e)); return

        # Parse: bỏ dòng đầu (header), lấy cột 0=MSSV, cột 1=Tên
        for i in prev_tree.get_children(): prev_tree.delete(i)
        bulk_list.clear()
        ok = skip = dup = 0

        conn = sqlite3.connect("students.db")
        for idx, row in enumerate(rows_raw[1:], start=1):   # bỏ dòng header
            if len(row) < 2: continue
            mssv = str(row[0]).strip().zfill(10) if row[0] else ""
            name = remove_accents(str(row[1]).strip())

            if not mssv.isdigit() or len(mssv) != 10 or not name:
                prev_tree.insert("","end", values=(idx, mssv or "?", name or "?", "Sai dinh dang"),
                                  tags=("err",))
                skip += 1
                continue

            existing = conn.execute(
                "SELECT 1 FROM students WHERE student_id=?", (mssv,)
            ).fetchone()
            if existing:
                prev_tree.insert("","end", values=(idx, mssv, name, "Da ton tai"),
                                  tags=("dup",))
                dup += 1
                continue

            prev_tree.insert("","end", values=(idx, mssv, name, "San sang"),
                              tags=("ok",))
            bulk_list.append((mssv, name))
            ok += 1

        conn.close()
        prev_tree.tag_configure("ok",  foreground="#00ff9d")
        prev_tree.tag_configure("dup", foreground="#fdcb6e")
        prev_tree.tag_configure("err", foreground="#ff7675")
        bulk_status.config(
            text=f"Tong: {ok+dup+skip}   San sang: {ok}   Da ton tai: {dup}   Loi: {skip}"
        )

    def start_bulk_capture():
        if not bulk_list:
            mess.showwarning("Chua co du lieu",
                              "Vui long chon file Excel truoc va kiem tra danh sach 'San sang'!")
            return
        if not check_haarcascadefile(): return
        BulkCaptureWindow(window, bulk_list, on_done=lambda: [
            bulk_status.config(text="Hoan tat! Nhan 'Luu Ho So' de train model."),
            update_student_count()
        ])

    bf_b = tk.Frame(tab_bulk, bg=CARD); bf_b.pack(pady=8)
    tk.Button(bf_b, text="📂  Chon file Excel / CSV",
              command=browse_excel,
              bg="#0984e3", fg="white", font=("Arial",12,"bold"),
              width=22, height=2, relief="flat", cursor="hand2").pack(side="left", padx=10)
    tk.Button(bf_b, text="📷  Bat dau chup hang loat",
              command=start_bulk_capture,
              bg=ACC2, fg="white", font=("Arial",12,"bold"),
              width=22, height=2, relief="flat", cursor="hand2").pack(side="left", padx=10)
    tk.Button(bf_b, text="💾  Luu Ho So (Train)",
              command=TrainImages,
              bg=ACC, fg="white", font=("Arial",12,"bold"),
              width=18, height=2, relief="flat", cursor="hand2").pack(side="left", padx=10)

    # ── TAB 3: Điểm danh thủ công (chọn nhiều SV) ────────────────────
    tk.Label(tab_manual, text="DIEM DANH THU CONG  —  CHON NHIEU SINH VIEN",
             font=("Montserrat",12,"bold"), fg="#fdcb6e", bg=CARD).pack(pady=(12,2))
    tk.Label(tab_manual, text="Ctrl+Click = chon le  |  Shift+Click = chon khoang  |  Ctrl+A = chon tat ca",
             font=("Arial",9), fg="#636e72", bg=CARD).pack()

    # Dòng điều khiển: tìm kiếm + trạng thái
    ctrl_f = tk.Frame(tab_manual, bg=CARD); ctrl_f.pack(fill="x", padx=14, pady=(6,4))

    tk.Label(ctrl_f, text="🔍", bg=CARD, fg="white", font=("Arial",13)).pack(side="left")
    search_var = tk.StringVar()
    tk.Entry(ctrl_f, textvariable=search_var, font=("Arial",11), width=20,
             bg="#1e1e2e", fg="white", insertbackground="white",
             relief="flat", bd=6).pack(side="left", padx=(4,18))

    status_manual_var = tk.StringVar(value="Co mat")
    tk.Label(ctrl_f, text="Trang thai:", bg=CARD, fg="white",
             font=("Arial",11,"bold")).pack(side="left", padx=(0,6))
    for lbl_t, val, col in [("✅ Co mat","Co mat","#00d4aa"),
                              ("⏰ Di muon","Di muon","#ff9500")]:
        tk.Radiobutton(ctrl_f, text=lbl_t, variable=status_manual_var, value=val,
                       bg=CARD, fg=col, selectcolor="#0f0f1e",
                       font=("Arial",11,"bold"), activebackground=CARD,
                       cursor="hand2").pack(side="left", padx=6)

    # Treeview chọn nhiều
    manual_f = tk.Frame(tab_manual, bg=CARD)
    manual_f.pack(fill="both", expand=True, padx=14, pady=(0,2))

    manual_tree = ttk.Treeview(manual_f,
                                columns=("mssv","name","today_status","last_att"),
                                show="headings",
                                selectmode="extended")
    manual_tree.heading("mssv",         text="MSSV")
    manual_tree.heading("name",         text="Ho ten")
    manual_tree.heading("today_status", text="Hom nay")
    manual_tree.heading("last_att",     text="Lan cuoi diem danh")
    manual_tree.column("mssv",         width=115, anchor="center")
    manual_tree.column("name",         width=195)
    manual_tree.column("today_status", width=90,  anchor="center")
    manual_tree.column("last_att",     width=145, anchor="center")
    manual_tree.pack(side="left", fill="both", expand=True)
    sb_m = ttk.Scrollbar(manual_f, orient="vertical", command=manual_tree.yview)
    sb_m.pack(side="right", fill="y")
    manual_tree.configure(yscrollcommand=sb_m.set)

    # Tags màu
    manual_tree.tag_configure("present", foreground="#00ff9d", background="#001a10")
    manual_tree.tag_configure("late",    foreground="#ff9500", background="#1a0d00")
    manual_tree.tag_configure("none",    foreground="#cccccc")

    manual_status = tk.Label(tab_manual, text="",
                             font=("Arial",10,"bold"), fg="#a0ffe0", bg=CARD)
    manual_status.pack(pady=2)

    def _get_today_str():
        return datetime.date.today().strftime('%d-%m-%Y')

    def load_manual_list(filter_text=""):
        for i in manual_tree.get_children(): manual_tree.delete(i)
        today = _get_today_str()
        sel_course = course_var.get() if course_var else ""
        cid = sel_course.split(" - ")[0].strip() if sel_course and "Chua" not in sel_course else ""

        conn = sqlite3.connect("students.db")
        rows = conn.execute("SELECT student_id, name FROM students ORDER BY name").fetchall()

        ft = filter_text.strip().lower()
        shown = attended = 0
        for sid, sname in rows:
            if ft and ft not in sid.lower() and ft not in sname.lower():
                continue

            # Trạng thái hôm nay
            today_row = None
            if cid:
                today_row = conn.execute(
                    "SELECT status FROM attendance WHERE student_id=? AND date=? AND course_id=?",
                    (sid, today, cid)
                ).fetchone()
            today_str = today_row[0] if today_row else "—"

            # Lần điểm danh cuối
            last = conn.execute(
                "SELECT date, time FROM attendance WHERE student_id=? ORDER BY id DESC LIMIT 1",
                (sid,)
            ).fetchone()
            last_str = f"{last[0]}  {last[1]}" if last else "Chua diem danh"

            if today_str == "Co mat":
                tag = "present"; attended += 1
            elif today_str == "Di muon":
                tag = "late"; attended += 1
            else:
                tag = "none"

            manual_tree.insert("","end",
                                values=(sid, sname, today_str, last_str),
                                tags=(tag,))
            shown += 1
        conn.close()

        total = len(rows)
        manual_status.config(
            text=f"Hien thi: {shown}/{total} SV  |  Da diem danh hom nay: {attended}  |  Chua diem danh: {shown - attended}"
        )

    # Ctrl+A để chọn tất cả
    def on_ctrl_a(event):
        manual_tree.selection_set(manual_tree.get_children())
    manual_tree.bind("<Control-a>", on_ctrl_a)
    manual_tree.bind("<Control-A>", on_ctrl_a)

    search_var.trace_add("write", lambda *_: load_manual_list(search_var.get()))

    # Cập nhật danh sách khi đổi môn
    course_var.trace_add("write", lambda *_: load_manual_list(search_var.get()))

    def select_all_visible():
        manual_tree.selection_set(manual_tree.get_children())

    def deselect_attended():
        """Bỏ chọn những SV đã điểm danh rồi."""
        to_keep = [
            item for item in manual_tree.selection()
            if manual_tree.item(item, "values")[2] == "—"
        ]
        manual_tree.selection_set(to_keep)

    def mark_selected():
        sel = manual_tree.selection()
        if not sel:
            mess.showwarning("Chua chon SV",
                              "Hay chon it nhat 1 sinh vien!\n\n"
                              "Ctrl+Click = chon le\n"
                              "Shift+Click = chon khoang\n"
                              "Ctrl+A = chon tat ca")
            return

        sel_course = course_var.get() if course_var else ""
        if not sel_course or "Chua" in sel_course:
            mess.showwarning("Chua chon mon",
                              "Vui long chon mon hoc o panel DIEM DANH ben trai truoc!"); return

        cid    = sel_course.split(" - ")[0].strip()
        status = status_manual_var.get()
        today  = _get_today_str()
        time_s = datetime.datetime.now().strftime('%H:%M:%S')

        conn  = sqlite3.connect("students.db")
        added = already = 0
        names_added = []
        for item in sel:
            sid, sname = manual_tree.item(item, "values")[:2]
            exists = conn.execute(
                "SELECT 1 FROM attendance WHERE student_id=? AND date=? AND course_id=?",
                (sid, today, cid)
            ).fetchone()
            if exists:
                already += 1
                continue
            conn.execute(
                "INSERT INTO attendance (student_id,name,course_id,date,time,status) VALUES (?,?,?,?,?,?)",
                (sid, sname, cid, today, time_s, status)
            )
            names_added.append(f"  • {sname} ({sid})")
            added += 1
        conn.commit(); conn.close()

        load_manual_list(search_var.get())
        fetch_attendance_by_date(datetime.datetime.today().strftime('%Y-%m-%d'))

        # Thông báo kết quả
        if added == 0:
            mess.showinfo("Thong bao",
                          f"Tat ca {already} sinh vien da duoc diem danh truoc do!")
        else:
            summary = "\n".join(names_added[:10])
            if len(names_added) > 10:
                summary += f"\n  ... va {len(names_added)-10} sinh vien khac"
            mess.showinfo("Diem danh thanh cong",
                          f"Da diem danh [{status}]: {added} sinh vien\n"
                          f"Mon: {cid}  |  Ngay: {today}\n\n"
                          f"{summary}"
                          + (f"\n\n(Bo qua {already} SV da diem danh)" if already else ""))

    bf_m = tk.Frame(tab_manual, bg=CARD); bf_m.pack(pady=6)
    for txt_b, cmd, color, fc, w in [
        ("☑ Chon tat ca",        select_all_visible, "#2d3436", "white",  14),
        ("↩ Bo chon da diem danh", deselect_attended, "#636e72", "white",  22),
        ("✅ Diem danh da chon",   mark_selected,      "#00b894", "white",  20),
        ("🔄 Lam moi",             lambda: load_manual_list(search_var.get()), "#0984e3","white",10),
    ]:
        tk.Button(bf_m, text=txt_b, command=cmd, bg=color, fg=fc,
                  font=("Arial",10,"bold"), width=w, height=2,
                  relief="flat", cursor="hand2").pack(side="left", padx=5)

    load_manual_list()

    # message label chung
    message = tk.Label(right, text="", font=("Montserrat",13,"bold"), fg=ACC, bg=CARD)
    message.pack(side="bottom", pady=8)

    fetch_attendance_by_date(datetime.datetime.today().strftime('%Y-%m-%d'))
    update_student_count()
    window.mainloop()

# ===================================================================
# HAM DUNG CHUNG
# ===================================================================
def load_courses_to_dropdown():
    if course_dropdown is None: return
    rows = sqlite3.connect("students.db").execute(
        """SELECT c.course_id,c.course_name FROM courses c
           JOIN lecturer_courses lc ON c.course_id=lc.course_id
           WHERE lc.username=? ORDER BY c.course_id""",
        (current_user["username"],)).fetchall()
    vals = [f"{r[0]} - {r[1]}" for r in rows]
    course_dropdown['values'] = vals
    if vals: course_dropdown.current(0)
    else: course_var.set("Chua duoc phan mon hoc nao")

def update_student_count():
    if message is None: return
    try:
        c = sqlite3.connect("students.db").execute("SELECT COUNT(*) FROM students").fetchone()[0]
        message.config(text=f"Da dang ky: {c} sinh vien")
    except: pass

def view_my_courses():
    win = tk.Toplevel(window); win.title("Mon hoc cua toi")
    win.geometry("600x460"); win.configure(bg="#1a1a2e")
    tk.Label(win,text="MON HOC DUOC PHAN",font=("Montserrat",18,"bold"),
             fg="#74b9ff",bg="#1a1a2e").pack(pady=16)
    tree = ttk.Treeview(win, columns=("id","name"), show="headings")
    tree.heading("id","Ma mon"); tree.heading("name","Ten mon")
    tree.column("id",width=150); tree.column("name",width=360)
    tree.pack(padx=24, pady=10, fill="both", expand=True)
    rows = sqlite3.connect("students.db").execute(
        """SELECT c.course_id,c.course_name FROM courses c
           JOIN lecturer_courses lc ON c.course_id=lc.course_id
           WHERE lc.username=? ORDER BY c.course_id""",
        (current_user["username"],)).fetchall()
    for r in rows: tree.insert("","end",values=r)
    if not rows:
        tk.Label(win,text="Chua duoc phan mon!\nLien he Admin.",
                 fg="yellow",bg="#1a1a2e",font=("Arial",14)).pack(pady=24)
    tk.Button(win,text="Dong",command=win.destroy,bg="#636e72",fg="white",
              font=("Arial",12),width=18).pack(pady=10)

def change_pass():
    mw = tk.Toplevel(window); mw.geometry("520x215"); mw.resizable(False,False)
    mw.title("Doi mat khau"); mw.configure(bg="white")
    mw.transient(window); mw.grab_set()

    entries = []
    for i,(lbl,show) in enumerate([("Mat khau cu:",True),("Mat khau moi:",True),("Xac nhan mat khau:",True)]):
        tk.Label(mw,text=lbl,bg='white',font=('Arial',12,'bold')).place(x=20,y=20+i*45)
        e = tk.Entry(mw,width=28,fg="black",relief='solid',font=('Arial',12,'bold'),show='*')
        e.place(x=215,y=20+i*45); entries.append(e)
    e_old, e_new, e_cfm = entries

    def save():
        oh = hashlib.md5(e_old.get().encode()).hexdigest()
        row = sqlite3.connect("students.db").execute(
            "SELECT password FROM users WHERE username=?",(current_user["username"],)).fetchone()
        if not row or row[0] != oh:
            mess.showerror("Loi","Mat khau cu khong dung!",parent=mw); return
        if e_new.get() != e_cfm.get():
            mess.showerror("Loi","Mat khau moi khong khop!",parent=mw); return
        if len(e_new.get()) < 6:
            mess.showerror("Loi","Mat khau phai >= 6 ky tu!",parent=mw); return
        conn = sqlite3.connect("students.db")
        conn.execute("UPDATE users SET password=? WHERE username=?",
                     (hashlib.md5(e_new.get().encode()).hexdigest(), current_user["username"]))
        conn.commit(); conn.close()
        mess.showinfo("OK","Doi mat khau thanh cong!",parent=mw); mw.destroy()

    tk.Button(mw,text="Luu",command=save,bg="#00fcca",fg="black",
              font=('Arial',11,'bold'),width=18,height=1).place(x=20,y=175)
    tk.Button(mw,text="Thoat",command=mw.destroy,bg="red",fg="white",
              font=('Arial',11,'bold'),width=18,height=1).place(x=292,y=175)

def psw():
    pw = tsd.askstring('Xac nhan','Nhap mat khau de xem danh sach sinh vien:', show='*')
    if pw is None: return
    row = sqlite3.connect("students.db").execute(
        "SELECT password FROM users WHERE username=?",(current_user["username"],)).fetchone()
    if row and row[0] == hashlib.md5(pw.encode()).hexdigest():
        open_student_window()
    else:
        mess.showerror("Sai mat khau","Mat khau khong dung!")

def open_student_window():
    sw = tk.Toplevel(window); sw.title("Thong tin sinh vien")
    sw.geometry("620x480"); sw.configure(bg="#1a1a2e")
    tk.Label(sw,text="DANH SACH SINH VIEN",font=("Montserrat",18,"bold"),
             fg="#00ff9d",bg="#1a1a2e").pack(pady=12)
    tree = ttk.Treeview(sw, columns=('sid','name'), show='headings')
    tree.heading('sid','MSSV'); tree.heading('name','Ten sinh vien')
    tree.column('sid',width=160); tree.column('name',width=360)
    tree.pack(pady=8,padx=18,fill="both",expand=True)

    def load():
        for r in tree.get_children(): tree.delete(r)
        for r in sqlite3.connect("students.db").execute(
                "SELECT student_id,name FROM students ORDER BY student_id"):
            tree.insert('','end',values=r)

    def delete():
        sel = tree.selection()
        if not sel: mess.showwarning("Chua chon","Chon sinh vien!",parent=sw); return
        sid,sname = tree.item(sel,'values')
        if not mess.askyesno("Xac nhan",f"Xoa {sname} ({sid})?",parent=sw): return
        conn = sqlite3.connect("students.db")
        conn.execute("DELETE FROM attendance WHERE student_id=?",(sid,))
        conn.execute("DELETE FROM students WHERE student_id=?",(sid,))
        conn.commit(); conn.close()
        for img in glob.glob(f"Dataset/*.{sid}.*.jpg"): os.remove(img)
        load(); update_student_count()
        fetch_attendance_by_date(datetime.datetime.today().strftime('%Y-%m-%d'))

    load()
    bf = tk.Frame(sw,bg="#1a1a2e"); bf.pack(pady=10)
    tk.Button(bf,text="Xoa",command=delete,bg="red",fg="white",
              font=('Arial',12,'bold'),width=16,height=2).pack(side="left",padx=12)
    tk.Button(bf,text="Dong",command=sw.destroy,bg="#636e72",fg="white",
              font=('Arial',12,'bold'),width=16,height=2).pack(side="left",padx=12)

# ===================================================================
# CHUP ANH & TRAIN MODEL
# ===================================================================
def TakeImages():
    if not check_haarcascadefile(): return
    sid  = txt.get().strip()
    name = remove_accents(txt2.get().strip())
    if not (sid.isdigit() and len(sid)==10):
        mess.showinfo("TB","MSSV phai dung 10 chu so!"); return
    if sqlite3.connect("students.db").execute(
            "SELECT 1 FROM students WHERE student_id=?",(sid,)).fetchone():
        mess.showinfo("TB",f"MSSV {sid} da ton tai!"); return
    if not name or not name.replace(" ","").isalpha():
        mess.showinfo("TB","Ho ten khong hop le!"); return

    cam = cv2.VideoCapture(0)
    det = cv2.CascadeClassifier("haarcascade_frontalface_default.xml")
    n   = 0
    while True:
        ret, img = cam.read()
        if not ret: break
        img = cv2.flip(img,1)
        gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
        for (x,y,w,h) in det.detectMultiScale(gray,1.3,5):
            cv2.rectangle(img,(x,y),(x+w,y+h),(255,0,0),2)
            n += 1
            cv2.imwrite(f"Dataset/{name}.{sid}.{n}.jpg", gray[y:y+h,x:x+w])
            cv2.putText(img,f"Chup anh: {n}/100",(10,30),cv2.FONT_HERSHEY_SIMPLEX,0.8,(0,255,0),2)
            cv2.imshow('Chup anh - Nhan Q de thoat', img)
        if cv2.waitKey(100)&0xFF==ord('q') or n>=100: break
    cam.release(); cv2.destroyAllWindows()

    if n > 0:
        conn = sqlite3.connect("students.db")
        conn.execute("INSERT OR IGNORE INTO students (student_id,name) VALUES (?,?)",(sid,name))
        conn.commit(); conn.close()
        mess.showinfo("Thanh cong",f"Da chup {n} anh cho {name}.\nNhan 'Luu Ho So' de hoan tat!")
        if message1: message1.config(text=f"Da chup {n} anh • Nhan LUU HO SO")
    else:
        mess.showwarning("Chu y","Khong chup duoc anh nao!")

def TrainImages():
    if not check_haarcascadefile(): return
    recognizer = cv2.face.LBPHFaceRecognizer_create()
    faces, Ids = getImagesAndLabels("Dataset")
    if not faces: mess.showinfo("TB","Khong co anh de train!"); return
    recognizer.train(faces, np.array(Ids,dtype=np.int32))
    recognizer.save("Models/Trainner.yml")
    if txt:  txt.delete(0,END)
    if txt2: txt2.delete(0,END)
    if message1: message1.config(text="1) Nhap thong tin -> 2) Chup anh -> 3) Luu ho so")
    mess.showinfo("Thanh cong",f"Da luu ho so {len(set(Ids))} sinh vien!")
    update_student_count()

def getImagesAndLabels(path):
    if not os.path.exists(path): return [],[]
    faces,Ids,id_map = [],[],{}
    conn = sqlite3.connect("students.db")
    for fp in (os.path.join(path,f) for f in os.listdir(path) if f.endswith(".jpg")):
        try:
            img = np.array(Image.open(fp).convert('L'),'uint8')
            sid = os.path.basename(fp).split(".")[1]
            if conn.execute("SELECT 1 FROM students WHERE student_id=?",(sid,)).fetchone():
                fid = abs(hash(sid))%(2**31)
                faces.append(img); Ids.append(fid); id_map[str(fid)]=sid
        except: pass
    conn.close()
    with open("id_map.json","w") as f: json.dump(id_map,f)
    return faces,Ids

# ===================================================================
# DIEM DANH
# ===================================================================
def TrackImages(late=False):
    if not check_haarcascadefile(): return
    if tv:
        for k in tv.get_children(): tv.delete(k)

    sel = course_var.get() if course_var else ''
    if not sel or "Chua" in sel:
        mess.showwarning("Thieu mon","Chon mon hoc truoc!"); return
    cid = sel.split(" - ")[0].strip()

    if not os.path.isfile("Models/Trainner.yml"):
        mess.showerror('Thieu model','Vui long nhan "Luu Ho So" truoc!'); return

    recognizer = cv2.face.LBPHFaceRecognizer_create()
    recognizer.read("Models/Trainner.yml")
    cascade = cv2.CascadeClassifier("haarcascade_frontalface_default.xml")
    id_map  = json.load(open("id_map.json")) if os.path.exists("id_map.json") else {}
    conn    = sqlite3.connect("students.db")
    status_text = "Di muon" if late else "Co mat"
    cam  = cv2.VideoCapture(0)
    font = cv2.FONT_HERSHEY_SIMPLEX

    while True:
        ret, im = cam.read()
        if not ret: break
        im = cv2.flip(im,1)
        gray = cv2.cvtColor(im, cv2.COLOR_BGR2GRAY)
        for (x,y,w,h) in cascade.detectMultiScale(gray,1.2,5):
            cv2.rectangle(im,(x,y),(x+w,y+h),(225,0,0),2)
            serial,conf = recognizer.predict(gray[y:y+h,x:x+w])
            if conf < 50:
                ts    = time.time()
                date_s = datetime.datetime.fromtimestamp(ts).strftime('%d-%m-%Y')
                time_s = datetime.datetime.fromtimestamp(ts).strftime('%H:%M:%S')
                sid   = id_map.get(str(serial))
                if sid:
                    row = conn.execute("SELECT name FROM students WHERE student_id=?",(sid,)).fetchone()
                    if row:
                        name = row[0]
                        already = conn.execute(
                            "SELECT 1 FROM attendance WHERE student_id=? AND date=? AND course_id=?",
                            (sid,date_s,cid)).fetchone()
                        if not already:
                            conn.execute("INSERT INTO attendance (student_id,name,course_id,date,time,status) VALUES (?,?,?,?,?,?)",
                                         (sid,name,cid,date_s,time_s,status_text))
                            conn.commit()
                            os.makedirs("Proof",exist_ok=True)
                            sf   = "DI_MUON" if late else "DUNG_GIO"
                            safe = "".join(c for c in name if c.isalnum() or c in " _-")[:25]
                            now  = datetime.datetime.now()
                            fn   = f"Proof/[{date_s}]_[{now.strftime('%H-%M-%S')}-{now.strftime('%f')[:3]}]_{safe}_{sid}_{sf}.jpg"
                            cv2.imwrite(fn, im)
                            speak_vietnamese(f"Chao mung {name} da diem danh {status_text.lower()}!")
                        color = (0,165,255) if late else (0,255,0)
                        cv2.putText(im,f"{name} ({sid})",(x,y-10),font,0.8,color,2)
                        cv2.putText(im,status_text,(x,y+h+28),font,0.8,color,2)
                    else:
                        cv2.putText(im,"Unknown",(x,y+h+28),font,0.8,(0,0,255),2)
                else:
                    cv2.putText(im,"Unknown",(x,y+h+28),font,0.8,(0,0,255),2)
            else:
                cv2.putText(im,"Unknown",(x,y+h+28),font,0.8,(0,0,255),2)

        mode = "DI MUON" if late else "DUNG GIO"
        cv2.imshow(f'DIEM DANH [{mode}] - Nhan Q thoat', im)
        if cv2.waitKey(1)==ord('q'): break

    cam.release(); cv2.destroyAllWindows(); conn.close()
    fetch_attendance_by_date(datetime.datetime.today().strftime('%Y-%m-%d'))

# ===================================================================
# FETCH & EXPORT
# ===================================================================
def fetch_attendance_by_date(selected_date):
    if tv is None: return
    for r in tv.get_children(): tv.delete(r)
    fd  = datetime.datetime.strptime(selected_date,'%Y-%m-%d').strftime('%d-%m-%Y')
    sel = course_var.get() if course_var else ''
    conn = sqlite3.connect("students.db")
    if sel and "Chua" not in sel:
        cid  = sel.split(" - ")[0].strip()
        rows = conn.execute(
            "SELECT student_id,name,date,time,status FROM attendance WHERE date=? AND course_id=? ORDER BY time DESC",
            (fd,cid)).fetchall()
    else:
        rows = conn.execute(
            "SELECT student_id,name,date,time,status FROM attendance WHERE date=? ORDER BY time DESC",
            (fd,)).fetchall()
    conn.close()
    for r in rows:
        status = r[4] or "Co mat"
        tag = "late" if "muon" in status.lower() else "present"
        tv.insert('','end', text=r[0], values=(r[1],r[2],r[3],status), tags=(tag,))
    tv.tag_configure("late",    background="#3d2000", foreground="#ff9500")
    tv.tag_configure("present", background="#001f1a", foreground="#00ff9d")

def export_to_excel(selected_date):
    _export_excel_core(selected_date, course_var.get() if course_var else '')

def _export_excel_core(selected_date, course_sel):
    fd = datetime.datetime.strptime(selected_date,'%Y-%m-%d').strftime('%d-%m-%Y')
    conn = sqlite3.connect("students.db")
    if course_sel and "Tat ca" not in course_sel and "Chua" not in course_sel:
        cid   = course_sel.split(" - ")[0].strip()
        rows  = conn.execute(
            "SELECT student_id,name,date,time,status FROM attendance WHERE date=? AND course_id=?",
            (fd,cid)).fetchall()
        fname = f"attendance_{cid}_{fd}.xlsx"
    else:
        rows  = conn.execute(
            "SELECT student_id,name,date,time,status FROM attendance WHERE date=?",(fd,)).fetchall()
        fname = f"attendance_{fd}.xlsx"
    conn.close()
    if not rows: mess.showinfo("TB","Khong co du lieu de xuat."); return
    path = filedialog.asksaveasfilename(defaultextension=".xlsx",
                                        filetypes=[("Excel","*.xlsx")], initialfile=fname)
    if not path: return
    wb = openpyxl.Workbook(); sh = wb.active; sh.title = "Diem danh"
    sh.append(['Ma sinh vien','Ho ten','Ngay','Gio','Trang thai'])
    for r in rows: sh.append([r[0],r[1],r[2],r[3],r[4] or "Co mat"])
    wb.save(path)
    mess.showinfo("Thanh cong",f"Da xuat:\n{path}")

# ===================================================================
# KHOI DONG
# ===================================================================
login_screen()