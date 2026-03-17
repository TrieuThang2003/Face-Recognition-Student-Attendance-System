############################################# IMPORTING ################################################
import tkinter as tk
from tkinter import ttk
from tkcalendar import DateEntry
from tkinter import messagebox as mess
import tkinter.simpledialog as tsd
import cv2,os
import csv
import numpy as np
from PIL import Image
import pandas as pd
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
from gtts import gTTS                   # Google Text-to-Speech
import playsound                        # Phát âm thanh 
import threading
import os
if not os.path.exists("Proof"):
    os.makedirs("Proof")

def open_proof_folder():
    proof_path = os.path.abspath("Proof")   # ← biến chỉ dùng trong hàm này thôi
    if os.path.exists(proof_path):
        if os.name == 'nt':  # Windows
            subprocess.Popen(f'explorer "{proof_path}"')
        else:  # Mac/Linux (nếu cần)
            subprocess.Popen(['open' if sys.platform == 'darwin' else 'xdg-open', proof_path])
    else:
        mess.showinfo("Chưa có bằng chứng",
                     "Thư mục Proof chưa tồn tại!\n"
                     "Hãy điểm danh ít nhất 1 bạn để hệ thống tự động tạo ảnh bằng chứng nhé!")
# Hàm phát âm thanh không block giao diện
def speak_vietnamese(text):
    def run():
        try:
            tts = gTTS(text=text, lang='vi', slow=False)
            tts.save("temp_welcome.mp3")
            playsound.playsound("temp_welcome.mp3")
            os.remove("temp_welcome.mp3")
        except:
            pass  # Nếu lỗi mạng thì bỏ qua, không crash app
    threading.Thread(target=run, daemon=True).start()
# ====================== LAUNCHER Chính ======================
def start_app():
    launcher.destroy()
    create_main_window()
    window.mainloop()

launcher = tk.Tk()
launcher.title("HỆ THỐNG ĐIỂM DANH SINH VIÊN")
launcher.geometry("1000x650")
launcher.configure(bg="#0f0f1e")
launcher.resizable(False, False)

# Tiêu đề
title_frame = tk.Frame(launcher, bg="#0f0f1e")
title_frame.pack(pady=80)

tk.Label(title_frame, text="HỆ THỐNG ĐIỂM DANH", font=("Montserrat", 38, "bold"), fg="#00ff9d", bg="#0f0f1e").pack()
tk.Label(title_frame, text="NHẬN DIỆN KHUÔN MẶT THÔNG MINH", font=("Arial", 20), fg="#a0ffe0", bg="#0f0f1e").pack(pady=10)

# 2 nút lớn
btn_frame = tk.Frame(launcher, bg="#0f0f1e")
btn_frame.pack(expand=True)

tk.Button(btn_frame, text="ĐĂNG KÝ\nSINH VIÊN", command=start_app,
          font=("Montserrat", 22, "bold"), fg="white", bg="#6a5acd", width=20, height=5,
          relief="flat", bd=0, cursor="hand2", activebackground="#5a4acf").grid(row=0, column=0, padx=80)
tk.Button(btn_frame, text="ĐIỂM DANH\nSINH VIÊN", command=start_app,
          font=("Montserrat", 22, "bold"), fg="white", bg="#00d4aa", width=20, height=5,
          relief="flat", bd=0, cursor="hand2", activebackground="#00b894").grid(row=0, column=1, padx=80)

tk.Label(launcher, text="Phiên bản 2025 • Đồ án Nhận dạng khuôn mặt", fg="#888", bg="#0f0f1e", font=("Arial", 12)).pack(side="bottom", pady=30)

# ====================== GIAO DIỆN CHÍNH ======================
def create_main_window():
    global window, clock, datef, tv, course_var, course_dropdown, txt, txt2, message, message1

    window = tk.Tk()
    window.title("HỆ THỐNG ĐIỂM DANH SINH VIÊN - 2025")
    window.geometry("1500x900")
    window.configure(bg="#f4f6f9")
    window.state('zoomed')

    # Header
    header = tk.Frame(window, bg="#1e1e2e", height=100)
    header.pack(fill="x")
    header.pack_propagate(False)

    tk.Label(header, text="HỆ THỐNG ĐIỂM DANH SINH VIÊN", font=("Montserrat", 32, "bold"), fg="#00ff9d", bg="#1e1e2e").place(x=40, y=20)
    tk.Label(header, text="AI FACE RECOGNITION SYSTEM", font=("Arial", 14), fg="#a0ffe0", bg="#1e1e2e").place(x=45, y=70)

    time_frame = tk.Frame(header, bg="#1e1e2e")
    time_frame.place(relx=1.0, x=-250, y=20)
    global clock, datef
    clock = tk.Label(time_frame, font=("DS-Digital", 30, "bold"), fg="#00ff9d", bg="#1e1e2e")
    clock.pack()
    datef = tk.Label(time_frame, font=("Arial", 16), fg="#a0ffe0", bg="#1e1e2e")
    datef.pack()
    update_time()

    # Main content
    content = tk.Frame(window, bg="#f4f6f9")
    content.pack(fill="both", expand=True, padx=30, pady=20)

    # Left: Điểm danh
    left = tk.LabelFrame(content, text=" ĐIỂM DANH SINH VIÊN ", font=("Montserrat", 16, "bold"), bg="white", fg="#2d3436", bd=4, relief="groove")
    left.grid(row=0, column=0, sticky="nsew", padx=15)

    # Right: Đăng ký
    right = tk.LabelFrame(content, text=" ĐĂNG KÝ SINH VIÊN ", font=("Montserrat", 16, "bold"), bg="white", fg="#2d3436", bd=4, relief="groove")
    right.grid(row=0, column=1, sticky="nsew", padx=15)

    content.grid_columnconfigure(0, weight=1)
    content.grid_columnconfigure(1, weight=1)
    content.grid_rowconfigure(0, weight=1)

    # ==================== TRÁI - ĐIỂM DANH ====================
    top_left = tk.Frame(left, bg="white")
    top_left.pack(fill="x", padx=20, pady=15)

    tk.Label(top_left, text="Chọn ngày:", font=("Arial", 12, "bold"), bg="white").grid(row=0, column=0, padx=10)
    date_entry = DateEntry(top_left, width=12, background='#6a5acd', foreground='white', date_pattern='yyyy-mm-dd')
    date_entry.grid(row=0, column=1, padx=10)

    tk.Button(top_left, text="THỐNG KÊ", command=lambda: fetch_attendance_by_date(date_entry.get()),
              bg="#6a5acd", fg="white", font=("Arial", 11, "bold")).grid(row=0, column=2, padx=10)
    tk.Button(top_left, text="XUẤT EXCEL", command=lambda: export_to_excel(date_entry.get()),
              bg="#00b894", fg="white", font=("Arial", 11, "bold")).grid(row=0, column=3, padx=10)

    tk.Label(left, text="Môn học:", font=("Arial", 12, "bold"), bg="white").pack(anchor="w", padx=20, pady=(10,5))
    global course_var, course_dropdown
    course_var = tk.StringVar()
    course_dropdown = ttk.Combobox(left, textvariable=course_var, width=50, state='readonly', font=("Arial", 11))
    course_dropdown.pack(anchor="w", padx=20, pady=5)
    load_courses_to_dropdown()
    # Nút điểm danh TRẼ
    tk.Button(left, text="ĐIỂM DANH TRỄ", command=lambda: TrackImages(late=True),
          font=("Montserrat", 18, "bold"), bg="#ff9500", fg="white", height=2, width=38).pack(pady=12)
    tk.Button(left, text="BẮT ĐẦU ĐIỂM DANH", command=TrackImages,
              font=("Montserrat", 20, "bold"), bg="#00d4aa", fg="white", height=2, width=40).pack(pady=20)
    # Nút XEM BẰNG CHỨNG (để ngay dưới nút ĐIỂM DANH TRỄ)
    tk.Button(left, 
          text="XEM BẰNG CHỨNG", 
          command=open_proof_folder,   # ← gọi hàm fix lỗi
          font=("Montserrat", 18, "bold"), 
          bg="#ff2d55", 
          fg="white", 
          height=2, 
          width=38,
          cursor="hand2").pack(pady=12)
    tree_frame = tk.Frame(left)
    tree_frame.pack(fill="both", expand=True, padx=20, pady=10)
    global tv
    tv = ttk.Treeview(tree_frame, columns=('name','date','time'), show='headings', height=18)
    tv.heading('#0', text='MSSV')
    tv.heading('name', text='Họ tên')
    tv.heading('date', text='Ngày')
    tv.heading('time', text='Giờ')
    tv.column('#0', width=100, anchor='center')
    tv.column('name', width=250)
    tv.column('date', width=120, anchor='center')
    tv.column('time', width=120, anchor='center')
    tv.pack(side="left", fill="both", expand=True)
    scrollbar = ttk.Scrollbar(tree_frame, orient="vertical", command=tv.yview)
    scrollbar.pack(side="right", fill="y")
    tv.configure(yscrollcommand=scrollbar.set)

    # ==================== PHẢI - ĐĂNG KÝ ====================
    form = tk.Frame(right, bg="white")
    form.pack(pady=40, padx=60)

    tk.Label(form, text="Mã số sinh viên", font=("Arial", 14, "bold"), bg="white").grid(row=0, column=0, sticky="w", pady=12)
    global txt
    txt = tk.Entry(form, font=("Arial", 14), width=35, relief="solid", bd=1)
    txt.grid(row=1, column=0, pady=8)

    tk.Label(form, text="Họ và tên", font=("Arial", 14, "bold"), bg="white").grid(row=2, column=0, sticky="w", pady=12)
    global txt2
    txt2 = tk.Entry(form, font=("Arial", 14), width=35, relief="solid", bd=1)
    txt2.grid(row=3, column=0, pady=8)

    global message1, message
    message1 = tk.Label(form, text="1) Nhập thông tin → 2) Chụp ảnh → 3) Lưu hồ sơ", font=("Arial", 12), fg="#636e72", bg="white")
    message1.grid(row=4, column=0, pady=25)

    btns = tk.Frame(form, bg="white")
    btns.grid(row=5, column=0, pady=20)
    tk.Button(btns, text="CHỤP ẢNH", command=TakeImages, bg="#6a5acd", fg="white", font=("Arial", 12, "bold"), width=15, height=2).grid(row=0, column=0, padx=15)
    tk.Button(btns, text="LƯU HỒ SƠ", command=TrainImages, bg="#00b894", fg="white", font=("Arial", 12, "bold"), width=15, height=2).grid(row=0, column=1, padx=15)
    tk.Button(btns, text="THÔNG TIN SV", command=psw, bg="#2d3436", fg="white", font=("Arial", 12, "bold"), width=15, height=2).grid(row=1, column=0, columnspan=2, pady=15)

    message = tk.Label(right, text="", font=("Arial", 16, "bold"), fg="#00b894", bg="white", height=3)
    message.pack(pady=20)

    # Footer
    footer = tk.Frame(window, bg="#2d3436", height=80)
    footer.pack(fill="x", side="bottom")
    footer.pack_propagate(False)
    tk.Button(footer, text="QUẢN LÝ MÔN HỌC", command=open_course_window, bg="#fdcb6e", fg="black", font=("Arial", 12, "bold"), width=20, height=2).pack(side="left", padx=40, pady=15)
    tk.Button(footer, text="ĐỔI MẬT KHẨU", command=change_pass, bg="#fd79a8", fg="white", font=("Arial", 12, "bold"), width=18, height=2).pack(side="left", padx=10)
    tk.Button(footer, text="THOÁT CHƯƠNG TRÌNH", command=window.destroy, bg="#e17055", fg="white", font=("Arial", 12, "bold"), width=20, height=2).pack(side="right", padx=40, pady=15)

    # Load dữ liệu
    fetch_attendance_by_date(datetime.datetime.today().strftime('%Y-%m-%d'))
    update_student_count()

# ====================== HÀM CẬP NHẬT GIỜ & SỐ SV ======================
def update_time():
    now = datetime.datetime.now()
    clock.config(text=now.strftime("%H:%M:%S"))
    datef.config(text=now.strftime("%d/%m/%Y"))
    clock.after(1000, update_time)

def update_student_count():
    conn = sqlite3.connect("students.db")
    cur = conn.cursor()
    try:
        cur.execute("SELECT COUNT(*) FROM students")
        count = cur.fetchone()[0]
    except:
        count = 0
    conn.close()
    message.config(text=f"Đã đăng ký: {count} sinh viên")

# ====================== TOÀN BỘ HÀM CŨ CỦA BẠN (GIỮ NGUYÊN 100%) ======================
def assure_path_exists(path):
    dir = os.path.dirname(path)
    if not os.path.exists(dir):
        os.makedirs(dir)

def tick():
    time_string = time.strftime('%H:%M:%S')
    try:
        clock.config(text=time_string)
    except:
        pass
    clock.after(200, tick)

def contact():
    mess._show(title='Contact us', message="Please contact us on : 'shubhamkumar8180323@gmail.com' ")

def remove_accents(input_str):
    nfkd_form = unicodedata.normalize('NFKD', input_str)
    return ''.join([c for c in nfkd_form if not unicodedata.combining(c)])

def check_haarcascadefile():
    exists = os.path.isfile("haarcascade_frontalface_default.xml")
    if not exists:
        mess._show(title='File missing', message='Please contact us for help')
        window.destroy()

def save_pass():
    assure_path_exists("Models/")
    exists1 = os.path.isfile("Models\\psd.txt")
    if exists1:
        tf = open("Models\\psd.txt", "r")
        key = tf.read()
    else:
        master.destroy()
        new_pas = tsd.askstring('Không tìm thấy mật khẩu', 'Vui lòng nhập mật khẩu mới', show='*')
        if new_pas == None:
            mess._show(title='Mật khẩu trống', message='Mật khẩu không được thiết lập! Vui lòng thử lại!!')
        else:
            tf = open("Models\\psd.txt", "w")
            tf.write(new_pas)
            mess._show(title='Đăng ký mật khẩu thành công', message='Mật khẩu mới đã được đăng ký thành công!!')
            return
    op = (old.get())
    newp= (new.get())
    nnewp = (nnew.get())
    if (op == key):
        if(newp == nnewp):
            txf = open("Models\\psd.txt", "w")
            txf.write(newp)
        else:
            mess._show(title='Lỗi', message='Vui lòng nhập lại mật khẩu mới!')
            return
    else:
        mess._show(title='Sai mật khẩu', message='Vui lòng nhập lại mật khẩu cũ!')
        return
    mess._show(title='Thay đổi mật khẩu thành công', message='Mật khẩu đã được thay đổi thành công!!')
    master.destroy()

###################################################################################

def change_pass():
    global master
    master = tk.Tk()
    master.geometry("500x160")
    master.resizable(False,False)
    master.title("Đổi mật khẩu")
    master.configure(background="white")
    lbl4 = tk.Label(master,text='    Nhập mật khẩu cũ',bg='white',font=('Time New Roman', 12, ' bold '))
    lbl4.place(x=10,y=10)
    global old
    old=tk.Entry(master,width=25 ,fg="black",relief='solid',font=('Time New Roman', 12, ' bold '),show='*')
    old.place(x=195,y=10)
    lbl5 = tk.Label(master, text='   Nhập mật khẩu mới', bg='white', font=('Time New Roman', 12, ' bold '))
    lbl5.place(x=10, y=45)
    global new
    new = tk.Entry(master, width=25, fg="black",relief='solid', font=('Time New Roman', 12, ' bold '),show='*')
    new.place(x=195, y=45)
    lbl6 = tk.Label(master, text='Xác nhận mật khẩu mới', bg='white', font=('Time New Roman', 12, ' bold '))
    lbl6.place(x=10, y=80)
    global nnew
    nnew = tk.Entry(master, width=25, fg="black", relief='solid',font=('Time New Roman', 12, ' bold '),show='*')
    nnew.place(x=195, y=80)
    cancel=tk.Button(master,text="Thoát", command=master.destroy ,fg="black"  ,bg="red" ,height=1,width=25 , activebackground = "white" ,font=('Time New Roman', 10, ' bold '))
    cancel.place(x=200, y=120)
    save1 = tk.Button(master, text="Lưu", command=save_pass, fg="black", bg="#00fcca", height = 1,width=25, activebackground="white", font=('Time New Roman', 10, ' bold '))
    save1.place(x=10, y=120)
    master.mainloop()

#####################################################################################

def psw():
    assure_path_exists("Models/")
    exists1 = os.path.isfile("Models\\psd.txt")
    if exists1:
        tf = open("Models\\psd.txt", "r")
        key = tf.read()
    else:
        new_pas = tsd.askstring('Không tìm thấy mật khẩu', 'Vui lòng nhập mật khẩu mới', show='*')
        if new_pas == None:
            mess._show(title='Mật khẩu trống', message='Mật khẩu không được thiết lập! Vui lòng thử lại!!')
        else:
            tf = open("Models\\psd.txt", "w")
            tf.write(new_pas)
            mess._show(title='Đăng ký mật khẩu thành công', message='Mật khẩu mới đã được đăng ký thành công!!')
            return
    password = tsd.askstring('Mật khẩu', 'Nhập mật khẩu', show='*')
    if (password == key):
        open_student_window()
    elif (password == None):
        pass
    else:
        mess._show(title='Sai mật khẩu', message='Bạn đã nhập sai mật khẩu!')

#####################################################################################

def open_course_window():
    assure_path_exists("Models/")
    exists1 = os.path.isfile("Models\\psd.txt")
    if exists1:
        tf = open("Models\\psd.txt", "r")
        key = tf.read()
        tf.close()
    else:
        new_pas = tsd.askstring('Không tìm thấy mật khẩu', 'Vui lòng nhập mật khẩu mới', show='*')
        if new_pas is None:
            mess._show(title='Mật khẩu trống', message='Mật khẩu không được thiết lập! Vui lòng thử lại!!')
            return
        tf = open("Models\\psd.txt", "w")
        tf.write(new_pas)
        tf.close()
        mess._show(title='Đăng ký mật khẩu thành công', message='Mật khẩu mới đã được đăng ký thành công!!')
        return

    password = tsd.askstring('Mật khẩu', 'Nhập mật khẩu', show='*')
    if password != key:
        if password is None:
            return
        mess._show(title='Sai mật khẩu', message='Bạn đã nhập sai mật khẩu!')
        return

    create_course_table()
    win = tk.Toplevel(window)
    win.title("Quản lý môn học")
    win.geometry("480x420")
    win.configure(bg="#c79cff")

    tree = ttk.Treeview(win, columns=('course_id','course_name'), show='headings', height=8)
    tree.heading('course_id', text='Mã môn')
    tree.heading('course_name', text='Tên môn')
    tree.column('course_id', width=120)
    tree.column('course_name', width=320)
    tree.place(x=20, y=20)

    tk.Label(win, text="Mã môn:", bg="#c79cff").place(x=20, y=320)
    entry_cid = tk.Entry(win, width=20)
    entry_cid.place(x=100, y=320)

    tk.Label(win, text="Tên môn:", bg="#c79cff").place(x=20, y=350)
    entry_cname = tk.Entry(win, width=40)
    entry_cname.place(x=100, y=350)

    def load_courses():
        for r in tree.get_children():
            tree.delete(r)
        conn = sqlite3.connect("students.db")
        cursor = conn.cursor()
        cursor.execute("SELECT course_id, course_name FROM courses ORDER BY course_id")
        for row in cursor.fetchall():
            tree.insert('', 'end', values=row)
        conn.close()
        try:
            load_courses_to_dropdown()
        except:
            pass

    def add_course():
        cid = entry_cid.get().strip()
        cname = entry_cname.get().strip()
        if not cid:
            mess.showwarning("Thiếu thông tin", "Mã môn không được để trống!")
            return
        if not cname:
            mess.showwarning("Thiếu thông tin", "Tên môn không được để trống!")
            return
        conn = sqlite3.connect("students.db")
        cursor = conn.cursor()
        cursor.execute("SELECT * FROM courses WHERE course_id=?", (cid,))
        if cursor.fetchone():
            mess.showinfo("Trùng mã", f"Mã môn {cid} đã tồn tại!")
            conn.close()
            return
        cursor.execute("INSERT INTO courses (course_id, course_name) VALUES (?, ?)", (cid, cname))
        conn.commit()
        conn.close()
        entry_cid.delete(0, END)
        entry_cname.delete(0, END)
        mess.showinfo("Thành công", f"Đã tạo môn {cname} ({cid})")
        load_courses()

    def delete_course():
        sel = tree.selection()
        if not sel:
            mess.showwarning("Cảnh báo", "Vui lòng chọn môn muốn xóa!")
            return
        cid = tree.item(sel, 'values')[0]
        confirm = mess.askyesno("Xác nhận", f"Bạn có chắc muốn xóa môn {cid} không? (Mọi điểm danh liên quan **không** bị xóa)")
        if not confirm:
            return
        conn = sqlite3.connect("students.db")
        cursor = conn.cursor()
        cursor.execute("DELETE FROM courses WHERE course_id=?", (cid,))
        conn.commit()
        conn.close()
        mess.showinfo("Đã xóa", f"Đã xóa môn {cid}")
        load_courses()

    btn_add = tk.Button(win, text="Tạo môn", command=add_course, bg="#00fcca")
    btn_add.place(x=100, y=380)
    btn_del = tk.Button(win, text="Xóa môn", command=delete_course, bg="#ff7221")
    btn_del.place(x=200, y=380)
    btn_close = tk.Button(win, text="Đóng", command=win.destroy)
    btn_close.place(x=320, y=380)

    load_courses()


def open_student_window():
    student_win = tk.Toplevel()
    student_win.title("Thông tin sinh viên")
    student_win.geometry("400x400")

    tv = ttk.Treeview(student_win, columns=('student_id', 'name'), show='headings')
    tv.heading('student_id', text="MSSV")
    tv.heading('name', text="Tên sinh viên")
    tv.column('student_id', width=100)
    tv.column('name', width=250)
    tv.pack(pady=10)

    def load_students():
        conn = sqlite3.connect("students.db")
        cursor = conn.cursor()
        cursor.execute("SELECT student_id, name FROM students")
        records = cursor.fetchall()
        conn.close()
        for row in tv.get_children():
            tv.delete(row)
        for row in records:
            tv.insert('', 'end', values=row)

    load_students()

    def delete_student():
        selected_item = tv.selection()
        if not selected_item:
            mess.showwarning("Cảnh báo", "Vui lòng chọn một sinh viên để xóa!")
            return

        student_id, student_name = tv.item(selected_item, 'values')
        confirm = mess.askyesno("Xác nhận", f"Bạn có chắc muốn xóa sinh viên có ID {student_id} không?")
        
        if confirm:
            conn = sqlite3.connect("students.db")
            cursor = conn.cursor()

            try:
                cursor.execute("SELECT COUNT(*) FROM attendance WHERE student_id=?", (student_id,))
                attendance_count = cursor.fetchone()[0]

                if attendance_count > 0:
                    cursor.execute("DELETE FROM attendance WHERE student_id=?", (student_id,))

                cursor.execute("DELETE FROM students WHERE student_id=?", (student_id,))
                conn.commit()

                image_pattern = f"Dataset/{student_name}.{student_id}.*.jpg"
                images = glob.glob(image_pattern)
                for img in images:
                    os.remove(img)

                mess.showinfo("Thông báo", "Xóa sinh viên và dữ liệu liên quan thành công!")

            except Exception as e:
                mess.showerror("Lỗi", f"Xảy ra lỗi khi xóa dữ liệu: {e}")

            finally:
                try:
                    cursor.execute("SELECT COUNT(*) FROM students")
                    res = cursor.fetchone()[0]
                except sqlite3.OperationalError:
                    res = 0
                conn.close()

                message.configure(text=f'Số sinh viên đã đăng ký: {res}')
                fetch_attendance_by_date(datetime.datetime.today().strftime('%Y-%m-%d'))
                load_students()

    btn_delete = tk.Button(student_win, text="Xóa", command=delete_student, bg="red", fg="white", font=('Arial', 12))
    btn_delete.pack(pady=5)

    btn_exit = tk.Button(student_win, text="Thoát", command=student_win.destroy, bg="gray", fg="white", font=('Arial', 12))
    btn_exit.pack(pady=5)

######################################################################################

def clear():
    txt.delete(0, 'end')
    res = "1)Take Images  >>>  2)Save Profile"
    message1.configure(text=res)


def clear2():
    txt2.delete(0, 'end')
    res = "1)Take Images  >>>  2)Save Profile"
    message1.configure(text=res)

#######################################################################################

def create_database():
    conn = sqlite3.connect("students.db")
    cursor = conn.cursor()
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS students (
            student_id TEXT PRIMARY KEY,
            name TEXT NOT NULL
        )
    ''')
    conn.commit()
    conn.close()

def create_course_table():
    conn = sqlite3.connect("students.db")
    cursor = conn.cursor()
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS courses (
            course_id TEXT PRIMARY KEY,
            course_name TEXT NOT NULL
        )
    ''')
    conn.commit()
    conn.close()

def load_courses_to_dropdown():
    conn = sqlite3.connect("students.db")
    cursor = conn.cursor()
    cursor.execute("SELECT course_id, course_name FROM courses ORDER BY course_id")
    rows = cursor.fetchall()
    conn.close()
    values = [f"{r[0]} - {r[1]}" for r in rows]
    course_dropdown['values'] = values
    if values:
        course_dropdown.current(0)

###################################################################################

def save_to_database(student_id, name):
    conn = sqlite3.connect("students.db")
    cursor = conn.cursor()
    
    cursor.execute("SELECT * FROM students WHERE student_id = ?", (student_id,))
    existing = cursor.fetchone()
    
    if existing:
        mess.showinfo("Thông báo", f"Mã số sinh viên {student_id} đã tồn tại!")
    else:
        cursor.execute("INSERT INTO students (student_id, name) VALUES (?, ?)", (student_id, name))
        conn.commit()
    
    conn.close()

###################################################################################

def TakeImages():
    check_haarcascadefile()
    assure_path_exists("Dataset/")
    
    create_database()
    
    student_id = txt.get()
    name = txt2.get()
    name = remove_accents(name)
    
    if not (student_id.isdigit() and len(student_id) == 10):
        mess.showinfo("Thông báo", "Mã số sinh viên phải gồm đúng 10 chữ số và không được bỏ trống!")
        return
    
    conn = sqlite3.connect("students.db")
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM students WHERE student_id = ?", (student_id,))
    existing = cursor.fetchone()
    conn.close()
    if existing:
        mess.showinfo("Thông báo", f"Mã số sinh viên {student_id} đã tồn tại!")
        return
    
    if name.replace(" ", "").isalpha():
        cam = cv2.VideoCapture(0)
        harcascadePath = "haarcascade_frontalface_default.xml"
        detector = cv2.CascadeClassifier(harcascadePath)
        sampleNum = 0

        while True:
            ret, img = cam.read()
            img = cv2.flip(img, 1)
            gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
            faces = detector.detectMultiScale(gray, 1.3, 5)

            for (x, y, w, h) in faces:
                cv2.rectangle(img, (x, y), (x + w, y + h), (255, 0, 0), 2)
                sampleNum += 1
                cv2.imwrite(f"Dataset/{name}.{student_id}.{sampleNum}.jpg", gray[y:y+h, x:x+w])
                cv2.imshow('Taking Images', img)

            if cv2.waitKey(100) & 0xFF == ord('q') or sampleNum > 100:
                break

        cam.release()
        cv2.destroyAllWindows()
        save_to_database(student_id, name)

    else:
        mess.showinfo("Thông báo", "Tên phải hợp lệ và không được bỏ trống!")

########################################################################################

def TrainImages():
    check_haarcascadefile()
    assure_path_exists("Models/")
    
    recognizer = cv2.face.LBPHFaceRecognizer_create()
    harcascadePath = "haarcascade_frontalface_default.xml"
    detector = cv2.CascadeClassifier(harcascadePath)
    
    faces, Ids = getImagesAndLabels("Dataset")
    
    if len(faces) == 0:
        mess.showinfo("Thông báo", "Vui lòng cung cấp đầy đủ thông tin!")
        return
    
    recognizer.train(faces, np.array(Ids, dtype=np.int32))
    recognizer.save("Models/Trainner.yml")

    txt.delete(0, END)
    txt2.delete(0, END)
    
    mess.showinfo("Thông báo", "Lưu thông tin sinh viên thành công!")
    message.configure(text=f"Số sinh viên đã đăng ký: {len(set(Ids))}")

def getImagesAndLabels(path):
    imagePaths = [os.path.join(path, f) for f in os.listdir(path) if f.endswith(".jpg")]
    faces = []
    Ids = []
    id_map = {}
    
    conn = sqlite3.connect("students.db")
    cursor = conn.cursor()
    
    for imagePath in imagePaths:
        try:
            pilImage = Image.open(imagePath).convert('L')
            imageNp = np.array(pilImage, 'uint8')

            file_name = os.path.basename(imagePath)
            student_id = file_name.split(".")[1]

            cursor.execute("SELECT * FROM students WHERE student_id = ?", (student_id,))
            student = cursor.fetchone()

            if student:
                face_id = abs(hash(student_id)) % (2**31)
                faces.append(imageNp)
                Ids.append(face_id)
                id_map[str(face_id)] = student_id

        except Exception as e:
            print(f"Lỗi xử lý ảnh {imagePath}: {e}")

    conn.close()

    with open("id_map.json", "w") as f:
        json.dump(id_map, f)

    return faces, Ids

###########################################################################################

def TrackImages(late=False):  # late=True khi bấm nút "ĐIỂM DANH TRỄ"
    check_haarcascadefile()
    for k in tv.get_children():
        tv.delete(k)
    
    # Kiểm tra môn học
    try:
        selected_course = course_var.get()
    except:
        selected_course = ''
    if not selected_course:
        mess.showwarning("Thiếu môn học", "Vui lòng chọn môn học trước khi điểm danh!")
        return

    course_id = selected_course.split(" - ")[0].strip()

    # Load model
    recognizer = cv2.face.LBPHFaceRecognizer_create()
    model_path = "Models/Trainner.yml"
    if not os.path.isfile(model_path):
        mess._show(title='Thiếu dữ liệu', message='Vui lòng bấm "Lưu Hồ Sơ" để tạo dữ liệu nhận diện!')
        return
    recognizer.read(model_path)

    faceCascade = cv2.CascadeClassifier("haarcascade_frontalface_default.xml")
    if os.path.exists("id_map.json"):
        with open("id_map.json", "r") as f:
            id_map = json.load(f)
    else:
        id_map = {}

    conn = sqlite3.connect("students.db")
    cursor = conn.cursor()

    # Tạo bảng attendance có cột status (nếu chưa có thì tự thêm)
    cursor.execute("""CREATE TABLE IF NOT EXISTS attendance (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        student_id TEXT, 
        name TEXT, 
        course_id TEXT, 
        date TEXT, 
        time TEXT,
        status TEXT DEFAULT 'Có mặt'
    )""")
    cursor.execute("PRAGMA table_info(attendance)")
    columns = [info[1] for info in cursor.fetchall()]
    if 'status' not in columns:
        cursor.execute("ALTER TABLE attendance ADD COLUMN status TEXT DEFAULT 'Có mặt'")
    conn.commit()

    cam = cv2.VideoCapture(0)
    font = cv2.FONT_HERSHEY_SIMPLEX

    while True:
        ret, im = cam.read()
        if not ret:
            break
        im = cv2.flip(im, 1)
        gray = cv2.cvtColor(im, cv2.COLOR_BGR2GRAY)
        faces = faceCascade.detectMultiScale(gray, 1.2, 5)

        for (x, y, w, h) in faces:
            cv2.rectangle(im, (x, y), (x + w, y + h), (225, 0, 0), 2)
            serial, conf = recognizer.predict(gray[y:y + h, x:x + w])

            if conf < 50:
                ts = time.time()
                date = datetime.datetime.fromtimestamp(ts).strftime('%d-%m-%Y')
                timeStamp = datetime.datetime.fromtimestamp(ts).strftime('%H:%M:%S')

                student_id = id_map.get(str(serial))
                if student_id:
                    cursor.execute("SELECT name FROM students WHERE student_id=?", (student_id,))
                    result = cursor.fetchone()
                    if result:
                        name = result[0]
                        
                        # =================================

                        status_text = "Đi muộn" if late else "Có mặt"
                        speak_vietnamese(f"Chào mừng {name} đã điểm danh {status_text.lower()}!")

                        # XÁC ĐỊNH TRẠNG THÁI TẠI ĐÂY (đúng chỗ rồi nhé!)
                        status_text = "Đi muộn" if late else "Có mặt"

                        # Âm thanh điểm danh
                        speak_vietnamese(f"Chào mừng {name} đã điểm danh {status_text.lower()}!")

                        # Kiểm tra đã điểm danh hôm nay chưa
                        cursor.execute("""
                            SELECT 1 FROM attendance 
                            WHERE student_id=? AND date=? AND course_id=?
                        """, (student_id, date, course_id))
                        
                        if not cursor.fetchone():  # Chưa điểm danh → lưu mới
                            cursor.execute("""
                                INSERT INTO attendance 
                                (student_id, name, course_id, date, time, status) 
                                VALUES (?, ?, ?, ?, ?, ?)
                            """, (student_id, name, course_id, date, timeStamp, status_text))
                            conn.commit()
                            # ================= CHỤP ẢNH BẰNG CHỨNG – CHỈ 1 LẦN DUY NHẤT =================
                            if not cursor.fetchone():  # ← Chỉ chụp khi điểm danh lần đầu trong ngày
                                if not os.path.exists("Proof"):
                                    os.makedirs("Proof")

                                status_file = "DI_MUON" if late else "DUNG_GIO"
                                safe_name = "".join(c for c in name if c.isalnum() or c in " _-")[:25]

                                # Thêm mili giây để KHÔNG BAO GIỜ trùng tên
                                now = datetime.datetime.now()
                                ms = now.strftime("%f")[:-3]  # chỉ lấy 3 số mili giây
                                unique_time = now.strftime("%H-%M-%S") + f"-{ms}"

                                filename = f"Proof/[{date}]_[{unique_time}]_{safe_name}_{student_id}_{status_file}.jpg"
                                
                                success = cv2.imwrite(filename, im)
                                if success:
                                    print(f"ĐÃ LƯU ẢNH BẰNG CHỨNG: {filename}")
                                else:
                                    print("LỖI: Không lưu được ảnh bằng chứng!")
                            # ============================================================================
                        # Hiển thị trên camera
                        color = (0, 255, 0) if not late else (0, 165, 255)  # xanh = đúng giờ, cam = đi muộn
                        cv2.putText(im, f"{name} ({student_id}) - {status_text}", 
                                    (x, y + h + 30), font, 0.8, color, 2)
                    else:
                        cv2.putText(im, "Unknown", (x, y + h + 30), font, 0.8, (0, 0, 255), 2)
                else:
                    cv2.putText(im, "Unknown", (x, y + h + 30), font, 0.8, (0, 0, 255), 2)
            else:
                cv2.putText(im, "Unknown", (x, y + h + 30), font, 0.8, (0, 0, 255), 2)

        mode_text = "ĐI MUỘN" if late else "ĐÚNG GIỜ"
        cv2.imshow(f'ĐIỂM DANH - Chế độ: {mode_text} - Nhấn Q để thoát', im)
        if cv2.waitKey(1) == ord('q'):
            break

    cam.release()
    cv2.destroyAllWindows()
    conn.close()

    # Cập nhật lại bảng điểm danh
    fetch_attendance_by_date(datetime.datetime.today().strftime('%Y-%m-%d'))

###########################################################################################

def fetch_attendance_by_date(selected_date):
    # Xóa dữ liệu cũ trong Treeview
    for row in tv.get_children():
        tv.delete(row)

    # Chuyển định dạng ngày
    selected_date_obj = datetime.datetime.strptime(selected_date, '%Y-%m-%d')
    formatted_date = selected_date_obj.strftime('%d-%m-%Y')

    conn = sqlite3.connect("students.db")
    cursor = conn.cursor()

    try:
        selected_course = course_var.get()
    except NameError:
        selected_course = ''

    try:
        if selected_course:
            course_id = selected_course.split(" - ")[0].strip()
            query = """
                SELECT student_id, name, date, time, status 
                FROM attendance 
                WHERE date = ? AND course_id = ? 
                ORDER BY time DESC
            """
            cursor.execute(query, (formatted_date, course_id))
        else:
            query = """
                SELECT student_id, name, date, time, status 
                FROM attendance 
                WHERE date = ? 
                ORDER BY time DESC
            """
            cursor.execute(query, (formatted_date,))

        records = cursor.fetchall()
        for row in records:
            # Đảm bảo luôn có status (tránh lỗi dữ liệu cũ)
            status = row[4] if len(row) >= 5 and row[4] else "Có mặt"
            tv.insert('', 'end', text=row[0], values=(row[1], row[2], row[3], status))

    except sqlite3.OperationalError as e:
        print("Lỗi fetch:", e)
    finally:
        conn.close()
############################################################################################

def export_to_excel(selected_date):
    conn = sqlite3.connect("students.db")
    cursor = conn.cursor()

    selected_date_obj = datetime.datetime.strptime(selected_date, '%Y-%m-%d')
    formatted_date = selected_date_obj.strftime('%d-%m-%Y')

    try:
        try:
            selected_course = course_var.get()
        except NameError:
            selected_course = ''

        if selected_course:
            course_id = selected_course.split(" - ")[0].strip()
            safe_course_name = selected_course.replace(" ", "_").replace("-", "_").replace("/", "_")
            file_name = f"attendance_{safe_course_name}_{formatted_date}.xlsx"
            cursor.execute(
                "SELECT student_id, name, date, time, status FROM attendance WHERE date = ? AND course_id = ?",
                (formatted_date, course_id)
            )
        else:
            file_name = f"attendance_{formatted_date}.xlsx"
            cursor.execute(
                "SELECT student_id, name, date, time, status FROM attendance WHERE date = ?",
                (formatted_date,)
            )

        records = cursor.fetchall()

        if not records:
            mess.showinfo("Thông báo", "Không có dữ liệu để xuất.")
            return

        file_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            initialfile=file_name
        )

        if file_path:
            wb = openpyxl.Workbook()
            sheet = wb.active
            sheet.title = "Điểm danh"
            # THÊM CỘT TRẠNG THÁI
            sheet.append(['Mã sinh viên', 'Họ tên', 'Ngày', 'Giờ', 'Trạng thái'])

            for row in records:
                status = row[4] if len(row) >= 5 and row[4] else "Có mặt"
                sheet.append([row[0], row[1], row[2], row[3], status])

            wb.save(file_path)
            mess.showinfo("Thành công", f"Đã xuất file Excel:\n{file_path}")

    except Exception as e:
        mess.showerror("Lỗi", f"Không thể xuất file: {e}")
    finally:
        conn.close()

###########################################################################################

launcher.mainloop()