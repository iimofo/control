import tkinter as tk
import time
import threading
import pandas as pd
import os
# 🚀 لاستخدام pd.ExcelWriter في وضع الإضافة، نحتاج مكتبة openpyxl
from openpyxl import load_workbook 

class App:
    # تحديد اسم ملف Excel ثابت
    EXCEL_FILE_NAME = "Test_Results_Database.xlsx" 

    def __init__(self, master):
        self.master = master
        master.title("Control System")

        # متغيرات التسلسل والمسافة
        self.sequence = []
        self.total_distance_test1 = 0
        self.total_distance_test2 = 0
        self.current_test = 0  # 1 = اختبار أول, 2 = اختبار ثاني

        # إنشاء الواجهة
        self.frame = tk.Frame(master)
        self.frame.grid(padx=20, pady=20)

        self.create_widgets()

        # bind_all للكيبورد، أفضل طريقة سهلة
        master.bind_all("<KeyPress>", self.key_input)

    def create_widgets(self):
        # Labels + Entries
        labels = ["اسم الطالب:", "الجنس:", "العمر:", "اللعبة:", "التخصص:", "اليد المستخدمة:"]
        self.labels_text = labels 
        self.entries = []
        for i, lbl in enumerate(labels):
            tk.Label(self.frame, text=lbl).grid(row=i, column=0, sticky="w")
            entry = tk.Entry(self.frame, width=40)
            entry.grid(row=i, column=1, pady=3)
            self.entries.append(entry)

        # أوامر الاختبارات
        tk.Button(self.frame, text="الأمر الأول: اختبار السرعة الأول (20 ثانية)",
                  command=self.cmd1).grid(row=6, column=0, columnspan=2, pady=10)

        tk.Button(self.frame, text="الأمر الثاني: اختبار جديد + مقارنة",
                  command=self.cmd2).grid(row=7, column=0, columnspan=2, pady=10)

        tk.Button(self.frame, text="الأمر الثالث: تصدير البيانات إلى Excel",
                  command=self.cmd3).grid(row=8, column=0, columnspan=2, pady=10)

        tk.Button(self.frame, text="الأمر الرابع: خروج",
                  command=self.master.quit).grid(row=9, column=0, columnspan=2, pady=10)

        # Result
        tk.Label(self.frame, text="النتيجة:").grid(row=10, column=0, sticky="w")
        self.result = tk.Entry(self.frame, width=40)
        self.result.grid(row=10, column=1)

    # =========================================================
    # ======== استلام ضغط الكيبورد (مع منطق العقوبة) ========
    # =========================================================
    def key_input(self, event):
        if self.current_test == 0:
            return

        key_pressed = event.keysym
        
        if key_pressed not in ["1", "2", "3", "4"]:
            return

        try:
            key_num = int(key_pressed)
        except ValueError:
            return

        expected_next = (len(self.sequence) + 1) % 4
        if expected_next == 0: expected_next = 4 

        if key_num == expected_next:
            self.sequence.append(key_num)

            if self.sequence == [1, 2, 3, 4]:
                distance_increase = 32
                if self.current_test == 1:
                    self.total_distance_test1 += distance_increase
                elif self.current_test == 2:
                    self.total_distance_test2 += distance_increase

                self.sequence = []

        elif len(self.sequence) > 0 and key_num == self.sequence[-1]:
            pass
            
        else:
            if len(self.sequence) > 0:
                self.sequence = [1]
            else:
                self.sequence = [] 

    # =========================================================
    # ======== الأمر الأول (بدء الاختبار 1) ========
    # =========================================================
    def cmd1(self):
        self.current_test = 1
        self.total_distance_test1 = 0
        self.sequence = []
        self.master.focus_set() 
        threading.Thread(target=self.run_test1).start()

    def run_test1(self):
        start = time.time()
        while time.time() - start <= 20:
            time.sleep(0.1)
        self.result.delete(0, tk.END)
        self.result.insert(0, f"نتيجة الاختبار الأول: {self.total_distance_test1} سم")
        self.current_test = 0

    # =========================================================
    # ======== الأمر الثاني (بدء الاختبار 2 والمقارنة) ========
    # =========================================================
    def cmd2(self):
        self.current_test = 2
        self.total_distance_test2 = 0
        self.sequence = []
        self.master.focus_set() 
        threading.Thread(target=self.run_test2).start()

    def run_test2(self):
        start = time.time()
        while time.time() - start <= 20:
            time.sleep(0.1)

        diff = self.total_distance_test2 - self.total_distance_test1
        comparison = (
            f"اختبار 1: {self.total_distance_test1} سم | "
            f"اختبار 2: {self.total_distance_test2} سم | "
            f"الفرق: {diff} سم"
        )

        self.result.delete(0, tk.END)
        self.result.insert(0, comparison)
        self.current_test = 0
        
    # =========================================================
    # ======== الأمر الثالث (تصدير وإضافة إلى نفس ملف Excel) ========
    # =========================================================
    def cmd3(self):
        try:
            # 1. جمع بيانات الطالب الحالية ونتائج الاختبار
            current_data_dict = {
                "اسم الطالب": self.entries[0].get(),
                "الجنس": self.entries[1].get(),
                "العمر": self.entries[2].get(),
                "اللعبة": self.entries[3].get(),
                "التخصص": self.entries[4].get(),
                "اليد المستخدمة": self.entries[5].get(),
                "نتيجة الاختبار 1 (سم)": self.total_distance_test1,
                "نتيجة الاختبار 2 (سم)": self.total_distance_test2,
                "وقت التسجيل": time.strftime('%Y-%m-%d %H:%M:%S')
            }
            
            # تحويل البيانات إلى DataFrame (صف واحد)
            new_entry_df = pd.DataFrame([current_data_dict])
            
            # 2. تحديد وضع الكتابة (الكتابة الجديدة أو الإضافة)
            
            if not os.path.exists(self.EXCEL_FILE_NAME):
                # إذا لم يكن الملف موجودًا (أول تشغيل)، نكتبه بالوضع العادي (مع العناوين)
                new_entry_df.to_excel(self.EXCEL_FILE_NAME, index=False, header=True)
                
            else:
                # إذا كان الملف موجودًا، نستخدم ExcelWriter للإضافة (بدون مسح العناوين)
                
                # إنشاء كائن الكاتب في وضع الإضافة ('a')
                with pd.ExcelWriter(self.EXCEL_FILE_NAME, engine='openpyxl', mode='a', if_sheet_exists='overlay') as writer:
                    
                    # تحميل ورقة العمل للحصول على آخر سطر
                    book = writer.book
                    sheet_name = book.sheetnames[0]
                    
                    # حساب السطر الذي سيبدأ فيه الإضافة (بعد آخر سطر بيانات موجود)
                    startrow = book[sheet_name].max_row
                    
                    # كتابة البيانات الجديدة بدءًا من السطر التالي (بدون العناوين)
                    new_entry_df.to_excel(
                        writer, 
                        sheet_name=sheet_name, 
                        startrow=startrow, 
                        index=False, 
                        header=False 
                    )
                
            # 3. عرض النتيجة
            self.result.delete(0, tk.END)
            self.result.insert(0, f"تم إضافة بيانات الطالب بنجاح إلى: {self.EXCEL_FILE_NAME}")

        except ImportError:
            self.result.delete(0, tk.END)
            self.result.insert(0, "خطأ: مطلوب تثبيت مكتبات 'pandas' و 'openpyxl'.")
        except Exception as e:
            self.result.delete(0, tk.END)
            self.result.insert(0, f"حدث خطأ أثناء التصدير: {e}")


root = tk.Tk()
app = App(root)
root.mainloop()
