import tkinter as tk
from tkinter import messagebox
import time
import openpyxl
from datetime import datetime
import threading
import sys

# محاولة استيراد winsound لنظام Windows
try:
    import winsound
    IS_WINDOWS = True
except ImportError:
    IS_WINDOWS = False
    
# دالة تشغيل الصوت
def play_beep(type='start'):
    if not IS_WINDOWS:
        return

    if type == 'start':
        freq = 1500
        duration = 300
    elif type == 'end':
        freq = 2000
        duration = 500
    else:
        return

    try:
        winsound.Beep(freq, duration)
    except Exception as e:
        print(f"Winsound Beep Failed: {e}")

# --- 1. ثوابت وبيانات الاختبار (Constants and Test Data) ---
EXCEL_COLUMNS = [
    "ت", "الاسم", "الوقت", "التاريخ", "الجنس", "العمر", "اليد المستخدمة", "اللعبة",
    "التخصص", "عدد المحاولات الصحيحة", "معدل زمن المحاولات الصحيحة",
    "مجموع زمن المحاولات الصحيحة", "عدد المحاولات الخاطئة",
    "معدل زمن المحاولات الخاطئة", "مجموع زمن المحاولات الخاطئة"
]

KEY_MAPS = {
    "اليمين_امام": [('i', 7), ('v', 7), ('p', 7), ('o', 7)], 
    "اليمين_خلف": [('o', 7), ('p', 7), ('v', 7), ('i', 7)],
    "اليسار_امام": [('4', 7), ('3', 7), ('8', 7), ('7', 7)],
    "اليسار_خلف": [('7', 7), ('8', 7), ('3', 7), ('4', 7)],
}

LEFT_HAND_KEYS = {'4', '3', '8', '7'} 
RIGHT_HAND_KEYS = {'i', 'v', 'p', 'o'} 

TEST_DURATION = 20.0

# التسلسل الإجباري يبدأ الآن بـ "اليمين_امام"
TEST_SEQUENCE = [
    "اليمين_امام", "اليسار_امام", "اليمين_خلف", "اليسار_خلف",
    "اليمين_يسار_امام", "اليمين_يسار_خلف", "يمين_امام_يسار_خلف", "يسار_امام_يمين_خلف"
]

# --- 2. نموذج بيانات المستخدم (User Data Model) ---
class UserData:
    def __init__(self):
        self.session_id = 0
        self.test_data = {}
        self.user_info = {} 

# --- 3. المنطق الأساسي للاختبار (Core Test Logic) ---
class TestManager:
    def __init__(self, user_data_model, root):
        self.user_data = user_data_model
        self.root = root
        self.test_active = False
        self.current_test_type = ""
        self.current_sequence = []
        self.current_step = 0
        self.start_time = 0.0
        self.last_key_time = 0.0
        self.correct_attempts = 0
        self.correct_times = []
        self.wrong_attempts = 0
        self.wrong_times = []
        self.timer_id = None
        self._timeout_id = None
        self.stimulus_delay = 0.00000 

    def start_test(self, test_type):
        if self.test_active:
            messagebox.showwarning("تنبيه", "الاختبار قيد التشغيل بالفعل.")
            return
        
        # التأكد من أن الاختبار المُراد بدءه هو التالي في التسلسل أو هو الاختبار الأول
        current_index = self.root.test_sequence.index(test_type)
        if current_index > 0 and self.root.test_sequence[current_index - 1] not in self.user_data.test_data:
            messagebox.showerror("خطأ في التسلسل", "الرجاء إكمال الاختبار السابق قبل البدء بهذا الاختبار.")
            return

        user_info = self.root.get_user_info()
        if not all(user_info.values()):
            messagebox.showerror("خطأ", "الرجاء إدخال جميع معلومات المستخدم قبل بدء الاختبار.")
            return

        self.user_data.user_info = user_info
        self.current_test_type = test_type
        self.test_active = True
        self.current_step = 0
        self.correct_attempts = 0
        self.correct_times = []
        self.wrong_attempts = 0
        self.wrong_times = []
        self.start_time = time.time()
        self.last_key_time = self.start_time

        keys_list = self._get_keys_for_test(test_type)
        self.current_sequence = keys_list
        
        expected_key = self.current_sequence[0][0]
        messagebox.showinfo("بدء الاختبار", f"بدء اختبار: {test_type}. اضغط المفتاح: **{expected_key}**، ثم تابع التسلسل المحدد بدقة.")
        
        # 🔊 صوت تنبيه عند بدء الاختبار (نغمة قصيرة)
        threading.Thread(target=lambda: play_beep('start')).start()

        # 💥 التعديل لحل مشكلة التركيز (Focus Fix):
        self.root.focus_force() 
        for key, field_data in self.root.info_fields.items():
            if field_data['type'] == 'entry':
                # نطلب من التطبيق إلغاء التركيز على حقول الإدخال إذا كانت محددة
                if self.root.focus_get() == field_data['widget']:
                    field_data['widget'].tk_focusNext().focus_set()
        
        self.root.focus_force() # إعادة التركيز إلى النافذة الرئيسية

        self.root.bind('<Key>', self.on_key_press)

        self.timer_id = self.root.after(int(TEST_DURATION * 1000), self.end_test)
        
        self._set_timeout_check()

    def _get_keys_for_test(self, test_type):
        if test_type in KEY_MAPS:
            return KEY_MAPS[test_type]
        
        # الدوال المشتركة
        if test_type == "اليمين_يسار_امام":
            keys = []
            right_seq = KEY_MAPS["اليمين_امام"]
            left_seq = KEY_MAPS["اليسار_امام"]
            for r, l in zip(right_seq, left_seq):
                keys.append(r); keys.append(l) 
            return keys
            
        elif test_type == "اليمين_يسار_خلف":
            keys = []
            right_seq = KEY_MAPS["اليمين_خلف"]
            left_seq = KEY_MAPS["اليسار_خلف"]
            for r, l in zip(right_seq, left_seq):
                keys.append(r); keys.append(l)
            return keys
            
        elif test_type == "يمين_امام_يسار_خلف":
            keys = []
            right_seq = KEY_MAPS["اليمين_امام"]
            left_seq = KEY_MAPS["اليسار_خلف"]
            for r, l in zip(right_seq, left_seq):
                keys.append(r); keys.append(l) 
            return keys
            
        elif test_type == "يسار_امام_يمين_خلف":
            keys = []
            left_seq = KEY_MAPS["اليسار_امام"]
            right_seq = KEY_MAPS["اليمين_خلف"]
            for l, r in zip(left_seq, right_seq):
                keys.append(l); keys.append(r) 
            return keys
            
        return []

    def on_key_press(self, event):
        if not self.test_active:
            return

        pressed_key_char = event.char.lower()
        current_time = time.time()
        elapsed_time = current_time - self.last_key_time

        if not self.current_sequence:
            return
        
        expected_key_char, distance = self.current_sequence[self.current_step % len(self.current_sequence)]
        
        is_correct = False
        
        is_expected_right = expected_key_char in RIGHT_HAND_KEYS
        is_expected_left = expected_key_char in LEFT_HAND_KEYS
        
        # --- منطق الصرامة الكاملة ---
        if pressed_key_char == expected_key_char:
            is_correct = True
        
        elif (pressed_key_char in RIGHT_HAND_KEYS and is_expected_left) or \
             (pressed_key_char in LEFT_HAND_KEYS and is_expected_right):
            return 
        # ------------------------------------
        
        if is_correct:
            # Correct Attempt
            self._cancel_timeout_check()
            
            self.correct_attempts += 1
            reaction_time = elapsed_time - self.stimulus_delay
            self.correct_times.append(reaction_time)
            
            print(f"✅ CORRECT: Key {pressed_key_char} pressed (Expected: {expected_key_char}), Reaction Time: {reaction_time:.4f} seconds")

            self.current_step += 1
            self.last_key_time = current_time
            
            next_expected_key_char, _ = self.current_sequence[self.current_step % len(self.current_sequence)]
            print(f"Next step: Expected key: {next_expected_key_char}")

            self._set_timeout_check()

        else:
            all_valid_keys = RIGHT_HAND_KEYS.union(LEFT_HAND_KEYS)
            
            if pressed_key_char not in all_valid_keys:
                return
            
            self.wrong_attempts += 1
            reaction_time = elapsed_time - self.stimulus_delay
            self.wrong_times.append(reaction_time)
            
            print(f"❌ WRONG KEY: Pressed {pressed_key_char} instead of {expected_key_char}, Wrong Time: {reaction_time:.4f} seconds (Logic Check)")
            
    def _set_timeout_check(self):
        self._cancel_timeout_check()
        self._timeout_id = self.root.after(5000, self._handle_timeout) 

    def _cancel_timeout_check(self):
        if self._timeout_id:
            self.root.after_cancel(self._timeout_id)
            self._timeout_id = None

    def _handle_timeout(self):
        if self.test_active:
            timeout_duration = time.time() - self.last_key_time
            self.wrong_attempts += 1
            self.wrong_times.append(timeout_duration)
            
            print(f"❌ TIMEOUT: No key pressed after {timeout_duration:.4f} seconds (Wrong Attempt).")
            
            self.last_key_time = time.time()
            self._set_timeout_check()

    def end_test(self):
        if not self.test_active:
            return
            
        self.test_active = False
        self._cancel_timeout_check()
        self.root.unbind('<Key>')
        
        actual_test_duration = time.time() - self.start_time
        
        # 🔊 صوت تنبيه عند نهاية الاختبار (نغمة أطول)
        threading.Thread(target=lambda: play_beep('end')).start()
        
        # --- 4. Advanced Calculations ---
        
        mean_correct_time = sum(self.correct_times) / len(self.correct_times) if self.correct_times else 0.0
        sum_correct_time = sum(self.correct_times)
        mean_wrong_time = sum(self.wrong_times) / len(self.wrong_times) if self.wrong_times else 0.0
        sum_wrong_time = sum(self.wrong_times)
        total_correct_distance = 7 * self.correct_attempts
        total_wrong_distance = 0
        
        time_ratio = mean_correct_time / actual_test_duration if actual_test_duration > 0 else 0
        distance_ratio = 1 
        
        numerator = 100 * 5 * 1 * (time_ratio + distance_ratio)
        denominator = (1 + mean_wrong_time) * (1 + mean_correct_time) + (1 + mean_wrong_time) * (1 + total_wrong_distance)

        final_assessment = numerator / denominator if denominator > 0 else 0.0
        
        # --- 5. Data Storage ---
        current_test = self.current_test_type
        
        result = {
            "test_type": current_test,
            "correct_attempts": self.correct_attempts,
            "mean_correct_time": mean_correct_time,
            "sum_correct_time": sum_correct_time,
            "wrong_attempts": self.wrong_attempts,
            "mean_wrong_time": mean_wrong_time,
            "sum_wrong_time": sum_wrong_time,
            "assessment": final_assessment,
            "time": datetime.now().strftime("%H:%M:%S"),
            "date": datetime.now().strftime("%Y-%m-%d"),
            "distance": total_correct_distance
        }
        
        self.user_data.test_data[current_test] = result
        
        messagebox.showinfo("انتهاء الاختبار", f"انتهى اختبار {current_test}.\nعدد المحاولات الصحيحة: {self.correct_attempts}.\nالتقييم: {final_assessment:.2f}%")
        
        # 🟢 Logic: Unlock the next test in sequence AND check for Auto-Save
        current_index = self.root.test_sequence.index(current_test)
        next_index = current_index + 1
        
        # 💥 التعديل الجديد 1: تعطيل زر الاختبار الحالي بعد الانتهاء منه
        if current_test in self.root.test_buttons:
            self.root.test_buttons[current_test].config(state=tk.DISABLED, fg="gray")

        if next_index < len(self.root.test_sequence):
            next_test_type = self.root.test_sequence[next_index]
            self.root.unlock_next_test(next_test_type)
        elif next_index == len(self.root.test_sequence):
            # 💥 الحفظ التلقائي عند الانتهاء من آخر اختبار
            messagebox.showinfo("انتهاء جميع الاختبارات", "لقد تم إكمال جميع الاختبارات بنجاح. سيتم حفظ النتائج تلقائياً.")
            self.root.display_results()


# --- 6. الواجهة الرسومية (GUI Interface) ---
class Application(tk.Tk):
    def __init__(self, user_data_model):
        super().__init__()
        self.title("اختبار سيادة الدماغية") 
        self.geometry("800x600")
        self.user_data = user_data_model
        self.test_manager = TestManager(self.user_data, self)
        
        self.test_sequence = TEST_SEQUENCE 
        self.test_buttons = {} 
        self.info_fields = {} 
        
        self._create_widgets()
        self._initialize_test_buttons()
        
        self.focus_force() 

    def _create_widgets(self):
        # ----------------------------------------------------
        # 1. معلومات المستخدم 
        info_frame = tk.LabelFrame(self, text="معلومات المستخدم", padx=10, pady=10)
        info_frame.pack(padx=10, pady=10, fill="x")

        fields_data = [
            ("الاسم:", "Text1", "entry"), ("العمر:", "Text2", "entry"),
            ("الجنس:", "List1", "list", ["ذكر", "أنثى"]), ("اليد المستخدمة:", "List2", "list", ["يمين", "يسار"]),
            ("اللعبة:", "List3", "entry"), ("التخصص:", "List4", "entry")
        ]
        
        for i, (label_text, key, type, *options) in enumerate(fields_data):
            label = tk.Label(info_frame, text=label_text)
            label.grid(row=i, column=0, sticky="e", padx=5, pady=2)
            
            if type == "entry":
                var = tk.StringVar()
                entry = tk.Entry(info_frame, textvariable=var)
                entry.grid(row=i, column=1, sticky="we", padx=5, pady=2)
                self.info_fields[key] = {'var': var, 'widget': entry, 'type': 'entry'}
            elif type == "list":
                var = tk.StringVar(value=options[0][0])
                combo = tk.OptionMenu(info_frame, var, *options[0])
                combo.grid(row=i, column=1, sticky="we", padx=5, pady=2)
                self.info_fields[key] = {'var': var, 'widget': combo, 'type': 'list'}
                
        # سحب التركيز من آخر حقل تم إنشاؤه
        self.focus_force()


        # ----------------------------------------------------
        # 2. أزرار بدء الاختبار (مرتبة حسب اليد مرئياً، مع الحفاظ على التسلسل الإجباري)
        test_frame = tk.LabelFrame(self, text="بدء الاختبار (التسلسل الإجباري)", padx=10, pady=10)
        test_frame.pack(padx=10, pady=10, fill="x")
        
        # تعريف الأزرار وتصنيفها حسب اليد للمظهر المرئي
        display_map = {
            # اليد اليمنى (Right Hand) - العمود 1
            "اليمين_امام": {"text": "1. يمين أمام (R-Fwd)", "hand": "right"}, 
            "اليمين_خلف": {"text": "3. يمين خلف (R-Bwd)", "hand": "right"}, 
            "يمين_امام_يسار_خلف": {"text": "7. يمين أمام / يسار خلف (متعاكس)", "hand": "right"},
            
            # اليد اليسرى (Left Hand) - العمود 0
            "اليسار_امام": {"text": "2. يسار أمام (L-Fwd)", "hand": "left"}, 
            "اليسار_خلف": {"text": "4. يسار خلف (L-Bwd)", "hand": "left"}, 
            "يسار_امام_يمين_خلف": {"text": "8. يسار أمام / يمين خلف (متعاكس)", "hand": "left"},
            
            # المشتركة (توزيعها لتوازن الواجهة)
            "اليمين_يسار_امام": {"text": "5. يمين/يسار أمام (R/L-Fwd)", "hand": "right"}, 
            "اليمين_يسار_خلف": {"text": "6. يمين/يسار خلف (R/L-Bwd)", "hand": "left"}, 
        }
        
        # مصفوفة لتتبع الصفوف لكل عمود
        row_tracker = {"left": 0, "right": 0}

        ordered_display_keys = sorted(display_map.keys(), key=lambda k: (display_map[k]['hand'], display_map[k]['text']))
        
        # إعادة إنشاء الأزرار بالتسلسل المرئي
        for test_type in ordered_display_keys:
            info = display_map.get(test_type)
            if not info: continue
            
            btn_text = info["text"]
            hand = info["hand"]
            
            col = 0 if hand == "left" else 1
            row = row_tracker[hand]
            row_tracker[hand] += 1
            
            btn = tk.Button(test_frame, text=btn_text, 
                            command=lambda tt=test_type: self.test_manager.start_test(tt),
                            width=40, state=tk.DISABLED, fg="gray")
            
            btn.grid(row=row, column=col, sticky="we", padx=5, pady=5)
            self.test_buttons[test_type] = btn 
            
        # ----------------------------------------------------
        # 3. أزرار التحكم 
        control_frame = tk.Frame(self)
        control_frame.pack(padx=10, pady=10, fill="x")
        
        # زر عرض البيانات اليدوي (يبقى احتياطياً)
        tk.Button(control_frame, text="عرض البيانات (يدوي)", command=self.display_results).pack(side="left", padx=10)
        tk.Button(control_frame, text="خروج", command=self.destroy).pack(side="right", padx=10)

    def _initialize_test_buttons(self):
        # تفعيل الزر الأول فقط في البداية
        first_test = self.test_sequence[0] 
        if first_test in self.test_buttons:
            self.test_buttons[first_test].config(state=tk.NORMAL, fg="black")

    def unlock_next_test(self, next_test_type):
        """يفتح زر الاختبار التالي في التسلسل"""
        if next_test_type in self.test_buttons:
            self.test_buttons[next_test_type].config(state=tk.NORMAL, fg="black")
            
    def get_user_info(self):
        # تم تحديث هذه الدالة لقراءة القيم المخزنة في الـ var
        return {k: v['var'].get() for k, v in self.info_fields.items()}

    def display_results(self):
        if not self.user_data.test_data:
            messagebox.showinfo("عرض البيانات", "لا توجد نتائج اختبار بعد لحفظها.")
            return
        
        # --- إنشاء اسم الملف ---
        user_info = self.get_user_info()
        name = user_info.get("Text1", "UnknownUser").replace(" ", "_")
        
        first_test_type = next(iter(self.user_data.test_data), "")

        if "امام" in first_test_type:
            direction = "امام"
        elif "خلف" in first_test_type:
            direction = "خلف"
        else:
            direction = "متعدد"
            
        date_str = datetime.now().strftime('%Y%m%d_%H%M%S')
        
        # تنسيق الاسم: [الاسم]_[الاتجاه]_Test_[التاريخ].xlsx
        file_name = f"{name}_{direction}_Test_{date_str}.xlsx"
        
        # ----------------------------------------------

        try:
            self._export_to_excel(file_name)
            messagebox.showinfo("حفظ البيانات", f"تم حفظ البيانات بنجاح في ملف: **{file_name}**")
        except Exception as e:
             messagebox.showerror("خطأ في التصدير", f"فشل حفظ ملف Excel: {e}")

    def _export_to_excel(self, file_name):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "نتائج الاختبارات المجمعة"
        ws.append(EXCEL_COLUMNS)
        
        session_counter = 1 
        
        for test_type, result in self.user_data.test_data.items():
            if not result:
                continue
                
            row_data = [
                session_counter,
                self.user_data.user_info.get("Text1", ""),
                result.get("time", ""),
                result.get("date", ""),
                self.user_data.user_info.get("List1", ""),
                self.user_data.user_info.get("Text2", ""),
                test_type, 
                self.user_data.user_info.get("List3", ""),
                self.user_data.user_info.get("List4", ""),
                result.get("correct_attempts", 0),
                result.get("mean_correct_time", 0.0),
                result.get("sum_correct_time", 0.0),
                result.get("wrong_attempts", 0),
                result.get("mean_wrong_time", 0.0),
                result.get("sum_wrong_time", 0.0)
            ]
            
            ws.append(row_data)
            session_counter += 1

        for test_type, result in self.user_data.test_data.items():
            if result:
                short_name = test_type.replace("_", " ") 
                ws_detail = wb.create_sheet(title=f"بيانات {short_name}")
                
                ws_detail.append([
                    "نوع الاختبار", "التقييم (%)", "معدل زمن صحيح (ث)", "مجموع زمن صحيح (ث)", 
                    "عدد محاولات صحيحة", "معدل زمن خاطئ (ث)", "عدد محاولات خاطئة"
                ])
                
                ws_detail.append([
                    test_type,
                    result.get("assessment", 0.0),
                    result.get("mean_correct_time", 0.0),
                    result.get("sum_correct_time", 0.0),
                    result.get("correct_attempts", 0),
                    result.get("mean_wrong_time", 0.0),
                    result.get("wrong_attempts", 0)
                ])

        wb.save(file_name)

# --- 7. نقطة البدء (Main Execution) ---
if __name__ == "__main__":
    user_data = UserData()
    app = Application(user_data)
    app.mainloop()
