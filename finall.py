import tkinter as tk
from tkinter import messagebox
from PIL import Image, ImageTk, ImageFilter 
import pandas as pd
import time
import os
import random
import numpy as np
from datetime import datetime
import pandas as pd
import random

ALL_EMOTIONS = ["شادی", "ترس", "خشم", "انزجار", "غم", "تعجب", "خنثی"]

CONTROL_EMOTIONS_BASE = ["شادی", "ترس", "خشم", "غم", "تعجب"] 
EMOTIONS = ALL_EMOTIONS
BLOCK_SIZE = 10
BREAK_AFTER = 5
BREAK_TIME_SECONDS = 30 
DEFAULT_AGE = 6 
DEFAULT_CLASS = "نامشخص"

EMOTION_MAPPING = {
    'Happiness': 'شادی',
    'Joy': 'شادی',
    'Fear': 'ترس',
    'Anger': 'خشم',
    'Disgust': 'انزجار',
    'Sadness': 'غم',
    'Surprise': 'تعجب',
    'Neutral': 'خنثی',
}

EMOJI_MAP = {
    "شادی": "😄",
    "غم": "😢",
    "خشم": "😡",
    "ترس": "😨",
    "تعجب": "😮",
    "انزجار": "🤢",
    "خنثی": "😐"
}

def load_data(app):
    """بارگذاری داده های آزمون، پیش پردازش و تعیین دشواری سوالات"""
    try:
        df = pd.read_excel('haiejan.xlsx') 
    except FileNotFoundError:
        app.show_custom_message("خطای داده", "فایل haiejan.xlsx پیدا نشد! لطفا آن را بررسی کنید.", is_error=True)
        return pd.DataFrame()
    except Exception as e:
        app.show_custom_message("خطای داده", f"خطا در خواندن haiejan.xlsx: {e}", is_error=True)
        return pd.DataFrame()
    
 
    df['IntendedScore'] = 0.0
    for index, row in df.iterrows():
        intended_emotion_en = row['IntendedExpression'] 

        if intended_emotion_en in df.columns:
            score = pd.to_numeric(row[intended_emotion_en], errors='coerce')
            df.loc[index, 'IntendedScore'] = score
            
    df = df.dropna(subset=['IntendedScore'])
    
    if df.empty or len(df) < 5: 
        app.show_custom_message("خطای داده", "داده‌های عددی کافی برای محاسبه دشواری در haiejan.xlsx یافت نشد.", is_error=True)
        return pd.DataFrame()
        
    q_low = df['IntendedScore'].quantile(0.1) 
    q_med_low = df['IntendedScore'].quantile(0.3) 
    q_med_high = df['IntendedScore'].quantile(0.7) 
    
    df['DifficultyLevel'] = 'Medium'
    

    df.loc[df['IntendedScore'] < q_low, 'DifficultyLevel'] = 'Hard' 

    df.loc[(df['IntendedScore'] >= q_low) & (df['IntendedScore'] < q_med_low), 'DifficultyLevel'] = 'MediumHard' 

    
    return df
def get_next_azmon_id():
    
    try:
        if os.path.exists('person.xlsx'):
            df = pd.read_excel('person.xlsx')
            if not df.empty and 'azmon_id' in df.columns:
               
                max_id = df['azmon_id'].max()
                if pd.isna(max_id):
                    return 1
                return int(max_id) + 1
            else:
                return 1
        else:
            return 1
    except Exception as e:
        print(f"خطا در تعیین azmon_id بعدی: {e}")
        return 1
   
def save_person_info_to_qalat_on_register(name, azmon_id):

    try:

        new_row = pd.DataFrame([{
            'نام': name,
            'azmon_id': azmon_id,
            'اشتباهات': ''
        }])

        if os.path.exists('qalat.xlsx'):
            try:
                df_qalat = pd.read_excel('qalat.xlsx')
            except:
                df_qalat = pd.DataFrame()
        else:
            df_qalat = pd.DataFrame()


        for col in ['نام', 'azmon_id', 'اشتباهات']:
            if col not in df_qalat.columns:
                df_qalat[col] = pd.NA


        df_qalat['azmon_id'] = pd.to_numeric(df_qalat['azmon_id'], errors='coerce')

        if azmon_id not in df_qalat['azmon_id'].values:
            df_qalat = pd.concat([df_qalat, new_row], ignore_index=True)

        df_qalat.to_excel('qalat.xlsx', index=False)

    except Exception as e:
        print(f"خطا در ایجاد رکورد اولیه در qalat.xlsx: {e}")
              
def save_person_info(name, age, gender, grade_class, azmon_id, is_new_registration=True):

    try:

        new_row_data = {
            'نام': name, 
            'سن': age, 
            'جنسیت': gender, 
            'کلاس/پایه': grade_class,
            'azmon_id': azmon_id,
            'زمان ثبت': datetime.now().isoformat(),
            'Total_RT_Seconds': 0.0,
            'Total_Questions': 0,
            'Average_RT': 0.0,
            'آزمون_1': 0 
        }
        
        df_new_row = pd.DataFrame([new_row_data])
        

        if os.path.exists('person.xlsx'):
            existing_df = pd.read_excel('person.xlsx')
            

            if not is_new_registration:
                user_rows_indices = existing_df[existing_df['azmon_id'] == azmon_id].index
                if not user_rows_indices.empty:
                    last_row_index = user_rows_indices[-1]
                    existing_df.loc[last_row_index, 'نام'] = name
                    existing_df.loc[last_row_index, 'سن'] = age
                    existing_df.loc[last_row_index, 'جنسیت'] = gender
                    existing_df.loc[last_row_index, 'کلاس/پایه'] = grade_class
                    existing_df.loc[last_row_index, 'زمان ثبت'] = datetime.now().isoformat()
                    df = existing_df
                else:
                    df = pd.concat([existing_df, df_new_row], ignore_index=True)
            else:
                df = pd.concat([existing_df, df_new_row], ignore_index=True)
        else:
            df = df_new_row


        if 'آزمون_1' not in df.columns:
            df['آزمون_1'] = 0

        df.to_excel('person.xlsx', index=False)
        print(f"✅ اطلاعات کاربر {name} ذخیره شد (azmon_id: {azmon_id})")

    except Exception as e:
        print(f"ذخیره/بروزرسانی اطلاعات فرد با مشکل مواجه شد: {e}")
   
def load_participant_data(name, grade_class, azmon_id=None):
    """💥 بارگذاری اطلاعات کاربر موجود بر اساس نام و کلاس (و در صورت وجود azmon_id)"""
    try:
        if os.path.exists('person.xlsx'):
            person_df = pd.read_excel('person.xlsx')
            

            name_col = 'نام' if 'نام' in person_df.columns else ('name' if 'name' in person_df.columns else None) 
            class_col = 'کلاس/پایه' if 'کلاس/پایه' in person_df.columns else ('grade_class' if 'grade_class' in person_df.columns else None)
            id_col = 'azmon_id' if 'azmon_id' in person_df.columns else ('شماره آزمون' if 'شماره آزمون' in person_df.columns else None)
                 
            if name_col is None or class_col is None or id_col is None:
                print("ستون‌های لازم در person.xlsx یافت نشد.")
                return None 


            user_rows = person_df[
                (person_df[name_col].astype(str).str.strip().str.lower() == name.lower()) &
                (person_df[class_col].astype(str).str.strip().str.lower() == str(grade_class).lower())
            ]
            
            if user_rows.empty:
                return None


            if azmon_id is not None:
                try:
                    user_rows = user_rows[pd.to_numeric(user_rows[id_col], errors='coerce') == int(azmon_id)]
                except ValueError:
                    return None


            if not user_rows.empty:
                if 'زمان ثبت' in user_rows.columns:
                    user_info = user_rows.sort_values(by='زمان ثبت', ascending=False).iloc[0]
                else:
                    user_info = user_rows.iloc[-1]

                print(f"✅ کاربر پیدا شد: {name} - azmon_id: {user_info[id_col]}")
                return user_info
            
        return None
    except Exception as e:
        print(f"خواندن اطلاعات کاربر با مشکل مواجه شد: {e}")
        return None
def save_mistake_details(quiz_app, mistake_info):
    file_path = "qalat.xlsx"
    name = quiz_app.participant_name
    azmon_num = getattr(quiz_app, "current_azmon_num", 1)
    col_name = f"آزمون_{azmon_num}"

    mistake_text = (
        f"سوال {quiz_app.question_index + 1}: "
        f"عکس={mistake_info.get('pic_num', '?')} | "
        f"احساس درست={mistake_info.get('correct', '?')} | "
        f"پاسخ کاربر={mistake_info.get('selected', 'بی‌پاسخ')}"
    )

    if not os.path.exists(file_path):
        df = pd.DataFrame(columns=["نام", "azmon_id"])
    else:
        try:
            df = pd.read_excel(file_path)
        except Exception:
            df = pd.DataFrame(columns=["نام", "azmon_id"])

    if "نام" not in df.columns:
        df["نام"] = None
    if "azmon_id" not in df.columns:
        df["azmon_id"] = None


    user_mask = df["نام"] == name
    if user_mask.any():
        user_row = user_mask.idxmax()
    else:
        user_row = len(df)
        df.loc[user_row, "نام"] = name
        df.loc[user_row, "azmon_id"] = getattr(quiz_app, "azmon_id", 1)


    if col_name not in df.columns:
        df[col_name] = ""


    current_val = df.at[user_row, col_name]
    if pd.isna(current_val):
        current_val = ""
    new_val = (current_val + "\n" if current_val else "") + mistake_text
    df.at[user_row, col_name] = new_val.strip()

    df.to_excel(file_path, index=False)
def save_block_score_and_details(self):

    try:
        file_path = "person.xlsx"
        name = self.participant_name
        azmon_num = self.current_azmon_num
        col_name = f"آزمون_{azmon_num}"


        total_time = sum(self.reaction_times) if self.reaction_times else 0
        total_questions = len(self.reaction_times)
        avg_rt = total_time / total_questions if total_questions > 0 else 0
        block_score = self.current_score


        if os.path.exists(file_path):
            try:
                df = pd.read_excel(file_path)
            except Exception:
                df = pd.DataFrame(columns=["نام", "azmon_id"])
        else:
            df = pd.DataFrame(columns=["نام", "azmon_id"])


        if "نام" not in df.columns:
            df["نام"] = None
        if "azmon_id" not in df.columns:
            df["azmon_id"] = None


        user_mask = (df["نام"] == name) & (df["azmon_id"] == self.azmon_id)
        if user_mask.any():
            user_row = user_mask.idxmax()
        else:
            user_row = len(df)
            df.loc[user_row, "نام"] = name
            df.loc[user_row, "azmon_id"] = self.azmon_id


        if col_name not in df.columns:
            df[col_name] = None


        df.at[user_row, col_name] = block_score
        df.at[user_row, "Total_RT_Seconds"] = total_time
        df.at[user_row, "Total_Questions"] = total_questions
        df.at[user_row, "Average_RT"] = avg_rt
        df.at[user_row, "زمان ثبت"] = datetime.now().isoformat()


        df.to_excel(file_path, index=False)
        print(f"✅ اطلاعات آزمون {azmon_num} برای کاربر {name} ذخیره شد")

    except Exception as e:
        print(f"❌ خطا در ذخیره اطلاعات آزمون: {e}")
class EmotionTaskApp:
    
    def __init__(self, master):
        self.used_emotion_gender = [] 
        self.emotion_counter = {}    
        self.master = master
        self.CONTROL_PICS = {'13', '14', '15', '16'}  
        master.title("تسک تشخیص هیجان کودک")
        master.geometry("800x600")
        self.used_in_training = set()
        self.training_emotion = None
        self.participant_name = "" 
        self.participant_gender = "" 
        self.participant_age = 0 
        self.participant_class = "" 
        self.azmon_id = 0 
        self.reaction_times = []
        self.current_azmon_num = 1 
        
        self.current_score = 0
        self.question_index = 0
        self.timer_id = None
        self.time_left = 10 
        self.quiz_data = pd.DataFrame() 
        self.all_questions = [] 
        self.block_answers = [] 
        
        self.next_correct_position = 0 
        
        self.setup_styles()
        
        self.main_frame = tk.Frame(master)
        self.main_frame.pack(fill="both", expand=True)
        
        self.bg_photo = None
        self.dataset = pd.read_excel("haiejan.xlsx")
        self.quiz_data = load_data(self)

        self.transparent_color = self.master['bg'] 

        self.setup_main_menu()
    def is_tasvir_pic(self, pic_num: str) -> bool:

        pic_num = str(pic_num).strip()
        

        tasvir_path = os.path.join("tasvir", f"{pic_num}.jpg")
        outside_path = f"{pic_num}.jpg"
        

        in_tasvir = os.path.isfile(tasvir_path)
        outside = os.path.isfile(outside_path)
        
        return in_tasvir and not outside

    def setup_styles(self):

        self.font_large = ("Arial", 20, "bold") 
        self.font_medium = ("Arial", 14)
        self.font_small = ("Arial", 12)
        self.font_id = ("Arial", 30, "bold")
        self.font_monospace = ("Courier", 14) 

        self.font_emoji = ("Arial", 50, "bold") 
        
        self.color_primary = "#4CAF50"  
        self.color_secondary = "#FFC107" 
        self.color_bg = "#E0F7FA"       
        self.color_button = "#FF9800"   
        self.form_bg_color = "#F0F0F0" 
        self.help_bg_color = "#E8F5E9" 
        

        self.option_bg = "white"
        self.option_fg = "blue"

    def load_background_image(self, filename, target_widget, blur_radius=0):

        
        if hasattr(target_widget, 'bg_label'):
             target_widget.bg_label.destroy()

        try:
            image = Image.open(filename)
            
            if blur_radius > 0:
                 image = image.filter(ImageFilter.GaussianBlur(blur_radius))
            

            w = target_widget.winfo_width()
            h = target_widget.winfo_height()
            
            if w == 1 or h == 1 or w == 0 or h == 0: 
                 w = 800
                 h = 600

            image = image.resize((w, h), Image.Resampling.LANCZOS)
            
            photo = ImageTk.PhotoImage(image)
            self.bg_photo = photo 
            
            bg_label = tk.Label(target_widget, image=photo, borderwidth=0)
            bg_label.place(x=0, y=0, relwidth=1, relheight=1)
            bg_label.lower() 
            target_widget.bg_label = bg_label 
            target_widget.bg_label.image = photo 
            
            target_widget.configure(bg=self.master['bg']) 
            
        except FileNotFoundError:

            if filename == 'passzamine.png':
                target_widget.configure(bg='#B0E0E6') 
            elif filename == 'pas.jpg':
                target_widget.configure(bg='#FFC0CB') 
            else:
                 target_widget.configure(bg=self.color_bg) 
                
        except Exception:
            target_widget.configure(bg=self.color_bg)

    def bind_background(self, target_frame, filename, blur=False):

        
        blur_radius = 5 if blur else 0 
        
        target_frame.unbind("<Configure>") 
        self.load_background_image(filename, target_frame, blur_radius=blur_radius)
        target_frame.bind("<Configure>", lambda event: self.load_background_image(filename, target_frame, blur_radius=blur_radius))


    def clear_main_frame(self):

        for widget in self.main_frame.winfo_children():
            widget.destroy()
        
    def show_custom_message(self, title, message, is_error=False, callback=None):

        self.clear_main_frame()
        self.bind_background(self.main_frame, 'pas.jpg') 
        
        message_frame = tk.Frame(self.main_frame, bg=self.form_bg_color, padx=30, pady=30, borderwidth=5, relief="ridge")
        message_frame.place(relx=0.5, rely=0.5, anchor=tk.CENTER)
        
        bg_color = 'lightcoral' if is_error else 'lightgreen'
        
        content_frame = tk.Frame(message_frame, bg=bg_color, padx=20, pady=20, borderwidth=5, relief="ridge")
        content_frame.pack(pady=10, padx=10, fill='x')
        
        emoji = "❌" if is_error else "✅"
        
        tk.Label(content_frame, text=f"{emoji} {title}", font=self.font_large, bg=bg_color, fg="#3F51B5").pack(pady=5)
        tk.Label(content_frame, text=message, font=self.font_medium, bg=bg_color, wraplength=400).pack(pady=10)
        
        def on_close():
            if callback:
                callback()

        tk.Button(message_frame, text="باشه / ادامه", command=on_close, font=self.font_medium, bg=self.color_button, fg="white", padx=10, pady=5, relief="raised", bd=3).pack(pady=10)


    def setup_main_menu(self):

        self.clear_main_frame()
        self.bind_background(self.main_frame, 'pas.jpg')


        title_label = tk.Label(
            self.main_frame,
            text="به دنیای هیجانات خوش اومدی! 🎉",
            font=("B Nazanin", 34, "bold"),
            bg="#FFF3E0",
            fg="#E65100",
            padx=20,
            pady=15,
            relief="ridge",
            borderwidth=8,
            justify="right",
            anchor="e"
        )
        title_label.place(relx=0.5, rely=0.25, anchor=tk.CENTER)


        start_button = tk.Button(
            self.main_frame,
            text="🚀 شروع آزمون 💪",
            command=self.show_login_register_choice,
            font=("B Koodak Bold", 28, "bold"),
            bg="#4CAF50",
            fg="white",
            activebackground="#66BB6A",
            activeforeground="white",
            padx=40,
            pady=20,
            relief="raised",
            bd=8,
            cursor="hand2"
        )
        start_button.place(relx=0.5, rely=0.55, anchor=tk.CENTER)


        ranking_button = tk.Button(
            self.main_frame,
            text="🏆 رتبه‌بندی",
            command=self.show_ranking_page,
            font=("B Koodak Bold", 18, "bold"),
            bg="#FFB300",
            fg="white",
            activebackground="#FFD54F",
            padx=25,
            pady=10,
            relief="raised",
            bd=5,
            cursor="hand2"
        )
        ranking_button.place(relx=0.1, rely=0.9, anchor=tk.SW)

   
        help_button = tk.Button(
            self.main_frame,
            text="💡 راهنما",
            command=self.show_help_page,
            font=("B Koodak Bold", 18, "bold"),
            bg="#29B6F6",
            fg="white",
            activebackground="#81D4FA",
            padx=25,
            pady=10,
            relief="raised",
            bd=5,
            cursor="hand2"
        )
        help_button.place(relx=0.9, rely=0.9, anchor=tk.SE)


    def show_help_page(self):

        self.clear_main_frame()
        self.bind_background(self.main_frame, 'pas.jpg') 

        pages = [
            {"img": "1.png", "text": "صفحه شروع برنامه 🌈\n\nاینجا سه گزینه داری:\n🟢 شروع آزمون\n🔵 رتبه‌بندی\n💡 راهنما", "color": "#FFF59D"},
            {"img": "2.png", "text": "🏆 صفحه رتبه‌بندی\nاینجا می‌تونی رتبه‌ی خودت و دوستات رو ببینی و رقابت کنی!", "color": "#81D4FA"},
            {"img": "3.png", "text": "🚀 صفحه شروع آزمون\nاگه بار اولته، روی دکمه سبز «ثبت‌نام جدید» بزن.\nاگه قبلاً بازی کردی، روی دکمه آبی «ورود» بزن.", "color": "#A5D6A7"},
            {"img": "4.png", "text": "🧾 صفحه ثبت‌نام\nاینجا باید اسم، سن، کلاس و جنسیتت رو بنویسی و دکمه «ثبت‌نام» رو بزنی.", "color": "#F8BBD0"},
            {"img": "5.png", "text": "🔑 صفحه ورود\nاسم و کلاس خودت رو وارد کن و روی دکمه «ورود» بزن تا وارد آزمون بشی!", "color": "#CE93D8"},
        ]

        self.help_page_index = getattr(self, "help_page_index", 0)

        def render_page(index):
            self.help_page_index = index
            self.clear_main_frame()
            self.bind_background(self.main_frame, 'pas.jpg')

            page = pages[index]
            border_color = page["color"]


            container = tk.Frame(self.main_frame, bg='white', padx=20, pady=20,
                                highlightbackground=border_color, highlightthickness=4,
                                relief="ridge", borderwidth=2)
            container.place(relx=0.5, rely=0.45, anchor=tk.CENTER, width=760, height=460)


            left_frame = tk.Frame(container, bg='white')
            left_frame.pack(side=tk.LEFT, fill='both', expand=True, padx=(10,5), pady=10)
            right_frame = tk.Frame(container, bg='white')
            right_frame.pack(side=tk.RIGHT, fill='both', padx=(5,10), pady=10)


            tk.Label(left_frame, text=page["text"], font=self.font_medium, bg='white',
                    fg="#2E3B55", justify="right", wraplength=360).pack(fill='both', expand=True, pady=5)


            try:
                if os.path.exists(page["img"]):
                    img = Image.open(page["img"])
                else:
                    img = Image.new("RGB", (320, 260), "#F7F7F7")
                img = img.resize((320, 260), Image.Resampling.LANCZOS)
                photo = ImageTk.PhotoImage(img)
                lbl_img = tk.Label(right_frame, image=photo, bg='white')
                lbl_img.image = photo
                lbl_img.pack(expand=True)
            except Exception:
                tk.Label(right_frame, text="❌ تصویر پیدا نشد", bg='white', fg='red', font=self.font_small).pack(expand=True)

            tk.Button(self.main_frame, text="🏠 بازگشت به منو", command=self.setup_main_menu,
                    font=self.font_small, bg="#FFB300", fg="white", padx=10, pady=6).place(relx=0.05, rely=0.95, anchor=tk.SW)

            nav_frame = tk.Frame(self.main_frame, bg=self.transparent_color)
            nav_frame.place(relx=0.5, rely=0.93, anchor=tk.S)
            for i in range(len(pages)):
                btn_color = "#FF7043" if i == index else "#FFFFFF"
                btn = tk.Button(nav_frame, text=str(i + 1), width=3, font=self.font_medium,
                                bg=btn_color, fg="black", relief="ridge", bd=2, command=lambda i=i: render_page(i))
                btn.pack(side=tk.LEFT, padx=6)

        render_page(self.help_page_index)


    def show_login_register_choice(self):

        self.clear_main_frame()
        self.bind_background(self.main_frame, 'pas.jpg')

        frame = tk.Frame(self.main_frame, bg="#FFFDE7", padx=50, pady=50, relief="ridge", bd=8)
        frame.place(relx=0.5, rely=0.5, anchor="center")

        tk.Label(
            frame,
            text="سلام! خوش اومدی 🌈",
            font=("B Nazanin", 30, "bold"),
            bg="#FFFDE7",
            fg="#1A237E"
        ).pack(pady=(10, 10))

        tk.Label(
            frame,
            text="یکی از گزینه‌های زیر رو انتخاب کن:",
            font=("B Nazanin", 18),
            bg="#FFFDE7",
            fg="#3E2723"
        ).pack(pady=(0, 25))


        tk.Button(
            frame,
            text="ورود 🔑",
            command=self.show_login_form,
            font=("B Koodak Bold", 18, "bold"),
            bg="#2196F3",
            fg="white",
            activebackground="#42A5F5",
            width=14,
            height=2,
            relief="raised",
            bd=5,
            cursor="hand2"
        ).pack(pady=12)

        tk.Button(
            frame,
            text="ثبت‌نام جدید 📝",
            command=self.show_registration_form,
            font=("B Koodak Bold", 18, "bold"),
            bg="#4CAF50",
            fg="white",
            activebackground="#66BB6A",
            width=14,
            height=2,
            relief="raised",
            bd=5,
            cursor="hand2"
        ).pack(pady=12)


        tk.Button(
            frame,
            text="🏠 بازگشت به خانه",
            command=self.setup_main_menu,
            font=("B Nazanin", 18, "bold"),
            bg="#F57C00",
            fg="white",
            activebackground="#FFB74D",
            width=16,
            height=2,
            relief="raised",
            bd=5,
            cursor="hand2"
        ).pack(pady=(20, 10))


    def show_registration_form(self):

        self.clear_main_frame()
        self.bind_background(self.main_frame, 'pas.jpg') 
        
        form_container = tk.Frame(self.main_frame, bg=self.form_bg_color, padx=40, pady=40, borderwidth=8, relief="ridge")
        form_container.place(relx=0.5, rely=0.5, anchor=tk.CENTER, width=650, height=650)
        
        form_frame = tk.Frame(form_container, bg=self.form_bg_color)
        form_frame.pack(fill='both', expand=True)


        tk.Label(form_frame, text="فرم ثبت نام جدید 📝", font=("B Nazanin", 24, "bold"), bg=self.form_bg_color, fg="#3F51B5").grid(row=0, column=1, columnspan=2, pady=20)


        label_font = ("B Nazanin", 16)
        entry_font = ("B Nazanin", 14)


        tk.Label(form_frame, text="نام کودک :  👦👧", font=label_font, bg=self.form_bg_color).grid(row=1, column=0, sticky="w", pady=15, padx=10)
        self.name_entry = tk.Entry(form_frame, font=entry_font, width=20)
        self.name_entry.grid(row=1, column=2, padx=10, pady=15)
        

        tk.Label(form_frame, text="پایه/کلاس کودک: 📚", font=label_font, bg=self.form_bg_color).grid(row=2, column=0, sticky="w", pady=15, padx=10)
        self.class_entry = tk.Entry(form_frame, font=entry_font, width=20)
        self.class_entry.grid(row=2, column=2, padx=10, pady=15)
        

        tk.Label(form_frame, text="سن کودک: 🎂", font=label_font, bg=self.form_bg_color).grid(row=3, column=0, sticky="w", pady=15, padx=10)
        self.age_entry = tk.Entry(form_frame, font=entry_font, width=20)
        self.age_entry.grid(row=3, column=2, padx=10, pady=15)
        

        tk.Label(form_frame, text="جنسیت کودک: 👶", font=label_font, bg=self.form_bg_color).grid(row=4, column=0, sticky="w", pady=15, padx=10)
        self.gender_var = tk.StringVar(value="پسر")
        gender_frame = tk.Frame(form_frame, bg=self.form_bg_color)
        gender_frame.grid(row=4, column=2, padx=10, pady=15, sticky="w")
        
        tk.Radiobutton(gender_frame, text="پسر 👦", variable=self.gender_var, value="پسر", 
                    font=label_font, bg=self.form_bg_color, activebackground=self.form_bg_color).pack(side=tk.LEFT, padx=15)
        tk.Radiobutton(gender_frame, text="دختر 👧", variable=self.gender_var, value="دختر", 
                    font=label_font, bg=self.form_bg_color, activebackground=self.form_bg_color).pack(side=tk.LEFT, padx=15)

        button_frame = tk.Frame(form_container, bg=self.form_bg_color)
        button_frame.pack(pady=20)

        tk.Button(
            form_frame,
            text="ثبت‌نام ✅",
            command=self.submit_registration,
            font=self.font_medium,
            bg=self.color_primary,
            fg="white",
            padx=20,
            pady=8,
            relief="raised",
            bd=4
        ).grid(row=5, column=2, columnspan=2, pady=20)


        tk.Button(
            form_container,
            text="بازگشت 🔙",
            command=self.show_login_register_choice,
            font=self.font_small,
            bg="#E0E0E0",
            padx=15,
            pady=10
        ).pack(pady=5)

    def submit_registration(self):
        name = self.name_entry.get().strip()
        grade_class = self.class_entry.get().strip()
        gender = self.gender_var.get()
        age_str = self.age_entry.get().strip()

        if not name or not grade_class:
            self.show_custom_message(
                "خطا",
                "لطفاً نام و کلاس کودک را وارد کنید.",
                is_error=True,
                callback=self.show_registration_form
            )
            return

        try:
            age = int(age_str) if age_str else DEFAULT_AGE
        except ValueError:
            self.show_custom_message(
                "خطا",
                "لطفاً سن را به صورت عدد وارد کنید.",
                is_error=True,
                callback=self.show_registration_form
            )
            return

        self.final_azmon_id = get_next_azmon_id()
        self.current_azmon_num = 1

        try:
            user_info = load_participant_data(name, grade_class, self.final_azmon_id)
        except Exception:
            user_info = None

        if user_info is not None:
            self.show_custom_message(
                "هشدار",
                f"کاربر {name} ({grade_class}) قبلاً ثبت شده است.\n"
                f"برای ورود از دکمه «ورود» استفاده کنید.",
                is_error=True,
                callback=self.show_login_register_choice
            )
            return

        self.participant_name = name
        self.participant_gender = gender
        self.participant_age = age
        self.participant_class = grade_class
        self.azmon_id = self.final_azmon_id
        

        self.current_azmon_num = 1

        save_person_info(
            name=name,
            age=age,
            gender=gender,
            grade_class=grade_class,
            azmon_id=self.final_azmon_id,
            is_new_registration=True
        )


        save_person_info_to_qalat_on_register(name, self.final_azmon_id)

        self.show_custom_message(
            "ثبت‌نام موفق 🎉",
            f"{name} عزیز، ثبت‌نامت با موفقیت انجام شد.\n"
            f"آزمون شماره {self.current_azmon_num} رو شروع کنیم؟",
            callback=self.show_ready_prompt
        )

    def show_login_form(self):

        self.clear_main_frame()
        self.bind_background(self.main_frame, 'pas.jpg')

        form_container = tk.Frame(self.main_frame, bg=self.form_bg_color, padx=30, pady=30, borderwidth=5, relief="ridge")
        form_container.place(relx=0.5, rely=0.5, anchor=tk.CENTER)

        form_frame = tk.Frame(form_container, bg=self.form_bg_color)
        form_frame.pack(fill='both', expand=True)

        tk.Label(form_frame, text="ورود کاربر 🔐", font=self.font_large, bg=self.form_bg_color, fg="#3F51B5").grid(row=0, column=0, columnspan=2, pady=10)


        tk.Label(form_frame, text="نام کودک:", font=self.font_medium, bg=self.form_bg_color).grid(row=1, column=0, sticky="w", pady=10, padx=5)
        self.login_name_entry = tk.Entry(form_frame, font=self.font_medium, width=15)
        self.login_name_entry.grid(row=1, column=1, padx=5, pady=10)


        tk.Label(form_frame, text="پایه/کلاس:", font=self.font_medium, bg=self.form_bg_color).grid(row=2, column=0, sticky="w", pady=10, padx=5)
        self.login_class_entry = tk.Entry(form_frame, font=self.font_medium, width=15)
        self.login_class_entry.grid(row=2, column=1, padx=5, pady=10)

        tk.Button(
            form_frame,
            text="ورود ✅",
            command=self.submit_login,
            font=self.font_medium,
            bg=self.color_primary,
            fg="white",
            padx=20,
            pady=8,
            relief="raised",
            bd=4
        ).grid(row=3, column=0, columnspan=2, pady=20)


        tk.Button(
            form_container,
            text="بازگشت 🔙",
            command=self.show_login_register_choice,
            font=self.font_small,
            bg="#E0E0E0",
            padx=10,
            pady=5
        ).pack(pady=5)
    def submit_login(self):
        """بررسی اطلاعات ورود کاربر"""
        name = self.login_name_entry.get().strip()
        grade_class = self.login_class_entry.get().strip()

        if not name or not grade_class:
            self.show_custom_message("خطا", "لطفاً نام و کلاس را وارد کنید.", is_error=True, callback=self.show_login_form)
            return

        try:
            user_info = load_participant_data(name, grade_class)
        except Exception as e:
            print(f"خطا در بارگذاری اطلاعات کاربر: {e}")
            user_info = None

        if user_info is None:
            self.show_custom_message(
                "کاربر یافت نشد 🚫",
                f"کاربری با نام {name} و کلاس {grade_class} پیدا نشد.\nابتدا باید ثبت‌نام کنید.",
                is_error=True,
                callback=self.show_login_register_choice
            )
            return


        self.participant_name = name
        self.participant_class = grade_class
        self.participant_gender = user_info.get("جنسیت", "نامشخص")
        self.participant_age = user_info.get("سن", 0)
        self.azmon_id = user_info.get("azmon_id", 1)


        self.determine_next_azmon_and_level(user_info)

        self.show_custom_message(
            "ورود موفق 🎉",
            f"{name} عزیز خوش آمدی!\nآزمون شماره {self.current_azmon_num} رو شروع کنیم؟",
            callback=self.show_ready_prompt
        )

    def determine_next_azmon_and_level(self, user_info):

        try:

            if user_info is None or user_info.empty if hasattr(user_info, 'empty') else True:
                self.current_azmon_num = 1
                print("🔢 کاربر جدید - شماره آزمون: 1")
                return


            if 'azmon_id' not in user_info.index or pd.isna(user_info.get('azmon_id')):
                self.current_azmon_num = 1
                print("🔢 azmon_id پیدا نشد - شماره آزمون: 1")
                return

            azmon_cols = [col for col in user_info.index if str(col).startswith('آزمون_')]
            
            if not azmon_cols:
                self.current_azmon_num = 1
                print("🔢 هیچ ستون آزمونی پیدا نشد - شماره آزمون: 1")
                return

            
            azmon_numbers = []
            for col in azmon_cols:
                try:
                    
                    num = int(str(col).split('_')[1])
                    azmon_numbers.append(num)
                except (IndexError, ValueError):
                    continue

            if azmon_numbers:
                last_azmon_num = max(azmon_numbers)
                self.current_azmon_num = last_azmon_num + 1
                print(f"🔢 شماره آزمون بعدی: {self.current_azmon_num}")
            else:
                self.current_azmon_num = 1
                print("🔢 شماره آزمون: 1")

        except Exception as e:
            print(f"❌ خطا در تعیین شماره آزمون: {e}")
            self.current_azmon_num = 1
    

    def show_ready_prompt(self):

        self.clear_main_frame()
        self.bind_background(self.main_frame, 'pas.jpg')
        
        prompt_frame = tk.Frame(self.main_frame, bg=self.form_bg_color, padx=30, pady=30, borderwidth=5, relief="ridge")
        prompt_frame.place(relx=0.5, rely=0.5, anchor=tk.CENTER)
        
        tk.Label(prompt_frame, text=f"خوب {self.participant_name} عزیز ، آماده‌ای؟ 🤔", font=self.font_medium, bg=self.form_bg_color, wraplength=400, pady=10).pack(pady=10, padx=10)
        
 
        azmon_num_frame = tk.Frame(prompt_frame, bg='gold', borderwidth=5, relief="raised")
        azmon_num_frame.pack(pady=10)
        tk.Label(azmon_num_frame, text=f"آزمون شماره {self.current_azmon_num}", font=self.font_id, bg='gold', fg='darkred', padx=20, pady=10).pack()

        id_frame = tk.Frame(prompt_frame, bg='#B0E0E6', borderwidth=3, relief="groove")
        id_frame.pack(pady=5)
        tk.Label(id_frame, text=f"ID شما: {self.azmon_id} 🆔", font=self.font_medium, bg='#B0E0E6', fg='#3F51B5', padx=10, pady=5).pack()

        def start_quiz():
            self.start_training_block()
        
        tk.Button(prompt_frame, text="بله! شروع کنیم 🚀", command=start_quiz, font=self.font_medium, bg=self.color_button, fg="white", padx=10, pady=5, relief="raised", bd=3).pack(pady=20)
        

    
    def _apply_alternating_logic(self, questions_data):

        
        new_questions = []
        for q in questions_data:
            correct_ans = q['CorrectEmotion']
            incorrect_ans = q['IncorrectEmotion']
            
            options = [None, None]
            
            pos = self.next_correct_position
            
            options[pos] = correct_ans
            options[1 - pos] = incorrect_ans
            
            q['Options'] = options
            
            self.next_correct_position = 1 - self.next_correct_position
            
            q['Type'] = 'Image_Options_2' 
            
            new_questions.append(q)
            
        return new_questions
    def get_balanced_questions(self, total_count=10, is_training=False):
       
        try:
            if is_training:
                
                return self._get_training_questions()
            else:
                
                return self._get_main_questions(total_count)
                
        except Exception as e:
            print(f"❌ خطا در get_balanced_questions: {str(e)}")
            self.show_custom_message("خطا", f"مشکل در انتخاب سوالات: {str(e)}", is_error=True)
            return pd.DataFrame()
    def _find_neutral_images(self, count=2):

        neutral_images = []
        
        try:
            
            tasvir_dir = "tasvir"
            if os.path.exists(tasvir_dir):
                all_images = [f.replace('.jpg', '') for f in os.listdir(tasvir_dir) if f.endswith('.jpg')]
                print(f"📁 تصاویر در پوشه tasvir: {len(all_images)} تصویر")
            else:
                
                all_images = [f.replace('.jpg', '') for f in os.listdir('.') if f.endswith('.jpg')]
                print(f"📁 تصاویر در مسیر جاری: {len(all_images)} تصویر")
            
            if not all_images:
                print("❌ هیچ تصویر JPG پیدا نشد")
                return []
            

            haiejan_images = []
            if not self.quiz_data.empty and 'PicNum' in self.quiz_data.columns:
                haiejan_images = [str(pic_num).strip() for pic_num in self.quiz_data['PicNum'].unique() if pd.notna(pic_num)]
                print(f"📊 تصاویر در haiejan: {len(haiejan_images)} تصویر")
            

            neutral_candidates = [img for img in all_images if img not in haiejan_images]
            print(f"🎯 کاندیدهای خنثی: {len(neutral_candidates)} تصویر")
            

            if len(neutral_candidates) >= count:
                neutral_images = random.sample(neutral_candidates, count)
            elif len(neutral_candidates) > 0:
                neutral_images = neutral_candidates
                print(f"⚠️ فقط {len(neutral_candidates)} تصویر خنثی پیدا شد")
            else:
  
                print("⚠️ هیچ تصویر خنثی پیدا نشد، از تصاویر معمولی استفاده می‌شود")
                if all_images:
                    neutral_images = random.sample(all_images, min(count, len(all_images)))
            
            print(f"✅ تصاویر خنثی انتخاب شده: {neutral_images}")
            
        except Exception as e:
            print(f"❌ خطا در پیدا کردن تصاویر خنثی: {str(e)}")

            neutral_images = [f"neutral_{i+1}" for i in range(count)]
        
        return neutral_images
    

    def pick_unique_row(self, df, intended_emo_en, preferred_gender):

        pool = df[
            (df['IntendedExpression'].str.lower() == intended_emo_en.lower()) &
            (df['Sex'].str.lower().str.startswith(preferred_gender[0].lower()))
        ].copy()

        for _, row in pool.iterrows():
            key = (intended_emo_en.lower(), row['Sex'].lower())
            if key not in self.used_emotion_gender and self.emotion_counter.get(intended_emo_en.lower(), 0) < 2:
                return row

        
        opposite = 'Male' if preferred_gender == 'Female' else 'Female'
        pool2 = df[
            (df['IntendedExpression'].str.lower() == intended_emo_en.lower()) &
            (df['Sex'].str.lower().str.startswith(opposite[0].lower()))
        ].copy()

        for _, row in pool2.iterrows():
            key = (intended_emo_en.lower(), row['Sex'].lower())
            if key not in self.used_emotion_gender and self.emotion_counter.get(intended_emo_en.lower(), 0) < 2:
                return row

       
        other_emos = [e for e in df['IntendedExpression'].unique()
                      if self.emotion_counter.get(e.lower(), 0) < 2]
        if other_emos:
            other_emo = random.choice(other_emos)
            pool3 = df[df['IntendedExpression'].str.lower() == other_emo.lower()]
            for _, row in pool3.iterrows():
                key = (other_emo.lower(), row['Sex'].lower())
                if key not in self.used_emotion_gender:
                    return row

        
        return df.iloc[0]

    def _get_training_questions(self):
        
        self.used_emotion_gender.clear()
        self.emotion_counter.clear()
        df = self.quiz_data.copy()
        
        if df.empty:
            raise RuntimeError("⚠️ فایل haiejan.xlsx خالی است یا بارگذاری نشده است.")
        
        
        df['PicNum'] = df['PicNum'].astype(str)
        df = df[df['PicNum'].apply(self.is_tasvir_pic)] 
        
        
        df = df[~df['PicNum'].astype(str).isin(self.CONTROL_PICS)]
        
        male_neutral_pool = ['2', '5', '7', '8', '14', '16', '21', '22']
        female_neutral_pool = ['15', '20', '93', '270', '256', '227', '219', '180']

        male_neutral = random.choice(male_neutral_pool)
        female_neutral = random.choice(female_neutral_pool)

        
        for pic, sex in zip([male_neutral, female_neutral], ['Male', 'Female']):
            if df[df['PicNum'].astype(str) == str(pic)].empty:
                df = pd.concat([df, pd.DataFrame([{
                    'PicNum': str(pic),
                    'IntendedExpression': 'Neutral',
                    'Sex': sex
                }])], ignore_index=True)

        order = [
            ('Neutral', 'Male'),
            ('Neutral', 'Female'),
            ('Happiness', 'Male'),
            ('Happiness', 'Female'),
        ]

        picked = []
        used_pairs = set()

        for emo_en, gender in order:
            
            if (emo_en, gender) in used_pairs:
                continue

            pool = df[
                (df['IntendedExpression'].str.lower() == emo_en.lower()) &
                (df['Sex'].str.lower().str.contains(gender[0].lower(), na=False))
            ]

            if pool.empty:
                
                opposite_gender = 'Male' if gender == 'Female' else 'Female'
                pool = df[
                    (df['IntendedExpression'].str.lower() == emo_en.lower()) &
                    (df['Sex'].str.lower().str.contains(opposite_gender[0].lower(), na=False))
                ]

            
            if pool.empty:
                row = {'PicNum': f'auto_{emo_en}_{gender}', 'IntendedExpression': emo_en, 'Sex': gender}
            else:
                row = self.pick_unique_row(df, emo_en, gender)
                
                used_key = (emo_en.lower(), row['Sex'].lower())
                self.used_emotion_gender.append(used_key)
                self.emotion_counter[emo_en.lower()] = self.emotion_counter.get(emo_en.lower(), 0) + 1

            picked.append(row)
            used_pairs.add((emo_en, gender))

            
            df = df[df['PicNum'].astype(str) != str(row['PicNum'])]

        print("✅ سوالات تمرینی بدون تکرار احساس/جنسیت ساخته شدند.")
        return pd.DataFrame(picked).reset_index(drop=True)

    def _get_main_questions(self, total_count=10):
        
        self.used_emotion_gender.clear()
        df = self.quiz_data.copy()
        
        if df.empty:
            raise RuntimeError("⚠️ فایل haiejan.xlsx خالی است یا بارگذاری نشده است.")
        
       
        df['PicNum'] = df['PicNum'].astype(str)
        df = df[df['PicNum'].apply(self.is_tasvir_pic)]

        
        emotions = ['Anger', 'Surprise', 'Fear', 'Sadness', 'Disgust']
        genders = ['Male', 'Female']
        
        required_pairs = []
        for emotion in emotions:
            for gender in genders:
                required_pairs.append((emotion, gender))
        
        random.shuffle(required_pairs)  
        
        picked = []
        used_pics = set()
        
        for emotion, gender in required_pairs:
            
            
            candidates = df[
                (df['IntendedExpression'].str.lower() == emotion.lower()) &
                (df['Sex'].str.lower().str.startswith(gender[0].lower())) &
                (~df['PicNum'].astype(str).isin(used_pics))
            ]
            
            if candidates.empty:
                print(f"⚠️ کاندیدایی برای {emotion}-{gender} پیدا نشد، جستجوی جایگزین...")
                
                
                opposite_gender = 'Male' if gender == 'Female' else 'Female'
                candidates = df[
                    (df['IntendedExpression'].str.lower() == emotion.lower()) &
                    (df['Sex'].str.lower().str.startswith(opposite_gender[0].lower())) &
                    (~df['PicNum'].astype(str).isin(used_pics))
                ]
                
                if not candidates.empty:
                    gender = opposite_gender
                    print(f"🔄 استفاده از جنسیت جایگزین: {opposite_gender}")
            
           
            if candidates.empty:
                print(f"❌ هیچ کاندیدایی پیدا نشد، جستجوی عمومی...")
                candidates = df[~df['PicNum'].astype(str).isin(used_pics)]
                
                if not candidates.empty:
                    selected_row = candidates.iloc[0]
                    emotion = selected_row['IntendedExpression']
                    gender = selected_row['Sex']
                    print(f"🔄 استفاده از داده جایگزین: {emotion} - {gender}")
            
            if candidates.empty:
                print(f"🚨 هیچ داده‌ای پیدا نشد، ساخت مصنوعی")
                row = {
                    'PicNum': f'auto_{emotion}_{gender}_{len(picked)}',
                    'IntendedExpression': emotion,
                    'Sex': gender
                }
            else:
                selected_row = candidates.iloc[0]
                row = selected_row.to_dict()
            
            
            emotion_key = (emotion.lower(), gender.lower())
            self.used_emotion_gender.append(emotion_key)
            
            picked.append(row)
            used_pics.add(str(row['PicNum']))
            
            
            df = df[df['PicNum'].astype(str) != str(row['PicNum'])]
            

        
        for i, item in enumerate(picked):
            emotion_fa = EMOTION_MAPPING.get(item['IntendedExpression'], item['IntendedExpression'])
            gender_fa = "زن" if item['Sex'][0].lower() == 'f' else "مرد"
        
        return pd.DataFrame(picked).reset_index(drop=True)
    def start_training_block(self):
        
        self.show_custom_message("آماده‌سازی", "اول 4 تا سوال تمرینی برای گرم کردن داریم. (2 گزینه‌ای) 😎", callback=self._setup_training_quiz)
    def _setup_training_quiz(self):
        
        try:
            print("🔧 شروع بخش تمرینی...")
            
            
            balanced_df = self.get_balanced_questions(total_count=4, is_training=True)
            
            if balanced_df.empty or len(balanced_df) < 1:
                self.show_custom_message(
                    "خطا", 
                    f"داده‌های کافی برای بخش تمرینی پیدا نشد. ({len(balanced_df)} سوال موجود)",
                    is_error=True, 
                    callback=self.setup_main_menu
                )
                return

            
            actual_count = min(len(balanced_df), 4)
            block_data = balanced_df.sample(n=actual_count)

            self.all_questions = []
            self.all_questions = self._shuffle_no_adjacent_emotions(self.all_questions)
            self.current_score = 0
            self.block_answers = []

            for _, row in block_data.iterrows():
                correct = EMOTION_MAPPING.get(row['IntendedExpression'], 'خنثی')
                pic_num = str(row['PicNum'])
                
                
                tasvir_path = os.path.join("tasvir", f"{pic_num}.jpg")
                if not os.path.exists(tasvir_path):
                    print(f"⏭️ تصویر {pic_num} در پوشه tasvir حذف شد")
                    continue

                all_opts = [e for e in EMOTIONS if e != correct]
                random.shuffle(all_opts)
                options = [correct] + all_opts[:1]  
                random.shuffle(options)
                
                self.all_questions.append({
                    'PicNum': pic_num,
                    'CorrectEmotion': correct,
                    'Options': options,
                    'Type': 'Image_Options_2'
                })

           
            if len(self.all_questions) < 2:
                self.show_custom_message(
                    "خطا", 
                    f"سوالات تمرینی کافی پیدا نشد. ({len(self.all_questions)} سوال)",
                    is_error=True, 
                    callback=self.setup_main_menu
                )
                return

            print(f"✅ بخش تمرینی با {len(self.all_questions)} سوال راه‌اندازی شد")
            
            self.question_index = 0
            self.is_training = True
            self.is_control = False
            self.show_question()

        except Exception as e:
            print(f"❌ خطا در _setup_training_quiz: {str(e)}")
            self.show_custom_message(
                "خطا", 
                f"مشکل در راه‌اندازی بخش تمرینی: {str(e)}", 
                is_error=True, 
                callback=self.setup_main_menu
            )

    def start_control_questions(self):
        
        
        self.show_custom_message("سوالات کنترلی", "حالا چندتا سوال کنترل 4 گزینه‌ای برای مطمئن شدن از فهم شما. 😉", callback=self._setup_control_quiz)
    def _setup_control_quiz(self):
        
        control_images = [
            {"PicNum": "13", "Emotion": "Happiness"},
            {"PicNum": "14", "Emotion": "Anger"},
            {"PicNum": "15", "Emotion": "Fear"},
            {"PicNum": "16", "Emotion": "Sadness"},
        ]

        missing = [img for img in control_images if not os.path.exists(f"{img['PicNum']}.jpg")]
        if missing:
            missing_files = ", ".join([m["PicNum"] + ".jpg" for m in missing])
            self.show_custom_message("خطا", f"برخی تصاویر کنترل یافت نشدند:\n{missing_files}", is_error=True)
            return

        
        random.shuffle(control_images)

        self.all_questions = []
        self.current_score = 0
        self.block_answers = []

       
        for i in range(2):
            img = control_images[i]
            correct = EMOTION_MAPPING.get(img["Emotion"], img["Emotion"])
            all_opts = [e for e in EMOTIONS if e != correct]
            random.shuffle(all_opts)
            options = [correct, all_opts[0]]  
            random.shuffle(options)
            self.all_questions.append({
                'PicNum': img["PicNum"],
                'CorrectEmotion': correct,
                'Options': options,
                'Type': 'Image_Options_2'
            })

        
        for i in range(2, 4):
            img = control_images[i]
            correct = EMOTION_MAPPING.get(img["Emotion"], img["Emotion"])
            all_opts = [e for e in EMOTIONS if e != correct]
            random.shuffle(all_opts)
            options = [correct] + all_opts[:3]  
            random.shuffle(options)
            self.all_questions.append({
                'PicNum': img["PicNum"],
                'CorrectEmotion': correct,
                'Options': options,
                'Type': 'Image_Options_4'
            })



        self.question_index = 0
        self.is_training = False
        self.is_control = True
        self.show_question()
    def start_main_block(self):
        """شروع بلوک اصلی آزمون - با ریست کردن فلگ استراحت"""
        if self.quiz_data.empty:
            self.show_custom_message("خطا", "داده‌های آزمون در دسترس نیستند. به منوی اصلی برگردید.", is_error=True, callback=self.setup_main_menu)
            return
        
        if hasattr(self, "break_shown"):
            delattr(self, "break_shown")
            
        self.show_custom_message("شروع آزمون اصلی", "شروع بلوک اصلی (4 گزینه‌ای) 🤩", callback=self._setup_main_quiz)
    def _shuffle_no_adjacent_emotions(self, questions):
        """شافل سوالات به‌گونه‌ای که هیجان پشت سر هم تکرار نشود"""
        from collections import defaultdict
        import random

        if not questions:
            return []

      
        emotion_groups = defaultdict(list)
        for q in questions:
            emotion_groups[q['CorrectEmotion']].append(q)

        result = []
        last_emotion = None

        while any(emotion_groups.values()):
            candidates = [e for e in emotion_groups if e != last_emotion and emotion_groups[e]]
            if not candidates:
                candidates = list(emotion_groups.keys())

            chosen_emotion = random.choice(candidates)
            chosen_question = emotion_groups[chosen_emotion].pop(0)
            result.append(chosen_question)
            last_emotion = chosen_emotion

        return result
  
    def _setup_main_quiz(self):
        """💥 آزمون اصلی"""
        try:
            print("🔧 شروع آزمون اصلی...")
            
            balanced_df = self.get_balanced_questions(total_count=10, is_training=False)

            if balanced_df.empty or len(balanced_df) < 10:
                self.show_custom_message("خطا", "داده‌های کافی برای آزمون اصلی وجود ندارد.", is_error=True, callback=self.setup_main_menu)
                return

            
            questions_list = balanced_df.to_dict('records')
            questions_list = self._shuffle_by_gender(questions_list)
            
            self.all_questions = []
            for row in questions_list:
                correct = EMOTION_MAPPING.get(row['IntendedExpression'], 'خنثی')
                pic_num = str(row['PicNum'])
                
                tasvir_path = os.path.join("tasvir", f"{pic_num}.jpg")
                if not os.path.exists(tasvir_path):
                    print(f"⏭️ تصویر {pic_num} در پوشه tasvir حذف شد")
                    continue

                all_opts = [e for e in EMOTIONS if e != correct]
                random.shuffle(all_opts)
                options = [correct] + all_opts[:3]
                random.shuffle(options)
                
                self.all_questions.append({
                    'PicNum': pic_num,
                    'CorrectEmotion': correct,
                    'Options': options,
                    'Type': 'Image_Options_4'
                })

            print(f"✅ آزمون اصلی با {len(self.all_questions)} سوال راه‌اندازی شد")
            
            self.question_index = 0
            self.is_training = False
            self.is_control = False
            self.break_shown = False 
            self.show_question()

        except Exception as e:
            print(f"❌ خطا در _setup_main_quiz: {str(e)}")
            self.show_custom_message("خطا", f"مشکل در راه‌اندازی آزمون اصلی: {str(e)}", is_error=True, callback=self.setup_main_menu)
    def show_question(self):
        """نمایش یک سوال در پنجره آزمون - با مدیریت استراحت فقط بعد از سوال 5"""
        
        
        if self.question_index >= len(self.all_questions):
            if self.is_training:
                self.show_custom_message("پایان تمرین", "بخش تمرینی تمام شد.", callback=self.start_control_questions)
                return
            elif self.is_control:
                self.show_custom_message("پایان کنترل", "بخش کنترلی تمام شد. بریم سراغ آزمون اصلی! 🚀", callback=self.start_main_block)
                return
            else:
                self.handle_block_end()
                return

        
        if (not self.is_training and not self.is_control and
            self.question_index == 5 and
            not getattr(self, "break_shown", False)):
            self.break_shown = True
            self.show_break_screen()
            return

        
        self.current_q = self.all_questions[self.question_index]
        self.time_left = 10
        self.start_time = time.time()

        self.setup_quiz_interface()
        self.update_timer()

    def setup_quiz_interface(self):
        """🎯 تنظیم و نمایش رابط کاربری آزمون با ظاهر جمع‌وجورتر برای گزینه‌ها"""
        self.clear_main_frame()
        self.bind_background(self.main_frame, 'passzamine.png') 
        
        q_type = self.current_q.get('Type', 'Image_Options_4')

        
        info_frame = tk.Frame(self.main_frame, padx=10, pady=5, bg=self.transparent_color)
        info_frame.pack(fill='x', padx=20, pady=10)
        
        if self.is_training:
            q_type_text = "(تمرینی)"
        elif self.is_control:
            q_type_text = "(کنترلی)"
        else:
            q_type_text = "(اصلی)"
            
        q_num_text = f"سؤال {self.question_index + 1} از {len(self.all_questions)} {q_type_text}"
        tk.Label(info_frame, text=q_num_text, font=self.font_medium, bg=self.transparent_color).pack(side=tk.RIGHT, padx=20)
        
        self.timer_label = tk.Label(info_frame, text=f"00 : {self.time_left:02d}", font=("Arial", 22, "bold"),
                                    bg=self.transparent_color, fg='blue')
        self.timer_label.pack(side=tk.LEFT, padx=20)
        
        
        question_title_frame = tk.Frame(self.main_frame, bg=self.transparent_color)
        question_title_frame.pack(pady=(10, 5))

        tk.Label(question_title_frame, text="این صورت چه حسی داره؟", font=self.font_large, bg=self.transparent_color).pack()

        pic_num = self.current_q.get('PicNum', "")
        base_dir = os.path.dirname(os.path.abspath(__file__))
        if self.is_control:
            image_path = os.path.join(base_dir, f"{pic_num}.jpg")
        else:
            image_path = os.path.join(base_dir, "tasvir", f"{pic_num}.jpg")

        if not os.path.exists(image_path):
            tk.Label(self.main_frame, text=f"❌ تصویر {pic_num}.jpg پیدا نشد", fg="red", font=self.font_medium).pack()
        else:
            self.image_label = self._load_and_display_image(image_path)
            self.image_label.pack(pady=5)

       
        options_frame = tk.Frame(self.main_frame, bg=self.transparent_color)
        options_frame.pack(pady=10)

       
        self.score_label = tk.Label(
            self.main_frame,
            text=f"امتیاز شما: {self.current_score}",
            font=("B Nazanin", 16, "bold"),
            bg=self.transparent_color,
            fg="#D32F2F"
        )
        self.score_label.place(relx=0.05, rely=0.95, anchor=tk.SW)

        options = self.current_q.get('Options', [])

      
        BUTTON_WIDTH = 10
        BUTTON_HEIGHT = 1
        BUTTON_FONT = ("B Nazanin", 14, "bold")
        BUTTON_BG = "#FFFFFF"
        BUTTON_FG = "blue"
        BUTTON_ACTIVE_BG = "#E0F7FA"
        BUTTON_ACTIVE_FG = "darkblue"

        
        for widget in options_frame.winfo_children():
            widget.destroy()

        
        if len(options) == 4:
            grid = [[options[0], options[1]], [options[2], options[3]]]
            for r, row in enumerate(grid):
                row_frame = tk.Frame(options_frame, bg=self.transparent_color)
                row_frame.pack(pady=6)
                for opt in row:
                    btn = tk.Button(
                        row_frame, text=opt,
                        font=BUTTON_FONT, width=BUTTON_WIDTH, height=BUTTON_HEIGHT,
                        bg=BUTTON_BG, fg=BUTTON_FG,
                        activebackground=BUTTON_ACTIVE_BG, activeforeground=BUTTON_ACTIVE_FG,
                        relief="raised", bd=2, padx=10, pady=5,
                        command=lambda ans=opt: self.submit_answer(ans)
                    )
                    btn.pack(side=tk.LEFT, padx=10)

       
        elif len(options) == 2:
            row_frame = tk.Frame(options_frame, bg=self.transparent_color)
            row_frame.pack(pady=6)
            for opt in options:
                btn = tk.Button(
                    row_frame, text=opt,
                    font=BUTTON_FONT, width=BUTTON_WIDTH, height=BUTTON_HEIGHT,
                    bg=BUTTON_BG, fg=BUTTON_FG,
                    activebackground=BUTTON_ACTIVE_BG, activeforeground=BUTTON_ACTIVE_FG,
                    relief="raised", bd=2, padx=10, pady=5,
                    command=lambda ans=opt: self.submit_answer(ans)
                )
                btn.pack(side=tk.LEFT, padx=10)
        else:
           
            for opt in options:
                btn = tk.Button(
                    options_frame, text=opt,
                    font=BUTTON_FONT, width=BUTTON_WIDTH, height=BUTTON_HEIGHT,
                    bg=BUTTON_BG, fg=BUTTON_FG,
                    activebackground=BUTTON_ACTIVE_BG, activeforeground=BUTTON_ACTIVE_FG,
                    relief="raised", bd=2, padx=10, pady=5,
                    command=lambda ans=opt: self.submit_answer(ans)
                )
                btn.pack(pady=5)
    def _shuffle_by_gender(self, questions):
        """شانل نهایی با تناوب جنسیت"""
        if len(questions) <= 1:
            return questions
            
        female_questions = [q for q in questions if q['Sex'][0].lower() == 'f']
        male_questions = [q for q in questions if q['Sex'][0].lower() == 'm']
        
        result = []
        female_idx, male_idx = 0, 0
        
        
        while female_idx < len(female_questions) and male_idx < len(male_questions):
            if len(result) % 2 == 0:  
                result.append(female_questions[female_idx])
                female_idx += 1
            else: 
                result.append(male_questions[male_idx])
                male_idx += 1
        
      
        result.extend(female_questions[female_idx:])
        result.extend(male_questions[male_idx:])
        
        return result
    def show_break_screen(self):
        self.clear_main_frame()
        self.bind_background(self.main_frame, 'pas.jpg')

        frame = tk.Frame(self.main_frame, bg="#FFF3E0", padx=40, pady=40, relief="ridge", bd=8)
        frame.place(relx=0.5, rely=0.5, anchor="center")

        tk.Label(frame, text="⏸ وقت استراحته!", font=("B Nazanin", 30, "bold"), fg="#BF360C", bg="#FFF3E0").pack(pady=20)

        tk.Label(frame, text="می‌تونی کمی استراحت کنی...\nآزمون بعد از ۳۰ ثانیه ادامه پیدا می‌کنه 😌", 
                font=("B Nazanin", 18), bg="#FFF3E0", fg="#3E2723").pack(pady=10)

     
        self.remaining_break_time = BREAK_TIME_SECONDS
        countdown_label = tk.Label(frame, text=f"{self.remaining_break_time} ثانیه تا ادامه...", 
                                font=("B Nazanin", 18), bg="#FFF3E0", fg="blue")
        countdown_label.pack(pady=10)

      
        continue_btn = tk.Button(frame, text="⏳ لطفاً منتظر بمانید...", state="disabled",
                                font=("B Nazanin", 18, "bold"),
                                bg="#B0BEC5", fg="white", padx=30, pady=10, bd=5, relief="raised")
        continue_btn.pack(pady=20)

        def update_timer():
            self.remaining_break_time -= 1
            countdown_label.config(text=f"{self.remaining_break_time} ثانیه تا ادامه...")

            if self.remaining_break_time <= 0:
                countdown_label.config(text="✅ زمان استراحت تموم شد!")
                continue_btn.config(text="ادامه آزمون ➡️", state="normal", bg="#4CAF50", cursor="hand2")
                continue_btn.config(command=self._continue_after_break)
                return

            self.master.after(1000, update_timer)

       
        update_timer()
    def _continue_after_break(self):
        """ادامه آزمون از سوال ۶ بعد از استراحت"""
        self.clear_main_frame()
        self.show_question()
    def _load_and_display_image(self, image_path):
        """بارگذاری و تغییر اندازه تصویر صورت - فقط از پوشه tasvir برای تمرینی و اصلی"""
        try:
            if hasattr(self, 'current_q') and 'PicNum' in self.current_q:
                pic_num = str(self.current_q['PicNum'])
            else:
                pic_num = os.path.basename(str(image_path)).replace('.jpg', '')
            
           
            if self.is_control:
                control_path = f"{pic_num}.jpg"
                if not os.path.exists(control_path):
                    error_msg = f"❌ تصویر کنترل {pic_num}.jpg پیدا نشد!"
                    print(error_msg)
                    return tk.Label(self.main_frame, text=f"❌ تصویر {pic_num}.jpg پیدا نشد!", 
                                font=self.font_medium, fg='red', bg=self.transparent_color)
                
               
                image = Image.open(control_path)
            else:
                
                tasvir_path = os.path.join("tasvir", f"{pic_num}.jpg")
                
                if not os.path.exists(tasvir_path):
                    error_msg = f"❌ تصویر {pic_num}.jpg در پوشه tasvir پیدا نشد!"
                    print(error_msg)
                    return tk.Label(self.main_frame, text=f"❌ تصویر {pic_num}.jpg پیدا نشد!", 
                                font=self.font_medium, fg='red', bg=self.transparent_color)

               
                image = Image.open(tasvir_path)

            image = image.resize((350, 350), Image.Resampling.LANCZOS)
            self.current_image = ImageTk.PhotoImage(image)
            
            image_label = tk.Label(self.main_frame, image=self.current_image, bg=self.transparent_color)
            return image_label
            
        except Exception as e:
            error_msg = f"❌ خطا در بارگذاری تصویر: {str(e)}"
            print(error_msg)
            return tk.Label(self.main_frame, text=error_msg, 
                        font=self.font_small, fg='red', bg=self.transparent_color, wraplength=300)

    def update_timer(self):
        """آپدیت زمان‌سنج و مدیریت پایان زمان"""
        if self.timer_id:
            self.master.after_cancel(self.timer_id)
            
        if self.time_left <= 0:
            self.submit_answer(None)
            return
            
        self.timer_label.config(text=f"00 : {self.time_left:02d}")
        
        
        if self.time_left <= 3:
            self.timer_label.config(fg='red')
        elif self.time_left <= 6:
             self.timer_label.config(fg='orange')
        else:
             self.timer_label.config(fg='blue')

        self.time_left -= 1
        self.timer_id = self.master.after(1000, self.update_timer)
        
    def submit_answer(self, selected_emotion):
        """ثبت پاسخ کاربر"""
        if self.timer_id:
            self.master.after_cancel(self.timer_id)
            self.timer_id = None 
            
        end_time = time.time()
        reaction_time = end_time - self.start_time if selected_emotion is not None else 10.0
        self.reaction_times.append(reaction_time)
        
        is_correct = False
        if selected_emotion is not None:
            
             correct_emotion = self.current_q['CorrectEmotion']
             
            
             if self.is_control:
                  is_correct = (selected_emotion == correct_emotion)
             
             else:
                  is_correct = (selected_emotion == correct_emotion) 
        if not self.is_training and not self.is_control:
            # ✅ آزمون اصلی
            if is_correct:
                result_text = "✅ آفرین! درست بود."
                self.current_score += 1
            else:
                result_text = f"❌ اشتباه بود. پاسخ درست: {self.current_q['CorrectEmotion']}"
                save_mistake_details(self, {
                    'selected': selected_emotion,
                    'correct': self.current_q['CorrectEmotion'],
                    'pic_num': self.current_q.get('PicNum', None)
                })
                self.current_score -= 1
        else:
            
            if is_correct:
                result_text = "🌟 درست جواب دادی! (تمرینی)"
            else:
                result_text = f"😅 اشتباه شد. پاسخ درست: {self.current_q['CorrectEmotion']}"
            
            self.current_score = 0

        
        if self.current_score > 10:
            self.current_score = 10
        elif self.current_score < 0:
            self.current_score = 0

        
        try:
            if hasattr(self, 'score_label'):
                if not self.is_training and not self.is_control:
                    self.score_label.config(text=f"امتیاز شما: {self.current_score}")
                else:
                    self.score_label.config(text="") 
        except:
            pass


           
            if not self.is_training and not self.is_control:
                 save_mistake_details(self, {
                     'selected': selected_emotion,
                     'correct': self.current_q['CorrectEmotion'],
                     'pic_num': self.current_q['PicNum'] 
                 })
                 
      
        if not self.is_training and not self.is_control:
             self.block_answers.append({
                 'pic_num': self.current_q['PicNum'],
                 'correct': is_correct,
                 'reaction_time': reaction_time,
                 'selected': selected_emotion
             })
             
       
        self.show_feedback(result_text, is_correct, reaction_time)

    def show_feedback(self, message, is_correct, reaction_time):
        """نمایش بازخورد سریع به کاربر و آماده‌سازی برای سوال بعد"""
        self.clear_main_frame()
        self.bind_background(self.main_frame, 'passzamine.png') 

        feedback_frame = tk.Frame(self.main_frame, bg=self.form_bg_color, padx=30, pady=30, borderwidth=5, relief="ridge")
        feedback_frame.place(relx=0.5, rely=0.5, anchor=tk.CENTER)
        
        bg_color = 'lightgreen' if is_correct else 'lightcoral'
        
        tk.Label(feedback_frame, text=message, font=self.font_large, bg=bg_color, fg="#3F51B5", pady=10).pack(pady=10)
        
        tk.Label(feedback_frame, text=f"زمان پاسخ: {reaction_time:.2f} ثانیه", font=self.font_medium, bg=self.form_bg_color).pack(pady=5)
        
        self.question_index += 1
        
      
        self.master.after(1500, self.show_question) 
    def show_break_screen(self):
        """نمایش صفحه استراحت با تایمر و دکمه ادامه دستی"""
        self.clear_main_frame()
        self.bind_background(self.main_frame, 'pas.jpg') 

        break_frame = tk.Frame(self.main_frame, bg='#FFFDE7', padx=40, pady=40, borderwidth=8, relief="raised")
        break_frame.place(relx=0.5, rely=0.5, anchor=tk.CENTER, width=500, height=400)

       
        tk.Label(break_frame, text="زمان استراحت! ☕", font=("B Nazanin", 28, "bold"), fg="#FF6F00", bg='#FFFDE7').pack(pady=20)
        
       
        tk.Label(break_frame, text="نیمه راه رو طی کردی! یه استراحت کوتاه داشته باش", 
                font=("B Nazanin", 16), bg='#FFFDE7', wraplength=400).pack(pady=10)
        
        
        self.break_timer_label = tk.Label(break_frame, text="30", font=("Arial", 48, "bold"), 
                                        fg="darkred", bg='#FFFDE7')
        self.break_timer_label.pack(pady=30)

        
        self.continue_button = tk.Button(
            break_frame, 
            text="⏳ لطفاً منتظر بمانید...", 
            state='disabled',
            font=("B Nazanin", 18, "bold"),
            bg="#B0BEC5",
            fg="white",
            padx=30,
            pady=15,
            relief="raised",
            bd=4,
            cursor="watch"
        )
        self.continue_button.pack(pady=20)

        
        self.remaining_break_time = BREAK_TIME_SECONDS
        self._update_break_timer()
    def _update_break_timer(self):
        """آپدیت تایمر استراحت و فعال‌سازی دکمه بعد از اتمام زمان"""
        self.break_timer_label.config(text=f"{self.remaining_break_time}")

        if self.remaining_break_time <= 0:
            
            self.continue_button.config(
                text="ادامه آزمون ➡️", 
                state='normal',
                bg=self.color_primary,
                fg="white",
                cursor="hand2",
                command=self._continue_after_break  
            )
            return 

        self.remaining_break_time -= 1
        self.master.after(1000, self._update_break_timer)


    def _continue_after_break(self):
        """ادامه آزمون بعد از کلیک کاربر روی دکمه ادامه"""
        
        if self.question_index == 5:
            self.question_index += 1  
            self.show_question()
    def show_break_screen(self):
        """⏸ نمایش صفحه استراحت بعد از سؤال پنجم"""
        self.clear_main_frame()
        self.bind_background(self.main_frame, 'pas.jpg')

        frame = tk.Frame(self.main_frame, bg="#FFF3E0", padx=40, pady=40, relief="ridge", bd=8)
        frame.place(relx=0.5, rely=0.5, anchor="center")

        tk.Label(frame, text="⏸ وقت استراحته! ", font=("B Nazanin", 30, "bold"), bg="#FFF3E0", fg="#BF360C").pack(pady=15)
        tk.Label(frame, text="می‌تونی کمی استراحت کنی...\nآزمون بعد از چند ثانیه ادامه پیدا می‌کنه 😌", 
                 font=("B Nazanin", 20), bg="#FFF3E0", fg="#3E2723").pack(pady=10)

        
        continue_btn = tk.Button(frame, text="ادامه آزمون ▶️", state="disabled",
                                 font=("B Nazanin", 20, "bold"),
                                 bg="#4CAF50", fg="white", padx=30, pady=10, bd=6, relief="raised")
        continue_btn.pack(pady=20)

        break_seconds = BREAK_TIME_SECONDS  

        countdown_label = tk.Label(frame, text=f"{break_seconds} ثانیه تا ادامه...", 
                                   font=("B Nazanin", 18), bg="#FFF3E0", fg="blue")
        countdown_label.pack(pady=10)

        def countdown():
            nonlocal break_seconds
            break_seconds -= 1
            if break_seconds <= 0:
                countdown_label.config(text="زمان استراحت تمام شد ✅")
                continue_btn.config(state="normal", bg="#43A047")
            else:
                countdown_label.config(text=f"{break_seconds} ثانیه تا ادامه...")
                self.master.after(1000, countdown)

        def resume_quiz():
            frame.destroy()
            self.show_question()

        continue_btn.config(command=resume_quiz)
        self.master.after(1000, countdown)

    def handle_block_end(self):
        """مدیریت پایان یک بلوک آزمون اصلی"""
        
        # ذخیره نمرات و آپدیت سطح بعدی
        save_block_score_and_details(self) 
        

        user_info = load_participant_data(self.participant_name, self.participant_class, self.azmon_id)
         
             

        self.clear_main_frame()
        self.bind_background(self.main_frame, 'pas.jpg')
        
        end_frame = tk.Frame(self.main_frame, bg='#E8F5E9', padx=40, pady=40, borderwidth=5, relief="groove")
        end_frame.place(relx=0.5, rely=0.5, anchor=tk.CENTER)
        
        tk.Label(end_frame, text=f"بلوک آزمون {self.current_azmon_num - 1} تمام شد! 🥳", font=self.font_large, fg="#1B5E20", bg='#E8F5E9').pack(pady=10)
        

        tk.Label(end_frame, text=f"امتیاز این بلوک: {self.current_score} از {BLOCK_SIZE}", font=self.font_large, fg="#FF6F00", bg='#FFF8E1', padx=10, pady=5, relief="raised").pack(pady=15)

        

        tk.Button(end_frame, text="شروع بلوک بعدی ➡️", command=self.start_main_block, font=self.font_medium, bg=self.color_primary, fg="white", padx=10, pady=5, relief="raised", bd=3).pack(side=tk.LEFT, padx=10, pady=20)
        
        tk.Button(end_frame, text="پایان آزمون و منو", command=self.setup_main_menu, font=self.font_medium, bg="#B0BEC5", fg="white", padx=10, pady=5, relief="raised", bd=3).pack(side=tk.RIGHT, padx=10, pady=20)


    
    def create_modal_window(self, title, size="400x300", bg_image=None):
        """ساخت یک پنجره Modal برای رتبه‌بندی"""
        modal = tk.Toplevel(self.master)
        modal.title(title)
        modal.geometry(size)
        modal.transient(self.master) 
        modal.grab_set() 
        self.master.wait_window(modal)
        return modal
    def show_ranking_page(self):
        self.clear_main_frame()
        self.bind_background(self.main_frame, 'pas.jpg')

        content_frame = tk.Frame(self.main_frame, bg='white', borderwidth=5, relief="ridge", padx=20, pady=20)
        content_frame.place(relx=0.5, rely=0.5, anchor=tk.CENTER)

        tk.Label(content_frame, text="جدول امتیازات 🥇", font=self.font_large, bg='white', fg="#3F51B5").pack(pady=10)

        try:
            if not os.path.exists('person.xlsx'):
                raise FileNotFoundError("فایل person.xlsx پیدا نشد.")

            df = pd.read_excel('person.xlsx')
            if df.empty:
                raise ValueError("فایل person.xlsx خالی است.")


            azmon_cols = [col for col in df.columns if str(col).startswith('آزمون_')]
            if not azmon_cols:
                raise ValueError("هیچ ستون آزمونی پیدا نشد.")


            def get_last_score(row):
                for col in reversed(azmon_cols):
                    val = row[col]
                    if pd.notna(val) and str(val).strip() != '':
                        try:
                            return int(float(val))
                        except:
                            continue
                return 0

            df['LastScore'] = df.apply(get_last_score, axis=1)


            name_col = 'نام' if 'نام' in df.columns else 'name'
            if name_col not in df.columns:
                raise ValueError("ستون 'نام' پیدا نشد.")


            df_sorted = df.sort_values(by='LastScore', ascending=False).head(10)


            table_frame = tk.Frame(content_frame, bg='white')
            table_frame.pack(pady=10)


            header_frame = tk.Frame(table_frame, bg='#3F51B5')
            header_frame.grid(row=0, column=0, columnspan=3, sticky='ew')
            headers = ["رتبه", "نام", "آخرین نمره"]
            for i, header in enumerate(headers):
                tk.Label(header_frame, text=header, font=self.font_medium, bg='#3F51B5', fg='white', width=12, anchor='center').grid(row=0, column=i)


            for rank, (idx, row) in enumerate(df_sorted.iterrows(), start=1):
                row_frame = tk.Frame(table_frame, bg='white')
                row_frame.grid(row=rank, column=0, columnspan=3, sticky='ew')
                tk.Label(row_frame, text=str(rank), font=self.font_medium, bg='white', width=12).grid(row=0, column=0)
                tk.Label(row_frame, text=str(row[name_col]), font=self.font_medium, bg='white', width=12).grid(row=0, column=1)
                tk.Label(row_frame, text=str(row['LastScore']), font=self.font_medium, bg='white', width=12).grid(row=0, column=2)

        except Exception as e:
            tk.Label(content_frame, text=f"خطا: {str(e)}", font=self.font_medium, bg='white', fg='red').pack(pady=10)

        tk.Button(content_frame, text="بازگشت به منو", command=self.setup_main_menu, font=self.font_medium, bg=self.color_button, fg="white").pack(pady=10)
if __name__ == "__main__":
    root = tk.Tk()
    app = EmotionTaskApp(root)
    root.mainloop()