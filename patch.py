import re
import os

with open("app.py", "r", encoding="utf-8") as f:
    content = f.read()

# 1. Add imports and loader logic
top_replacement = """import tkinter as tk
from tkinter import messagebox, ttk, simpledialog, filedialog, colorchooser
import customtkinter as ctk
import threading
import os
import time
import openpyxl
import sys
import json
from PIL import Image

# إعداد الإستايل العام لـ CustomTkinter
ctk.set_appearance_mode("Dark")

# --- نظام ألوان استوديو الواجهة ---
COLORS_FILE = "colors.json"
DEFAULT_COLORS = {
    "app_bg": "#0f172a",
    "frame_bg": "#1e293b",
    "text_color": "white",
    "label_text": "#A9A9A9",
    "box_bg": "#1e293b",
    "add_btn": "#2b82bb",
    "import_btn": "#8e44ad",
    "select_all_btn": "#e67e22",
    "deselect_all_btn": "#c0392b",
    "save_tpl_btn": "#8e44ad",
    "send_bulk_btn": "#2fa572",
    "single_send_btn": "#c0392b",
    "support_btn": "#c0392b",
    "studio_btn": "#f39c12",
    "image_btn": "#34495e",
    "clear_img_btn": "#c0392b"
}

def load_app_colors():
    if os.path.exists(COLORS_FILE):
        try:
            with open(COLORS_FILE, "r", encoding="utf-8") as f:
                return {**DEFAULT_COLORS, **json.load(f)}
        except:
            pass
    return DEFAULT_COLORS
    
app_colors = load_app_colors()
# ----------------------------------

selected_image_path = ""
"""
content = re.sub(r'import tkinter as tk.*?selected_image_path = ""\n', top_replacement, content, flags=re.DOTALL)

# 2. Add Color Studio before app.mainloop() where UI is defined
studio_code = """
def open_color_studio():
    studio = ctk.CTkToplevel(app)
    studio.title("استوديو الألوان ومصمم الواجهة 🎨")
    studio.geometry("450x650")
    studio.transient(app)
    studio.grab_set()
    studio.configure(fg_color=app_colors["app_bg"])
    
    ctk.CTkLabel(studio, text="قم بتفصيل تطبيقك كأنه جديد!", font=("Arial", 16, "bold"), text_color=app_colors["text_color"]).pack(pady=10)
    
    scroll_frame = ctk.CTkScrollableFrame(studio, fg_color="transparent")
    scroll_frame.pack(fill="both", expand=True, padx=10, pady=10)
    
    temp_colors = app_colors.copy()
    
    color_names = {
        "app_bg": "لون التبويبات والخلفية الكلية",
        "frame_bg": "لون الإطارات المرجعية داخلياً",
        "text_color": "لون النصوص الأساسية بالواجهة",
        "label_text": "لون العناوين والنصوص الفرعية",
        "box_bg": "لون خلفية مربعات الكتابة (النص)",
        "add_btn": "لون زر إضافة جهة اتصال",
        "import_btn": "لون زر استيراد إكسل",
        "select_all_btn": "لون زر تحديد الكل",
        "deselect_all_btn": "لون زر إلغاء التحديد",
        "save_tpl_btn": "لون حفظ النص كقالب",
        "send_bulk_btn": "زر الإرسال للمجموعة (الرئيسي)",
        "single_send_btn": "زر إطلاق الإرسال الفردي (البرق)",
        "support_btn": "زر الدعم وبناء النسخة",
        "studio_btn": "لون زر استوديو الألوان نفسه",
        "image_btn": "زر إرفاق صورة",
        "clear_img_btn": "زر مسح الصورة"
    }
    
    def pick_color(key, btn):
        color_code = colorchooser.askcolor(title=f"اختر {color_names[key]}", initialcolor=temp_colors[key])[1]
        if color_code:
            temp_colors[key] = color_code
            btn.configure(fg_color=color_code)
            
    for key, ar_name in color_names.items():
        row = ctk.CTkFrame(scroll_frame, fg_color="transparent")
        row.pack(fill="x", pady=5)
        
        lbl = ctk.CTkLabel(row, text=ar_name, font=("Arial", 13, "bold"), width=300, anchor="e", text_color=app_colors["text_color"])
        lbl.pack(side="right", padx=10)
        
        btn = ctk.CTkButton(row, text="اختر اللون", fg_color=temp_colors[key], text_color="white" if key != "text_color" else "black", width=120)
        btn.configure(command=lambda k=key, b=btn: pick_color(k, b))
        btn.pack(side="left", padx=10)
        
    def save_and_close():
        with open(COLORS_FILE, "w", encoding="utf-8") as f:
            json.dump(temp_colors, f, indent=4)
        messagebox.showinfo("تحديث الألوان", "تم حفظ المظهر بنجاح!\\nالرجاء إعادة تشغيل التطبيق أو الضغط على زر (بناء النسخة) لحفظ وتطبيق النتيجة النهائية.")
        studio.destroy()
        
    ctk.CTkButton(studio, text="💾 حفظ وتطبيق سمة الألوان", font=("Arial", 14, "bold"), fg_color="#2ecc71", hover_color="#27ae60", command=save_and_close).pack(pady=15, padx=20, fill="x")

# =========================================================
# ==================== واجهة المستخدم ====================
"""
content = re.sub(r'# =========================================================\n# ==================== واجهة المستخدم ====================', studio_code, content)

# 3. Add Custom Studio Button
insert_btn_code = """
global supp_btn
supp_btn = ctk.CTkButton(supp_btn_frame, text="⚙️ الدعم (بناء نسختك)", command=build_app, corner_radius=8, font=("Arial", 12, "bold"), fg_color=app_colors["support_btn"], hover_color="#962d22", width=180)
supp_btn.pack(side="right")

studio_btn = ctk.CTkButton(supp_btn_frame, text="🎨 استوديو الألوان", command=open_color_studio, corner_radius=8, font=("Arial", 12, "bold"), fg_color=app_colors["studio_btn"], hover_color="#e67e22", width=150)
studio_btn.pack(side="right", padx=10)
"""
content = re.sub(r'global supp_btn\nsupp_btn.*?supp_btn.pack\(side="right"\)', insert_btn_code.strip(), content, flags=re.DOTALL)

# 4. Dynamic color replacements 
reps = [
    ('app.configure(fg_color="#0f172a")', 'app.configure(fg_color=app_colors["app_bg"])'),
    ('fg_color="#1e293b"', 'fg_color=app_colors["frame_bg"]'),
    ('segmented_button_fg_color="#0f172a"', 'segmented_button_fg_color=app_colors["app_bg"]'),
    ('background="#1e293b"', 'background=app_colors["frame_bg"]'),
    ('foreground="white"', 'foreground=app_colors["text_color"]'),
    ('fieldbackground="#1e293b"', 'fieldbackground=app_colors["frame_bg"]'),
    ('background="#0f172a"', 'background=app_colors["app_bg"]'),
    ('text_color="gray"', 'text_color=app_colors["label_text"]'),
    ('text_color="#A9A9A9"', 'text_color=app_colors["label_text"]'),
    ('fg_color="#0f172a"', 'fg_color=app_colors["app_bg"]'),
    ('text_color="#2fa572"', 'text_color=app_colors["send_bulk_btn"]'),
    ('add_btn = ctk.CTkButton(add_inner, text="➕ إضافة جهة", command=add_contact, corner_radius=8, font=("Arial", 14, "bold"), fg_color="#2b82bb"', 'add_btn = ctk.CTkButton(add_inner, text="➕ إضافة جهة", command=add_contact, corner_radius=8, font=("Arial", 14, "bold"), fg_color=app_colors["add_btn"]'),
    ('import_btn = ctk.CTkButton(add_inner, text="📥 استيراد إكسل", command=import_excel, corner_radius=8, font=("Arial", 14, "bold"), fg_color="#8e44ad"', 'import_btn = ctk.CTkButton(add_inner, text="📥 استيراد إكسل", command=import_excel, corner_radius=8, font=("Arial", 14, "bold"), fg_color=app_colors["import_btn"]'),
    ('image_btn = ctk.CTkButton(image_frame, text="🖼️ إرفاق صورة", command=select_image, font=("Arial", 12, "bold"), fg_color="#34495e"', 'image_btn = ctk.CTkButton(image_frame, text="🖼️ إرفاق صورة", command=select_image, font=("Arial", 12, "bold"), fg_color=app_colors["image_btn"]'),
    ('clear_img_btn = ctk.CTkButton(image_frame, text="❌", width=30, command=clear_image, fg_color="#c0392b"', 'clear_img_btn = ctk.CTkButton(image_frame, text="❌", width=30, command=clear_image, fg_color=app_colors["clear_img_btn"]'),
    ('select_all_btn = ctk.CTkButton(btn_frame, text="✅ تحديد الكل", command=select_all, corner_radius=8, font=("Arial", 12, "bold"), fg_color="#e67e22"', 'select_all_btn = ctk.CTkButton(btn_frame, text="✅ تحديد الكل", command=select_all, corner_radius=8, font=("Arial", 12, "bold"), fg_color=app_colors["select_all_btn"]'),
    ('deselect_all_btn = ctk.CTkButton(btn_frame, text="🚫 إلغاء التحديد", command=deselect_all, corner_radius=8, font=("Arial", 12, "bold"), fg_color="#c0392b"', 'deselect_all_btn = ctk.CTkButton(btn_frame, text="🚫 إلغاء التحديد", command=deselect_all, corner_radius=8, font=("Arial", 12, "bold"), fg_color=app_colors["deselect_all_btn"]'),
    ('save_tpl_btn = ctk.CTkButton(template_frame, text="📥 حفظ النص كقالب", command=save_template, corner_radius=8, width=120, font=("Arial", 12, "bold"), fg_color="#8e44ad"', 'save_tpl_btn = ctk.CTkButton(template_frame, text="📥 حفظ النص كقالب", command=save_template, corner_radius=8, width=120, font=("Arial", 12, "bold"), fg_color=app_colors["save_tpl_btn"]'),
    ('send_btn = ctk.CTkButton(tab_bulk, text="🚀 إرسال الرسالة للمحددين", command=send_bulk, corner_radius=20, font=("Arial", 18, "bold"), height=55)', 'send_btn = ctk.CTkButton(tab_bulk, text="🚀 إرسال الرسالة للمحددين", command=send_bulk, corner_radius=20, font=("Arial", 18, "bold"), height=55, fg_color=app_colors["send_bulk_btn"])'),
    ('single_send_btn = ctk.CTkButton(single_inner, text="🚀 إطلاق الرسالة فوراً!", command=send_single, corner_radius=18, font=("Arial", 20, "bold"), height=65, fg_color="#c0392b"', 'single_send_btn = ctk.CTkButton(single_inner, text="🚀 إطلاق الرسالة فوراً!", command=send_single, corner_radius=18, font=("Arial", 20, "bold"), height=65, fg_color=app_colors["single_send_btn"]')
]

for old, new in reps:
    content = content.replace(old, new)

# 5. Input backgrounds
content = re.sub(r'name_entry = ctk.CTkEntry\((.*?)\)', r'name_entry = ctk.CTkEntry(\1, fg_color=app_colors["box_bg"], text_color=app_colors["text_color"])', content)
content = re.sub(r'phone_entry = ctk.CTkEntry\((.*?)\)', r'phone_entry = ctk.CTkEntry(\1, fg_color=app_colors["box_bg"], text_color=app_colors["text_color"])', content)
content = re.sub(r'single_phone_entry = ctk.CTkEntry\((.*?)\)', r'single_phone_entry = ctk.CTkEntry(\1, fg_color=app_colors["box_bg"], text_color=app_colors["text_color"])', content)

content = re.sub(r'msg_text = ctk.CTkTextbox\((.*?)\)', r'msg_text = ctk.CTkTextbox(\1, fg_color=app_colors["box_bg"], text_color=app_colors["text_color"])', content)
content = re.sub(r'single_msg_text = ctk.CTkTextbox\((.*?)\)', r'single_msg_text = ctk.CTkTextbox(\1, fg_color=app_colors["box_bg"], text_color=app_colors["text_color"])', content)

with open("app.py", "w", encoding="utf-8") as f:
    f.write(content)
