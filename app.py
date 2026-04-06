import tkinter as tk
from tkinter import messagebox, ttk, simpledialog, filedialog, colorchooser
import customtkinter as ctk
import threading
import os
import time
import openpyxl
import sys
import json
import datetime
from hijridate import Hijri, Gregorian
from PIL import Image
from whatsapp_driver import WhatsAppDriver

# إعداد الإستايل العام لـ CustomTkinter
ctk.set_appearance_mode("Dark")

# --- نظام ألوان استوديو الواجهة ---
COLORS_FILE = "colors.json"
DEFAULT_COLORS = {
    "app_bg": "#111b21",
    "frame_bg": "#202c33",
    "text_color": "#e9edef",
    "label_text": "#8696a0",
    "box_bg": "#2a3942",
    "add_btn": "#00a884",
    "import_btn": "#005c4b",
    "select_all_btn": "#00a884",
    "deselect_all_btn": "#ef4444",
    "save_tpl_btn": "#008069",
    "send_bulk_btn": "#00a884",
    "single_send_btn": "#00a884",
    "support_btn": "#8696a0",
    "studio_btn": "#25d366",
    "image_btn": "#005c4b",
    "clear_img_btn": "#ef4444"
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

def fix_arabic_shortcuts(widget):
    if hasattr(widget, '_textbox'):
        native_widget = widget._textbox
    elif hasattr(widget, '_entry'):
        native_widget = widget._entry
    else:
        native_widget = widget

    def force_paste(e=None):
        try:
            native_widget.event_generate("<<Paste>>")
        except:
            pass
        return "break"

    def force_copy(e=None):
        try:
            native_widget.event_generate("<<Copy>>")
        except:
            pass
        return "break"
        
    def force_cut(e=None):
        try:
            native_widget.event_generate("<<Cut>>")
        except:
            pass
        return "break"

    def force_select_all(e=None):
        try:
            native_widget.event_generate("<<SelectAll>>")
        except:
            pass
        return "break"

    def on_keypress(event):
        # التحقق مما إذا كان زر Control مضغوطاً (event.state & 4)
        if event.state & 4:
            if event.char == 'ر': return force_paste(event)
            elif event.char == 'ؤ': return force_copy(event)
            elif event.char == 'ء': return force_cut(event)
            elif event.char == 'ش': return force_select_all(event)
            
    native_widget.bind("<KeyPress>", on_keypress, add="+")
    
    # إنشاء قائمة الزر الأيمن المنسدلة
    menu = tk.Menu(widget, tearoff=0, font=("Arial", 12))
    menu.add_command(label="لصق (Paste)", command=force_paste)
    menu.add_command(label="نسخ (Copy)", command=force_copy)
    menu.add_command(label="قص (Cut)", command=force_cut)
    menu.add_separator()
    menu.add_command(label="تحديد الكل (Select All)", command=force_select_all)

    def show_menu(event):
        try:
            # أهم نقطة: التركيز على الحقل قبل اللصق لتجنب اللصق في مكان آخر
            widget.focus()
            native_widget.focus_set()
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    native_widget.bind("<Button-3>", show_menu)

def resource_path(relative_path):
    """ Get absolute path to resource, works for dev and for PyInstaller """
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

EXCEL_FILE = "contacts.xlsx"
TEMPLATES_FILE = "templates.xlsx"

def init_excel():
    if not os.path.exists(EXCEL_FILE):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Contacts"
        ws.append(["الاسم", "رقم الجوال"])
        wb.save(EXCEL_FILE)
        
    TEMPLATE_EXCEL = "قالب_استيراد_الارقام.xlsx"
    if not os.path.exists(TEMPLATE_EXCEL):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "المستلمين"
        ws.append(["الاسم", "رقم الجوال"])
        wb.save(TEMPLATE_EXCEL)

def init_templates():
    if not os.path.exists(TEMPLATES_FILE):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Templates"
        ws.append(["الاختصار", "نص الرسالة"])
        wb.save(TEMPLATES_FILE)

def load_contacts():
    for item in tree.get_children():
        tree.delete(item)
    
    if not os.path.exists(EXCEL_FILE):
        init_excel()
        return

    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb.active
    
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] and row[1]:
            tree.insert("", tk.END, values=("☐", row[0], row[1]))

def add_contact():
    name = name_entry.get().strip()
    phone = phone_entry.get().strip()
    
    if not name or not phone:
        messagebox.showwarning("تنبيه", "أدخل الاسم ورقم الجوال")
        return
        
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb.active
    ws.append([name, phone])
    wb.save(EXCEL_FILE)
    
    name_entry.delete(0, tk.END)
    phone_entry.delete(0, tk.END)
    phone_entry.insert(0, "+966")
    
    load_contacts()
    messagebox.showinfo("نجاح", "تمت إضافة جهة الاتصال بنجاح")

def import_excel():
    file_path = filedialog.askopenfilename(title="اختر ملف الإكسل", filetypes=[("Excel Files", "*.xlsx *.xls")])
    if not file_path:
        return
    try:
        import_wb = openpyxl.load_workbook(file_path)
        import_ws = import_wb.active
        
        main_wb = openpyxl.load_workbook(EXCEL_FILE)
        main_ws = main_wb.active
        
        count = 0
        for row in import_ws.iter_rows(min_row=1, values_only=True):
            if row[0] and row[1]:
                # تخطي الهيدر إذا وجد
                if str(row[0]).strip() == "الاسم" or str(row[1]).strip() == "رقم الجوال":
                    continue
                main_ws.append([row[0], row[1]])
                count += 1
                
        main_wb.save(EXCEL_FILE)
        load_contacts()
        messagebox.showinfo("نجاح", f"تم استيراد {count} جهة اتصال بنجاح!")
    except Exception as e:
        messagebox.showerror("خطأ", f"حدث خطأ أثناء الاستيراد: {str(e)}")

def select_image():
    global selected_image_path
    file_path = filedialog.askopenfilename(title="اختر صورة/ملف", filetypes=[("Image Files", "*.png *.jpg *.jpeg *.gif"), ("All Files", "*.*")])
    if file_path:
        selected_image_path = file_path
        file_name = os.path.basename(file_path)
        
        try:
            img = Image.open(file_path)
            img.thumbnail((250, 150)) # إنشاء مصغرة
            ctk_img = ctk.CTkImage(light_image=img, dark_image=img, size=img.size)
            # تحديث الواجهة بحيث تختفي الكلمة وتظهر الصورة
            image_label.configure(image=ctk_img, text="")
        except Exception:
            # إذا لم تكن صورة أو حدث خطأ، إظهار الاسم فقط
            image_label.configure(image=None, text=file_name)
            
        clear_img_btn.grid(row=0, column=2, padx=5)

def clear_image():
    global selected_image_path
    selected_image_path = ""
    image_label.configure(image=None, text="لا يوجد مرفق")
    clear_img_btn.grid_remove()

def toggle_checkbox(event):
    region = tree.identify("region", event.x, event.y)
    if region == "cell":
        column = tree.identify_column(event.x)
        if column == "#1": # عمود التحديد
            item = tree.identify_row(event.y)
            if item:
                values = list(tree.item(item, "values"))
                if values[0] == "☐":
                    values[0] = "☑"
                    tree.item(item, tags=("selected_row",))
                else:
                    values[0] = "☐"
                    tree.item(item, tags=())
                tree.item(item, values=values)

def load_templates_into_combo():
    if not os.path.exists(TEMPLATES_FILE):
        init_templates()
        template_combo.configure(values=["اضف قوالب أولاً"])
        return
    wb = openpyxl.load_workbook(TEMPLATES_FILE)
    ws = wb.active
    templates = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0]: # الاختصار موجود
            templates.append(str(row[0]))
    
    if templates:
        template_combo.configure(values=templates)
    else:
        template_combo.configure(values=["لا توجد قوالب محفوظة"])

def on_template_selected(choice):
    shortcut = choice
    if not shortcut or "لا توجد" in shortcut or "اضف" in shortcut: return
    wb = openpyxl.load_workbook(TEMPLATES_FILE)
    ws = wb.active
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] == shortcut:
            msg_text.delete("1.0", tk.END)
            msg_text.insert(tk.END, row[1])
            break

def save_template():
    msg = msg_text.get("1.0", tk.END).strip()
    if not msg:
        messagebox.showwarning("تنبيه", "النص فارغ، اكتب رسالة أولاً لحفظها كقالب.")
        return
    shortcut = simpledialog.askstring("حفظ قالب", "اكتب اسماً أو اختصاراً للرسالة\n(مثال: رسالة تعميم، معايدة العيد):")
    if not shortcut:
        return
        
    shortcut = shortcut.strip()
    if not shortcut: return
    
    wb = openpyxl.load_workbook(TEMPLATES_FILE)
    ws = wb.active
    
    found = False
    for row in ws.iter_rows(min_row=2):
        if row[0].value == shortcut:
            row[1].value = msg
            found = True
            break
            
    if not found:
        ws.append([shortcut, msg])
        
    wb.save(TEMPLATES_FILE)
    load_templates_into_combo()
    template_combo.set(shortcut)
    messagebox.showinfo("نجاح", f"تم حفظ القالب '{shortcut}' بنجاح.")

def delete_selected_contacts():
    selected_items = [item for item in tree.get_children() if tree.item(item, "values")[0] == "☑"]
    if not selected_items:
        messagebox.showwarning("تنبيه", "الرجاء تحديد جهة اتصال واحدة على الأقل عبر مربعات التحديد ☑ للحذف.")
        return
        
    if not messagebox.askyesno("تأكيد الحذف", f"هل أنت متأكد من حذف {len(selected_items)} جهة اتصال محددة؟ (لن يمكنك التراجع)"):
        return
        
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb.active
    
    to_delete = [(str(tree.item(item, "values")[1]), str(tree.item(item, "values")[2])) for item in selected_items]
    
    existing_data = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] and row[1]:
            existing_data.append((str(row[0]), str(row[1])))
            
    new_data = [item for item in existing_data if item not in to_delete]
    
    ws.delete_rows(2, ws.max_row)
    for row in new_data:
        ws.append([row[0], row[1]])
        
    wb.save(EXCEL_FILE)
    load_contacts()
    messagebox.showinfo("نجاح", "تم الحذف بنجاح!")

def select_all():
    for item in tree.get_children():
        values = list(tree.item(item, "values"))
        values[0] = "☑"
        tree.item(item, values=values, tags=("selected_row",))

def deselect_all():
    for item in tree.get_children():
        values = list(tree.item(item, "values"))
        values[0] = "☐"
        tree.item(item, values=values, tags=())

def send_bulk():
    contacts_to_send = []
    for item in tree.get_children():
        values = tree.item(item, "values")
        if values[0] == "☑":
            contacts_to_send.append({"name": values[1], "phone": values[2]})

    if not contacts_to_send:
        messagebox.showwarning("تنبيه", "الرجاء تحديد جهة اتصال واحدة على الأقل عبر مربعات التحديد ☑.")
        return
        
    msg = msg_text.get("1.0", tk.END).strip()
    if not msg and not selected_image_path:
        messagebox.showwarning("تنبيه", "أدخل نص الرسالة أو أرفق ملفاً")
        return

    def run():
        try:
            status_label.configure(text="⏳ جاري فتح واتساب...")
            send_btn.configure(state="disabled")
            progress_bar.set(0)
            percent_label.configure(text="0%")
            app.update_idletasks()

            driver = WhatsAppDriver(headless=headless_var.get())

            if not driver.load_session():
                status_label.configure(text="❌ فشل تسجيل الدخول أو إغلاق التطبيق")
                send_btn.configure(state="normal")
                return

            success_count = 0
            fail_count = 0
            total_contacts = len(contacts_to_send)
            start_time = time.time()

            for i, contact in enumerate(contacts_to_send, 1):
                phone = str(contact["phone"])
                name = contact["name"]
                
                status_label.configure(text=f"⏳ الإرسال إلى: {name} ({i}/{total_contacts})...")
                
                success = driver.send_message(
                    phone=phone,
                    text=msg,
                    file_path=selected_image_path if selected_image_path else None
                )

                if success:
                    success_count += 1
                else:
                    fail_count += 1
                    
                progress_val = (i / total_contacts)
                progress_bar.set(progress_val)
                percent_label.configure(text=f"{int(progress_val * 100)}%")
                
                # حساب الوقت
                elapsed = time.time() - start_time
                avg_time = elapsed / i
                remaining = avg_time * (total_contacts - i)
                
                elapsed_str = time.strftime("%M:%S", time.gmtime(elapsed))
                remaining_str = time.strftime("%M:%S", time.gmtime(remaining))
                
                time_info_label.configure(text=f"المنقضي: {elapsed_str} | المتبقي المتوقع: {remaining_str} | ({i}/{total_contacts})")
                
                app.update_idletasks()
                    
                time.sleep(2) # انتظار بسيط بين الرسائل

            status_label.configure(text=f"✅ اكتمل الإرسال الجماعي: {success_count} نجاح، {fail_count} فشل")
            driver.close()
            send_btn.configure(state="normal")
            
            messagebox.showinfo(
                "تقرير الإرسال", 
                f"إجمالي المحددين: {total_contacts}\n"
                f"✅ تم الإرسال بنجاح: {success_count}\n"
                f"❌ المفقودين/فشل الاتصال: {fail_count}"
            )

        except Exception as e:
            messagebox.showerror("خطأ", str(e))
            status_label.configure(text="❌ خطأ أثناء الإرسال")
            send_btn.configure(state="normal")

    threading.Thread(target=run).start()

def send_single():
    phone = single_phone_entry.get().strip()
    msg = single_msg_text.get("1.0", tk.END).strip()
    
    if not phone or not msg:
        messagebox.showwarning("تنبيه", "الرجاء إدخال رقم الجوال ونص الرسالة")
        return

    def run_single():
        try:
            single_status_label.configure(text="⏳ جاري فتح واتساب للرسالة السريعة...")
            single_send_btn.configure(state="disabled")

            driver = WhatsAppDriver(headless=headless_var.get())

            if not driver.load_session():
                single_status_label.configure(text="❌ فشل تسجيل الدخول")
                single_send_btn.configure(state="normal")
                return

            single_status_label.configure(text=f"⏳ جاري إرسال الرسالة إلى {phone}...")
            
            success = driver.send_message(
                phone=phone,
                text=msg,
                file_path=None
            )

            if success:
                single_status_label.configure(text="✅ تم الإرسال بنجاح لـ " + phone)
                time.sleep(2)  # انتظار بسيط بعد الإرسال
                messagebox.showinfo("نجاح", "تم إرسال الرسالة السريعة بنجاح! 🚀")
                single_phone_entry.delete(0, tk.END)
                single_phone_entry.insert(0, "+966")
                single_msg_text.delete("1.0", tk.END)
            else:
                single_status_label.configure(text="❌ فشل الإرسال، الرقم غير مدعوم ربما.")
                messagebox.showerror("خطأ", "فشل الإرسال، الرجاء التأكد من الرقم والاتصال.")
                
            driver.close()
            single_send_btn.configure(state="normal")

        except Exception as e:
            messagebox.showerror("خطأ داخلي", str(e))
            single_status_label.configure(text="❌ خطأ أثناء الإرسال")
            single_send_btn.configure(state="normal")

    threading.Thread(target=run_single).start()

def build_app():
    pwd = simpledialog.askstring("لوحة التحكم", "الرجاء إدخال رقم الطوارئ والدعم (2210):", show="*")
    if pwd != "2210":
        if pwd is not None:
            messagebox.showerror("خطأ", "كلمة المرور غير صحيحة!")
        return
        
    def worker():
        try:
            supp_btn.configure(text="⏳ جاري بناء نسخة جديدة...", state="disabled", fg_color="#e67e22")
            app.update()
            
            import subprocess
            if getattr(sys, 'frozen', False):
                base_dir = os.path.dirname(sys.executable)
            else:
                base_dir = os.path.dirname(os.path.abspath(__file__))
            
            isolated_python = os.path.join(base_dir, "Python38_32", "python.exe")
            if os.path.exists(isolated_python):
                python_path = isolated_python
            else:
                python_path = sys.executable
                if "python" not in python_path.lower():
                    python_path = "python"
                    
            process_kwargs = {}
            if os.name == 'nt':
                process_kwargs['creationflags'] = 0x08000000
                
            process = subprocess.Popen([python_path, "build.py"], stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, **process_kwargs)
            stdout, stderr = process.communicate()
            
            if process.returncode == 0:
                messagebox.showinfo("تم بنجاح", "✅ اكتمل بناء النسخة الجديدة بنجاح!\nتم حذف النسخة القديمة وإنشاء نسخة جديدة في مجلد dist لزميلك.")
            else:
                messagebox.showerror("خطأ في التجميع", f"حدث خطأ أثناء التجميع:\n{stderr}")
                
        except Exception as e:
            messagebox.showerror("خطأ داخلي", f"فشل تشغيل عملية البناء:\n{str(e)}")
        finally:
            supp_btn.configure(text="⚙️ الدعم (بناء نسختك)", state="normal", fg_color="#c0392b")

    threading.Thread(target=worker, daemon=True).start()


def open_color_studio():
    studio = ctk.CTkToplevel(app)
    studio.title("استوديو الألوان ومصمم الواجهة 🎨")
    studio.geometry("500x750")
    studio.transient(app)
    studio.grab_set()
    studio.configure(fg_color=app_colors["app_bg"])
    
    ctk.CTkLabel(studio, text="الأشكال الجاهزة:", font=("Arial", 16, "bold"), text_color=app_colors["text_color"]).pack(pady=(15, 5))
    
    preset_frame = ctk.CTkFrame(studio, fg_color="transparent")
    preset_frame.pack(fill="x", pady=5, padx=10)
    
    PRESETS = {
        "الرئيسي": DEFAULT_COLORS.copy(),
        "الليلي": {
            "app_bg": "#000000", "frame_bg": "#121212", "text_color": "#ffffff", "label_text": "#a0a0a0", "box_bg": "#1e1e1e", "add_btn": "#2980b9", "import_btn": "#8e44ad", "select_all_btn": "#2980b9", "deselect_all_btn": "#c0392b", "save_tpl_btn": "#16a085", "send_bulk_btn": "#2980b9", "single_send_btn": "#2980b9", "support_btn": "#7f8c8d", "studio_btn": "#f39c12", "image_btn": "#d35400", "clear_img_btn": "#c0392b"
        },
        "الرياضي": {
            "app_bg": "#eef2f3", "frame_bg": "#ffffff", "text_color": "#2c3e50", "label_text": "#7f8c8d", "box_bg": "#f9f9f9", "add_btn": "#27ae60", "import_btn": "#2ecc71", "select_all_btn": "#27ae60", "deselect_all_btn": "#e74c3c", "save_tpl_btn": "#16a085", "send_bulk_btn": "#27ae60", "single_send_btn": "#27ae60", "support_btn": "#95a5a6", "studio_btn": "#8e44ad", "image_btn": "#2980b9", "clear_img_btn": "#e74c3c"
        },
        "المحيط": {
            "app_bg": "#0f172a", "frame_bg": "#1e293b", "text_color": "#f8fafc", "label_text": "#94a3b8", "box_bg": "#334155", "add_btn": "#0ea5e9", "import_btn": "#0284c7", "select_all_btn": "#0ea5e9", "deselect_all_btn": "#ef4444", "save_tpl_btn": "#10b981", "send_bulk_btn": "#0ea5e9", "single_send_btn": "#0ea5e9", "support_btn": "#64748b", "studio_btn": "#8b5cf6", "image_btn": "#3b82f6", "clear_img_btn": "#ef4444"
        }
    }
    
    btn_refs = {}
    temp_colors = app_colors.copy()
    
    def apply_preset(name):
        colors = PRESETS[name]
        for k, v in colors.items():
            temp_colors[k] = v
            if k in btn_refs:
                btn_refs[k].configure(fg_color=v)
                
    # Add preset buttons side by side
    for pname in reversed(list(PRESETS.keys())):
        ctk.CTkButton(preset_frame, text=pname, width=80, font=("Arial", 12, "bold"), fg_color="#34495e", hover_color="#2c3e50", command=lambda n=pname: apply_preset(n)).pack(side="right", padx=5, expand=True)

    ctk.CTkLabel(studio, text="أو قم بتفصيل الألوان قطعة قطعة:", font=("Arial", 16, "bold"), text_color=app_colors["text_color"]).pack(pady=10)
    
    scroll_frame = ctk.CTkScrollableFrame(studio, fg_color="transparent")
    scroll_frame.pack(fill="both", expand=True, padx=10, pady=10)
    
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
        btn_refs[key] = btn
        
    def save_and_close():
        with open(COLORS_FILE, "w", encoding="utf-8") as f:
            json.dump(temp_colors, f, indent=4)
        messagebox.showinfo("إعادة التشغيل المطلوبة", "تم حفظ المظهر بنجاح!\nسيتم الآن إغلاق التطبيق لتطبيق الألوان الجديدة.. الرجاء الدخول له مرة أخرى لترى الشكل الجديد.")
        os._exit(0)
        
    ctk.CTkButton(studio, text="💾 حفظ وتطبيق سمة الألوان", font=("Arial", 14, "bold"), fg_color="#2ecc71", hover_color="#27ae60", command=save_and_close).pack(pady=15, padx=20, fill="x")

# =========================================================
# ==================== واجهة المستخدم ====================

# =========================================================

app = ctk.CTk()
app.title("هدية صديقي")
icon_path = resource_path("whatsapp.ico")
if os.path.exists(icon_path):
    app.iconbitmap(icon_path)
app.geometry("850x500")
app.minsize(400, 400)
app.configure(fg_color=app_colors["app_bg"])

class HScrollableAppFrame(ctk.CTkFrame):
    def __init__(self, master, **kwargs):
        super().__init__(master, **kwargs)
        self.grid_rowconfigure(0, weight=1)
        self.grid_columnconfigure(0, weight=1)
        
        self.canvas = tk.Canvas(self, bg=app_colors["app_bg"], highlightthickness=0)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        
        self.hsb = ctk.CTkScrollbar(self, orientation="horizontal", command=self.canvas.xview)
        self.hsb.grid(row=1, column=0, sticky="ew")
        
        self.canvas.configure(xscrollcommand=self.hsb.set)
        
        self.inner = ctk.CTkFrame(self.canvas, fg_color="transparent")
        self.window_id = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
        
        self.inner.bind("<Configure>", self._on_frame_configure)
        self.canvas.bind("<Configure>", self._on_canvas_configure)

    def _on_frame_configure(self, event=None):
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))

    def _on_canvas_configure(self, event):
        self.canvas.itemconfig(self.window_id, height=self.canvas.winfo_height())
        if self.canvas.winfo_width() > self.inner.winfo_reqwidth():
            self.canvas.itemconfig(self.window_id, width=self.canvas.winfo_width())
        else:
            self.canvas.itemconfig(self.window_id, width="")

main_wrapper = HScrollableAppFrame(app, fg_color="transparent")
main_wrapper.pack(fill="both", expand=True)

app_root = main_wrapper.inner

# إعداد ملفات قاعدة البيانات
init_excel()
init_templates()

# متغير التخفي المشترك (يعمل في كل التبويبات)
headless_var = ctk.BooleanVar(value=False)

# ----------------- متغيرات وتصميم المجدول (طابور رسائل) -----------------
scheduled_jobs = []
schedule_thread_running = True
sending_lock = threading.Lock()

def update_jobs_ui():
    try:
        for widget in scheduled_jobs_inner.winfo_children():
            widget.destroy()
            
        if not scheduled_jobs:
            lbl = ctk.CTkLabel(scheduled_jobs_inner, text="لا يوجد رسائل مجدولة حالياً", font=("Segoe UI", 12), text_color=app_colors["label_text"])
            lbl.pack(pady=10)
            return
            
        for job in scheduled_jobs:
            job_frame = ctk.CTkFrame(scheduled_jobs_inner, fg_color=app_colors["app_bg"], corner_radius=6)
            job_frame.pack(fill="x", pady=2, padx=2)
            
            target_str = job["target_time"].strftime("%I:%M %p | %Y-%m-%d").replace("AM", "ص").replace("PM", "م")
            job_lbl = ctk.CTkLabel(job_frame, text=f"⏱️ {target_str}\nلـ {len(job['contacts'])} مستلم", font=("Segoe UI", 11, "bold"), text_color=app_colors["text_color"], justify="right")
            job_lbl.pack(side="right", padx=5, pady=2)
            
            cancel_btn = ctk.CTkButton(job_frame, text="❌", width=30, height=30, fg_color="#e74c3c", hover_color="#c0392b", font=("Arial", 12), corner_radius=5, command=lambda j_id=job["id"]: cancel_job(j_id))
            cancel_btn.pack(side="left", padx=5, pady=2)
    except Exception as e:
        print("UI Update error:", e)

def cancel_job(job_id):
    global scheduled_jobs
    scheduled_jobs = [j for j in scheduled_jobs if j["id"] != job_id]
    update_jobs_ui()

def execute_sending_background(job):
    with sending_lock:
        try:
            app.after(0, lambda: status_label.configure(text="⏳ جاري البدء بمهمة مجدولة الخفية..."))
            app.after(0, lambda: send_btn.configure(state="disabled"))
            app.after(0, lambda: progress_bar.set(0))
            app.after(0, lambda: percent_label.configure(text="0%"))

            driver = WhatsAppDriver(headless=headless_var.get())
            if not driver.load_session():
                app.after(0, lambda: status_label.configure(text="❌ فشل فتح المتصفح للمهمة المجدولة"))
                app.after(0, lambda: send_btn.configure(state="normal"))
                return

            success_count = 0
            fail_count = 0
            total_contacts = len(job["contacts"])
            start_time = time.time()

            for i, contact in enumerate(job["contacts"], 1):
                phone = str(contact["phone"])
                name = contact["name"]
                
                app.after(0, lambda n=name, i=i, t=total_contacts: status_label.configure(text=f"⏳ المجدول إلى: {n} ({i}/{t})..."))
                
                success = driver.send_message(
                    phone=phone,
                    text=job["message"],
                    file_path=job["image_path"]
                )

                if success:
                    success_count += 1
                else:
                    fail_count += 1
                    
                progress_val = (i / total_contacts)
                app.after(0, lambda p=progress_val: progress_bar.set(p))
                app.after(0, lambda p=progress_val: percent_label.configure(text=f"{int(p * 100)}%"))
                
                elapsed = time.time() - start_time
                avg_time = elapsed / i
                remaining = avg_time * (total_contacts - i)
                
                elapsed_str = time.strftime("%M:%S", time.gmtime(elapsed))
                remaining_str = time.strftime("%M:%S", time.gmtime(remaining))
                
                app.after(0, lambda e=elapsed_str, r=remaining_str, idx=i, tot=total_contacts: time_info_label.configure(text=f"المنقضي: {e} | المتبقي المتوقع: {r} | ({idx}/{tot})"))
                time.sleep(2)

            app.after(0, lambda s=success_count, f=fail_count: status_label.configure(text=f"✅ اكتملت المهمة: {s} نجاح، {f} فشل"))
            driver.close()
            app.after(0, lambda: send_btn.configure(state="normal"))
            
            # Show a discreet notification if the user is busy
            app.after(0, lambda: messagebox.showinfo("الجدولة اكتملت", f"تم انتهاء الإرسال للمهمة المجدولة لعدد {total_contacts} مستلم."))
            
        except Exception as e:
            app.after(0, lambda: status_label.configure(text=f"❌ حدث خطأ في النظام المجدول"))
            app.after(0, lambda: send_btn.configure(state="normal"))

def schedule_tracker():
    global scheduled_jobs
    while schedule_thread_running:
        now = datetime.datetime.now()
        jobs_to_run = []
        for job in list(scheduled_jobs):
            # Give it a 1 minute grace period for triggers if needed, but exact <= is precise.
            if job["target_time"] <= now:
                jobs_to_run.append(job)
        
        for job in jobs_to_run:
            if job in scheduled_jobs:
                scheduled_jobs.remove(job)
                app.after(0, update_jobs_ui)
                # Launch thread. It will wait for the lock if another instance is sending.
                threading.Thread(target=execute_sending_background, args=(job,), daemon=True).start()
            
        time.sleep(2)

threading.Thread(target=schedule_tracker, daemon=True).start()

# ----------------- شريط التنبيه الإجباري -----------------
warning_frame = ctk.CTkFrame(app_root, fg_color="#fdfafa", border_width=2, border_color="#e74c3c", corner_radius=15)
warning_frame.pack(pady=(15, 0), padx=20, fill="x")

warning_title = ctk.CTkLabel(warning_frame, text="⚠️ هام جداً قبل المتابعة ⚠️", 
                             text_color="#c0392b", font=("Arial", 22, "bold"))
warning_title.pack(pady=(12, 0))

warning_desc = ctk.CTkLabel(warning_frame, text="Google Chrome لاستخدام هذا التطبيق يجب فتح الواتساب عبر متصفح جوجل كروم", 
                            text_color="#333333", font=("Arial", 16, "bold"))
warning_desc.pack(pady=(5, 12))

def open_chrome_site():
    import webbrowser
    webbrowser.open("https://www.google.com/chrome/")

chrome_btn = ctk.CTkButton(warning_frame, text="فتح كروم الآن 🌐", command=open_chrome_site,
                           fg_color="#1a73e8", hover_color="#1557b0", text_color="white",
                           font=("Segoe UI", 16, "bold"), corner_radius=20, height=45, width=200)
chrome_btn.pack(pady=(0, 15))

# ----------------- إعداد التبويبات الفخمة -----------------
tabview = ctk.CTkTabview(app_root, corner_radius=15, fg_color=app_colors["frame_bg"], segmented_button_fg_color=app_colors["app_bg"], segmented_button_selected_color="#2b82bb")
tabview.pack(fill="both", expand=True, padx=20, pady=(10, 20))

tab_bulk = tabview.add("جماعية رسالة")
tab_single = tabview.add("فردية رسالة")
tabview.set("جماعية رسالة")

# ----------------- تنسيق الجدول (Treeview) الليلي -----------------
# نظراً لأن CustomTkinter لا يوفر جدولاً جاهزاً حتى الآن، نقوم بتزيين جدول tk ليتلاءم مع النمط الداكن الخرافي!
style = ttk.Style()
style.theme_use("default")
style.configure("Treeview", 
                background="#ffffff",
                foreground="#000000",
                rowheight=45,
                fieldbackground="#ffffff",
                borderwidth=0,
                font=("Segoe UI", 17, "bold"))
style.map('Treeview', background=[('selected', '#2fa572')], foreground=[('selected', '#ffffff')])

style.configure("Treeview.Heading", 
                background=app_colors["app_bg"],
                foreground=app_colors["text_color"],
                relief="flat",
                font=("Segoe UI", 18, "bold"),
                padding=5)
style.map("Treeview.Heading", background=[('active', '#444444')])

# ==================== التبويب الأول (الأصدقاء) ====================

split_container = ctk.CTkFrame(tab_bulk, fg_color="transparent")
split_container.pack(fill="both", expand=True)

content_pane = ctk.CTkScrollableFrame(split_container, fg_color="transparent")
content_pane.pack(side="right", fill="both", expand=True, padx=(10, 0))

control_pane = ctk.CTkScrollableFrame(split_container, width=400, fg_color=app_colors["frame_bg"], corner_radius=12)
control_pane.pack(side="left", fill="both", pady=10, padx=(0, 10))

supp_btn_frame = ctk.CTkFrame(content_pane, fg_color="transparent")
supp_btn_frame.pack(fill="x", padx=10, pady=(10, 0))

global supp_btn
supp_btn = ctk.CTkButton(supp_btn_frame, text="⚙️ الدعم (بناء نسختك)", command=build_app, corner_radius=8, font=("Arial", 12, "bold"), fg_color=app_colors["support_btn"], hover_color="#962d22", width=180)
supp_btn.pack(side="right")

studio_btn = ctk.CTkButton(supp_btn_frame, text="🎨 استوديو الألوان", command=open_color_studio, corner_radius=8, font=("Arial", 12, "bold"), fg_color=app_colors["studio_btn"], hover_color="#e67e22", width=150)
studio_btn.pack(side="right", padx=10)

# 1- إطار إضافة جهات الاتصال بطريقة أنيقة
add_frame = ctk.CTkFrame(content_pane, corner_radius=12, fg_color=app_colors["frame_bg"])
add_frame.pack(fill="x", padx=10, pady=10)

add_inner = ctk.CTkFrame(add_frame, fg_color="transparent")
add_inner.pack(side="right", pady=10, padx=10)

ctk.CTkLabel(add_inner, text="الاسم:", font=("Arial", 14, "bold"), text_color=app_colors["label_text"]).grid(row=0, column=0, pady=10, padx=10, sticky="e")
name_entry = ctk.CTkEntry(add_inner, width=200, font=("Arial", 13), fg_color=app_colors["box_bg"], text_color="#000000", border_width=2, corner_radius=8)
name_entry.grid(row=0, column=1, pady=10, padx=10)
fix_arabic_shortcuts(name_entry)

ctk.CTkLabel(add_inner, text="رقم الجوال:", font=("Arial", 14, "bold"), text_color=app_colors["label_text"]).grid(row=1, column=0, pady=10, padx=10, sticky="e")
phone_entry = ctk.CTkEntry(add_inner, width=200, font=("Arial", 13), fg_color=app_colors["box_bg"], text_color="#000000", border_width=2, corner_radius=8)
phone_entry.insert(0, "+966")
phone_entry.grid(row=1, column=1, pady=10, padx=10)
fix_arabic_shortcuts(phone_entry)

add_btn = ctk.CTkButton(add_inner, text="➕ إضافة جهة", command=add_contact, corner_radius=8, font=("Arial", 14, "bold"), fg_color=app_colors["add_btn"], hover_color="#1c6494")
add_btn.grid(row=0, column=2, rowspan=2, padx=10, ipady=8)

import_btn = ctk.CTkButton(add_inner, text="📥 استيراد إكسل", command=import_excel, corner_radius=8, font=("Arial", 14, "bold"), fg_color=app_colors["import_btn"], hover_color="#732d91")
import_btn.grid(row=0, column=3, rowspan=2, padx=5, ipady=8)

# قسم رفع الصورة المصغر في الزاوية اليسرى
image_frame = ctk.CTkFrame(add_frame, fg_color="transparent")
image_frame.pack(side="left", pady=10, padx=20)

image_btn = ctk.CTkButton(image_frame, text="🖼️ إرفاق صورة", command=select_image, font=("Arial", 12, "bold"), fg_color=app_colors["image_btn"], hover_color="#2c3e50", width=100)
image_btn.grid(row=0, column=0, padx=5)

image_label = ctk.CTkLabel(image_frame, text="لا يوجد مرفق\n(مساحة أوسع)", font=("Arial", 13), text_color=app_colors["label_text"], width=250, height=120, corner_radius=10, fg_color=app_colors["app_bg"])
image_label.grid(row=0, column=1, padx=10)

clear_img_btn = ctk.CTkButton(image_frame, text="❌", width=30, command=clear_image, fg_color=app_colors["clear_img_btn"], hover_color="#962d22")

# 2- إطار القائمة المخصصة
list_frame = ctk.CTkFrame(content_pane, corner_radius=12, fg_color=app_colors["frame_bg"])
list_frame.pack(fill="both", expand=True, padx=10, pady=5)

ctk.CTkLabel(list_frame, text="قائمة الأصدقاء المحفوظين (انقر لتحديد المستلمين أو استخدم زر التحديد)", font=("Segoe UI", 15, "bold"), text_color=app_colors["label_text"]).pack(pady=(10,0))

tree_scroll = ctk.CTkScrollbar(list_frame)
tree_scroll.pack(side="left", fill="y", pady=10, padx=(10,0))

tree = ttk.Treeview(list_frame, columns=("Select", "Name", "Phone"), show="headings", selectmode="extended", yscrollcommand=tree_scroll.set)
tree.heading("Select", text="☑")
tree.heading("Name", text="🎭 الاسم")
tree.heading("Phone", text="📞 رقم الجوال")
tree.column("Select", width=50, anchor="center")
tree.column("Name", width=200, anchor="center")
tree.column("Phone", width=250, anchor="center")
tree.tag_configure("selected_row", background="#2fa572")
tree.bind("<ButtonRelease-1>", toggle_checkbox)
tree.pack(fill="both", expand=True, padx=10, pady=10)
tree_scroll.configure(command=tree.yview)

btn_frame = ctk.CTkFrame(list_frame, fg_color="transparent")
btn_frame.pack(fill="x", pady=5, padx=10)
select_all_btn = ctk.CTkButton(btn_frame, text="✅ تحديد الكل", command=select_all, corner_radius=8, font=("Arial", 12, "bold"), fg_color=app_colors["select_all_btn"], hover_color="#d35400")
select_all_btn.pack(side="right")

deselect_all_btn = ctk.CTkButton(btn_frame, text="🚫 إلغاء التحديد", command=deselect_all, corner_radius=8, font=("Arial", 12, "bold"), fg_color=app_colors["deselect_all_btn"], hover_color="#962d22")
deselect_all_btn.pack(side="right", padx=10)

delete_btn = ctk.CTkButton(btn_frame, text="🗑️ حذف المحدد", command=delete_selected_contacts, corner_radius=8, font=("Arial", 12, "bold"), fg_color="#e74c3c", hover_color="#c0392b")
delete_btn.pack(side="left", padx=10)

# 3- إطار الرسالة وتحديد القوالب
msg_frame = ctk.CTkFrame(content_pane, corner_radius=12, fg_color=app_colors["frame_bg"])
msg_frame.pack(fill="x", padx=10, pady=10)

template_frame = ctk.CTkFrame(msg_frame, fg_color="transparent")
template_frame.pack(fill="x", pady=10, padx=10)

save_tpl_btn = ctk.CTkButton(template_frame, text="📥 حفظ النص كقالب", command=save_template, corner_radius=8, width=120, font=("Arial", 12, "bold"), fg_color=app_colors["save_tpl_btn"], hover_color="#732d91")
save_tpl_btn.pack(side="left")

template_combo = ctk.CTkOptionMenu(template_frame, width=200, command=on_template_selected, font=("Arial", 13, "bold"), dropdown_font=("Arial", 12), corner_radius=8)
template_combo.pack(side="right")
template_combo.set("اختر قالب محفوظ...")

ctk.CTkLabel(template_frame, text="قوالب الرسائل الجاهزة:", font=("Arial", 14, "bold")).pack(side="right", padx=10)

msg_text = ctk.CTkTextbox(msg_frame, height=100, font=("Arial", 15), fg_color=app_colors["box_bg"], text_color="#000000", corner_radius=10, border_width=1, border_color="#333333")
msg_text.pack(fill="both", padx=10, pady=5)
fix_arabic_shortcuts(msg_text)

# 4- خيارات وأزرار التحكم
options_frame = ctk.CTkFrame(control_pane, fg_color="transparent")
options_frame.pack(fill="x", padx=10, pady=(5,0))

headless_switch = ctk.CTkSwitch(options_frame, text="متصفح صامت / بالخلفية 🕶️", variable=headless_var, font=("Arial", 13, "bold"), onvalue=True, offvalue=False)
headless_switch.pack(side="right")

send_btn = ctk.CTkButton(control_pane, text="🚀 إرسال الرسالة للمحددين", command=send_bulk, corner_radius=20, font=("Arial", 18, "bold"), height=55, fg_color=app_colors["send_bulk_btn"])
send_btn.pack(pady=(20, 10), padx=20, fill="x")

def open_schedule_popup():
    checked = False
    for item in tree.get_children():
        if tree.item(item, "values")[0] == "☑":
            checked = True
            break
    if not checked:
        messagebox.showwarning("تنبيه", "الرجاء تحديد جهة اتصال واحدة على الأقل عبر مربعات التحديد ☑.")
        return

    top = ctk.CTkToplevel(app)
    top.title("⏰ جدولة الإرسال")
    top.geometry("450x320")
    top.transient(app)
    top.grab_set()

    ctk.CTkLabel(top, text="متى تريد أن يقوم النظام بإرسال الرسالة تلقائياً؟", font=("Segoe UI", 16, "bold"), text_color=app_colors["text_color"]).pack(pady=15)

    now = datetime.datetime.now()
    hijri_now = Gregorian.today().to_hijri()
    
    date_frame = ctk.CTkFrame(top, fg_color="transparent")
    date_frame.pack(pady=5)
    
    ctk.CTkLabel(date_frame, text="التاريخ الهجري (سنة / شهر / يوم):", font=("Segoe UI", 13, "bold")).grid(row=0, column=0, columnspan=3, pady=(0, 5))
    
    year_var = tk.StringVar(value=str(hijri_now.year))
    year_cb = ctk.CTkOptionMenu(date_frame, variable=year_var, values=[str(hijri_now.year), str(hijri_now.year+1)], width=80)
    year_cb.grid(row=1, column=2, padx=5)
    
    month_var = tk.StringVar(value=f"{hijri_now.month:02d}")
    month_cb = ctk.CTkOptionMenu(date_frame, variable=month_var, values=[f"{m:02d}" for m in range(1, 13)], width=70)
    month_cb.grid(row=1, column=1, padx=5)
    
    day_var = tk.StringVar(value=f"{hijri_now.day:02d}")
    day_cb = ctk.CTkOptionMenu(date_frame, variable=day_var, values=[f"{d:02d}" for d in range(1, 31)], width=70)
    day_cb.grid(row=1, column=0, padx=5)

    time_frame = ctk.CTkFrame(top, fg_color="transparent")
    time_frame.pack(pady=15)
    ctk.CTkLabel(time_frame, text="الساعة (الفترة / ساعة : دقيقة):", font=("Segoe UI", 13, "bold")).grid(row=0, column=0, columnspan=3, pady=(0, 5))
    
    current_hour12 = now.hour % 12
    if current_hour12 == 0: current_hour12 = 12
    ampm_now = "مساءً" if now.hour >= 12 else "صباحاً"
    
    ampm_var = tk.StringVar(value=ampm_now)
    ampm_cb = ctk.CTkOptionMenu(time_frame, variable=ampm_var, values=["صباحاً", "مساءً"], width=80)
    ampm_cb.grid(row=1, column=2, padx=5)
    
    hour_var = tk.StringVar(value=f"{current_hour12:02d}")
    hour_cb = ctk.CTkOptionMenu(time_frame, variable=hour_var, values=[f"{h:02d}" for h in range(1, 13)], width=70)
    hour_cb.grid(row=1, column=1, padx=5)
    
    min_var = tk.StringVar(value=f"{now.minute:02d}")
    min_cb = ctk.CTkOptionMenu(time_frame, variable=min_var, values=[f"{m:02d}" for m in range(60)], width=70)
    min_cb.set(f"{now.minute:02d}")
    min_cb.grid(row=1, column=0, padx=5)

    def confirm():
        global scheduled_jobs
        try:
            h_year = int(year_var.get())
            h_month = int(month_var.get())
            h_day = int(day_var.get())
            
            greg_date = Hijri(h_year, h_month, h_day).to_gregorian()
            
            h12 = int(hour_var.get())
            ampm = ampm_var.get()
            
            if ampm == "مساءً" and h12 < 12:
                h24 = h12 + 12
            elif ampm == "صباحاً" and h12 == 12:
                h24 = 0
            else:
                h24 = h12
                
            m = int(min_var.get())
            
            target = datetime.datetime(greg_date.year, greg_date.month, greg_date.day, h24, m)
            if target <= datetime.datetime.now():
                messagebox.showerror("خطأ", "الوقت المحدد من الماضي! يرجى اختيار وقت مستقبلي.")
                return
                
            contacts_list = []
            for item in tree.get_children():
                values = tree.item(item, "values")
                if values[0] == "☑":
                    contacts_list.append({"name": values[1], "phone": values[2]})
                    
            if not contacts_list:
                return # Should not happen unless they uncheck during popup
                
            msg = msg_text.get("1.0", tk.END).strip()
            
            job = {
                "id": str(int(time.time() * 1000)),
                "target_time": target,
                "contacts": contacts_list,
                "message": msg,
                "image_path": selected_image_path
            }
            
            scheduled_jobs.append(job)
            scheduled_jobs.sort(key=lambda j: j["target_time"])
            update_jobs_ui()
            
            top.destroy()
            messagebox.showinfo("تمت الجدولة بنجاح", f"تم حفظ الرسالة لـ {len(contacts_list)} شخص، سيتم الإرسال في {target.strftime('%Y-%m-%d %I:%M %p')}.\nيمكنك الآن كتابة رسالة أخرى وجدولتها أيضاً دون أي تعارض!")
        except Exception as e:
            messagebox.showerror("خطأ", f"حدث خطأ أثناء الجدولة، تأكد من التاريخ. التفاصيل: {str(e)}")

    ctk.CTkButton(top, text="اعتماد الجدولة (تُحفظ بشكل مستقل)", font=("Segoe UI", 14, "bold"), fg_color="#27ae60", hover_color="#2ecc71", command=confirm, height=40).pack(pady=10)

schedule_btn = ctk.CTkButton(control_pane, text="⏰ جدولة الإرسال في وقت محدد", command=open_schedule_popup, corner_radius=20, font=("Segoe UI", 16, "bold"), height=45, fg_color="#e67e22", hover_color="#d35400", text_color="white")
schedule_btn.pack(pady=(0, 15), padx=20, fill="x")

# شريط الإنجاز المتطور
progress_frame = ctk.CTkFrame(control_pane, fg_color="transparent", height=60)
progress_frame.pack(fill="x", padx=10, pady=5)

progress_bar = ctk.CTkProgressBar(progress_frame, height=22, corner_radius=10, progress_color="#2ecc71")
progress_bar.set(0)
progress_bar.place(relx=0.5, rely=0.3, anchor="center", relwidth=1)

percent_label = ctk.CTkLabel(progress_frame, text="0%", font=("Arial", 11, "bold"), text_color="#1E1E1E")
percent_label.place(relx=0.5, rely=0.3, anchor="center")

time_info_label = ctk.CTkLabel(progress_frame, text="المنقضي: 00:00 | المتبقي المتوقع: 00:00 | (0/0)", font=("Segoe UI", 16, "bold"), text_color=app_colors["label_text"])
time_info_label.place(relx=0.5, rely=0.8, anchor="center")

status_label = ctk.CTkLabel(control_pane, text="مُستعد للإرسال للمجموعة", text_color=app_colors["label_text"], font=("Segoe UI", 16, "bold"))
status_label.pack(pady=(5, 5))

scheduled_jobs_container = ctk.CTkFrame(control_pane, fg_color="transparent")
scheduled_jobs_container.pack(fill="both", expand=True, padx=15, pady=(5, 10))

ctk.CTkLabel(scheduled_jobs_container, text="المهام المجدولة بالخلفية ⏳", font=("Segoe UI", 14, "bold"), text_color=app_colors["add_btn"]).pack(anchor="e", pady=(0, 5))
scheduled_jobs_inner = ctk.CTkScrollableFrame(scheduled_jobs_container, fg_color=app_colors["box_bg"], corner_radius=10, height=130)
scheduled_jobs_inner.pack(fill="both", expand=True)
update_jobs_ui() # Initialize with "empty" status

def open_guide_popup():
    top = ctk.CTkToplevel(app)
    top.title("دليل استخدام التطبيق")
    top.geometry("650x700")
    top.grab_set()
    
    ctk.CTkLabel(top, text="💡 الدليل الشامل لاستخدام المرسال التلقائي", font=("Segoe UI", 22, "bold"), text_color="#188140").pack(pady=(20, 10))
    
    scroll_frame = ctk.CTkScrollableFrame(top, fg_color="transparent")
    scroll_frame.pack(fill="both", expand=True, padx=20, pady=10)
    
    guide_text = (
        "🌐 الشروط الأساسية (مهم جداً):\n"
        "- تأكد من أن حساب الواتساب الخاص بك متصل، وأن جاهزك به إنترنت مستقر.\n"
        "- لا تقم بإغلاق نافذة المتصفح التي تفتح تلقائياً أثناء الإرسال.\n\n"
        
        "📋 طريقة النسخ واللصق:\n"
        "- يمكنك نسخ أي نص من خارج البرنامج، ثم الضغط بـ (الزر الأيمن للماوس 🖱️)\n"
        "  داخل أي مربع نص (مثل خانة الرسالة أو الرقم) لتظهر لك خيارات (اللصق، النسخ، القص) بسهولة.\n\n"
        
        "👥 قائمة الأشخاص (الجدول):\n"
        "- 📥 استيراد إكسل: يمكنك استيراد قائمة كاملة بضغط زر.\n"
        "- ➕ إضافة جهة: لإضافة شخص يدوياً.\n"
        "- يمكنك تحديد الأشخاص المراد إرسال رسالة لهم عبر وضع علامة (☑) من خلال النقر عليهم.\n\n"
        
        "📝 الرسالة والمرفق:\n"
        "- يمكنك كتابة رسالتك في المربع المخصص، أو حفظها كقالب جاهز للرجوع إليه لاحقاً.\n"
        "- 🖼️ إرفاق صورة: يدعم البرنامج إرسال صورة واحدة مع النص كخيار إضافي.\n\n"
        
        "⏰ الجدولة المتعددة (رسائل المستقبل):\n"
        "- يمكنك برمجة أكثر من رسالة في أوقات مختلفة! \n"
        "- فقط اكتب رسالتك > حدد الأشخاص > اضغط على (⏰ جدولة الإرسال) واعتمد الموعد.\n"
        "- بعدها يمكنك فوراً مسح الشاشة وكتابة رسالة جديدة وتحديد أشخاص آخرين لجدولتها لموعد جديد.\n"
        "- البرنامج سيجمع كل مواعيدك في قائمة (المهام المجدولة بالخلفية ⏳) ويرسلها تباعاً.\n\n"
        
        "🚀 انطلاق الإرسال المباشر:\n"
        "- إذا أردت الإرسال الآن دون جدولة، فقط اضغط على الزر الأخضر وسيتم الإرسال للصحب المحددين مباشرة."
    )
    
    for paragraph in guide_text.split('\n\n'):
        if not paragraph.strip(): continue
        card = ctk.CTkFrame(scroll_frame, fg_color="#ffffff", corner_radius=10)
        card.pack(fill="x", pady=8)
        lbl = ctk.CTkLabel(card, text=paragraph.strip(), font=("Segoe UI", 16, "bold"), text_color="#000000", justify="right", wraplength=550)
        lbl.pack(anchor="e", padx=15, pady=15)
        
    ctk.CTkButton(top, text="حسناً، فهمت الاستخدام 👍", font=("Segoe UI", 16, "bold"), fg_color="#2ecc71", hover_color="#27ae60", height=45, command=top.destroy).pack(pady=(10, 20))

guide_btn = ctk.CTkButton(control_pane, text="💡 طريقة استخدام التطبيق", command=open_guide_popup, corner_radius=15, font=("Segoe UI", 16, "bold"), height=50, fg_color=app_colors["studio_btn"], hover_color="#188140", text_color="white")
guide_btn.pack(pady=(10, 20), padx=20, fill="x")

# ==================== التبويب الثاني (تجربة لمرة واحدة) ====================

single_inner = ctk.CTkScrollableFrame(tab_single, corner_radius=15, fg_color=app_colors["frame_bg"])
single_inner.pack(fill="both", expand=True, padx=20, pady=20)

ctk.CTkLabel(single_inner, text="المرسال السريع ✉️", font=("Arial", 24, "bold"), text_color=app_colors["send_bulk_btn"]).pack(pady=(30, 10))
ctk.CTkLabel(single_inner, text="أرسل رسالة سريعة دون الحاجة لحفظ رقم المستلم\nأو تكرار خطوات التعبئة. مثالي للأشخاص المؤقتين.", text_color=app_colors["label_text"], font=("Arial", 14)).pack(pady=(0,30))

ctk.CTkLabel(single_inner, text="رقم الجوال:", font=("Arial", 16, "bold")).pack(anchor="e", pady=(10,5), padx=40)
single_phone_entry = ctk.CTkEntry(single_inner, width=320, height=50, font=("Arial", 20, "bold"), fg_color=app_colors["box_bg"], text_color="#000000", justify="center", corner_radius=12)
single_phone_entry.insert(0, "+966")
single_phone_entry.pack(pady=5)
fix_arabic_shortcuts(single_phone_entry)

ctk.CTkLabel(single_inner, text="نص الرسالة المطلوبة:", font=("Arial", 16, "bold")).pack(anchor="e", pady=(25, 5), padx=40)
single_msg_text = ctk.CTkTextbox(single_inner, width=500, height=200, font=("Arial", 16), fg_color=app_colors["box_bg"], text_color="#000000", corner_radius=12, border_width=1, border_color="#333333")
single_msg_text.pack(pady=5)
fix_arabic_shortcuts(single_msg_text)

s_options_frame = ctk.CTkFrame(single_inner, fg_color="transparent")
s_options_frame.pack(fill="x", pady=20, padx=50)
single_headless_switch = ctk.CTkSwitch(s_options_frame, text="تشغيل صامت 🕶️", variable=headless_var, font=("Arial", 13, "bold"), onvalue=True, offvalue=False)
single_headless_switch.pack(side="right")

single_send_btn = ctk.CTkButton(single_inner, text="🚀 إطلاق الرسالة فوراً!", command=send_single, corner_radius=18, font=("Arial", 20, "bold"), height=65, fg_color=app_colors["single_send_btn"], hover_color="#962d22")
single_send_btn.pack(pady=20, padx=60, fill="x")

single_status_label = ctk.CTkLabel(single_inner, text="مُستعد للإرسال الفردي", text_color=app_colors["label_text"], font=("Arial", 12))
single_status_label.pack(pady=10)

# ==================== التشغيل النهائي ====================
info_frame = ctk.CTkFrame(app_root, fg_color="transparent")
info_frame.pack(side="bottom", fill="x", pady=(0, 10))
ctk.CTkLabel(info_frame, text="💡 تلميح ودّي: لضمان نجاح الإرسال، درعك الأول هو التأكد من أن حساب الواتساب الخاص بك مسجل الدخول،\nوأن جهازك متصل بالإنترنت. 🛡️", text_color="#7FA1C3", font=("Arial", 12, "bold")).pack()

load_contacts()
load_templates_into_combo()
app.mainloop()