import customtkinter as ctk
from tkinter import filedialog, messagebox
import pandas as pd
from automation_bot import webdriver
from selenium.webdriver.edge.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
import threading
import time
import json
import os
 
class AutomationApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Salesforce Auto-Pilot v6.1")
        self.geometry("900x980")
        self.grid_columnconfigure(0, weight=1)
        self.driver = None
        self.is_running = False
        self.excel_path = ""
        self.steps = []
 
        # --- UI LAYOUT ---
        ctk.CTkLabel(self, text="Salesforce Automation Pro", font=("Arial", 24, "bold")).pack(pady=10)
 
        # 1. FILE & PROFILE CONTROLS
        self.top_frame = ctk.CTkFrame(self)
        self.top_frame.pack(pady=5, padx=20, fill="x")
        self.import_btn = ctk.CTkButton(self.top_frame, text="📁 Select Excel", command=self.browse_file, width=120)
        self.import_btn.grid(row=0, column=0, padx=10, pady=10)
        self.file_label = ctk.CTkLabel(self.top_frame, text="No Excel selected", text_color="gray")
        self.file_label.grid(row=0, column=1, padx=10)
 
        self.load_json_btn = ctk.CTkButton(self.top_frame, text="📂 Load JSON Steps", command=self.load_json_steps, fg_color="#5d6d7e")
        self.load_json_btn.grid(row=0, column=2, padx=10)
        self.save_json_btn = ctk.CTkButton(self.top_frame, text="💾 Save JSON Steps", command=self.save_json_steps, fg_color="#5d6d7e")
        self.save_json_btn.grid(row=0, column=3, padx=10)
 
        # 2. STEP BUILDER
        self.setup_frame = ctk.CTkFrame(self)
        self.setup_frame.pack(pady=5, padx=20, fill="x")
        self.setup_frame.grid_columnconfigure(2, weight=1)
 
        self.action_var = ctk.StringVar(value="Type (Send Keys)")
        self.action_menu = ctk.CTkOptionMenu(self.setup_frame, 
                                            values=["Type (Send Keys)", "Click Element", "Double Click Element", "Press Enter", "Clear Field"], 
                                            variable=self.action_var, width=160)
        self.action_menu.grid(row=0, column=0, padx=5, pady=10)
 
        self.col_picker = ctk.CTkOptionMenu(self.setup_frame, values=["Pick Column..."], width=140)
        self.col_picker.grid(row=0, column=1, padx=5)
 
        self.ele_entry = ctk.CTkEntry(self.setup_frame, placeholder_text="ID / Name / XPath")
        self.ele_entry.grid(row=0, column=2, padx=5, sticky="ew")
 
        self.add_btn = ctk.CTkButton(self.setup_frame, text="+ Add", command=self.add_step, fg_color="#1f538d", width=60)
        self.add_btn.grid(row=0, column=3, padx=5)
 
        # 3. RESTORED: SPEED & RESUME SETTINGS
        self.settings_frame = ctk.CTkFrame(self)
        self.settings_frame.pack(pady=5, padx=20, fill="x")
 
        ctk.CTkLabel(self.settings_frame, text="Delay (s):").grid(row=0, column=0, padx=10)
        self.speed_slider = ctk.CTkSlider(self.settings_frame, from_=0.1, to=10.0, width=200)
        self.speed_slider.set(1.5)
        self.speed_slider.grid(row=0, column=1, padx=10)
        ctk.CTkLabel(self.settings_frame, text="Start at Row:").grid(row=0, column=2, padx=10)
        self.row_entry = ctk.CTkEntry(self.settings_frame, width=60)
        self.row_entry.insert(0, "1")
        self.row_entry.grid(row=0, column=3, padx=10)
 
        # 4. SEQUENCE LIST WITH INLINE CONTROLS
        self.steps_frame_container = ctk.CTkFrame(self)
        self.steps_frame_container.pack(pady=10, padx=20, fill="both", expand=True)
        self.steps_frame_container.grid_columnconfigure(0, weight=1)
        self.steps_frame = ctk.CTkScrollableFrame(self.steps_frame_container, height=260)
        self.steps_frame.grid(row=0, column=0, sticky="nsew")

        self.erase_btn = ctk.CTkButton(self, text="🗑️ Remove Last Step", command=self.remove_last_step, fg_color="#a83232")
        self.erase_btn.pack(pady=5)
 
        # 5. EXECUTION & LOGS
        self.control_frame = ctk.CTkFrame(self)
        self.control_frame.pack(pady=10, fill="x", padx=20)
        self.control_frame.grid_columnconfigure((0,1,2), weight=1)
 
        self.launch_btn = ctk.CTkButton(self.control_frame, text="1. Open Browser", command=self.launch_browser, height=40)
        self.launch_btn.grid(row=0, column=0, padx=10, pady=10, sticky="ew")
 
        self.run_btn = ctk.CTkButton(self.control_frame, text="2. Start", command=self.start_automation_thread, fg_color="green", state="disabled", height=40)
        self.run_btn.grid(row=0, column=1, padx=10, pady=10, sticky="ew")
 
        self.stop_btn = ctk.CTkButton(self.control_frame, text="🛑 STOP", command=self.stop_automation, fg_color="red", state="disabled", height=40)
        self.stop_btn.grid(row=0, column=2, padx=10, pady=10, sticky="ew")
 
        self.status_log = ctk.CTkTextbox(self, height=150, fg_color="#1e1e1e", text_color="#00FF00")
        self.status_log.pack(pady=10, padx=20, fill="x")
 
    # --- LOGIC ---
    def save_json_steps(self):
        if not self.steps: return
        file_path = filedialog.asksaveasfilename(defaultextension=".json", filetypes=[("JSON files", "*.json")])
        if file_path:
            with open(file_path, "w") as f: json.dump(self.steps, f)
            self.log(f"✅ Steps saved to {os.path.basename(file_path)}")
 
    def load_json_steps(self):
        file_path = filedialog.askopenfilename(filetypes=[("JSON files", "*.json")])
        if file_path:
            with open(file_path, "r") as f: self.steps = json.load(f)
            self.refresh_steps_display()
            self.log(f"📂 Loaded {len(self.steps)} steps from JSON.")
 
    def browse_file(self):
        path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xls")])
        if path:
            self.excel_path = path
            self.file_label.configure(text=os.path.basename(path), text_color="white")
            df = pd.read_excel(path, nrows=1)
            self.col_picker.configure(values=df.columns.tolist())
            self.col_picker.set(df.columns.tolist()[0])
 
    def add_step(self):
        step = {"action": self.action_var.get(), "column": self.col_picker.get(), "element": self.ele_entry.get()}
        self.steps.append(step)
        self.refresh_steps_display()
        self.ele_entry.delete(0, 'end')
 
    def refresh_steps_display(self):
        for child in self.steps_frame.winfo_children():
            child.destroy()
        for i, s in enumerate(self.steps):
            row = ctk.CTkFrame(self.steps_frame)
            row.grid(row=i, column=0, sticky="ew", pady=3, padx=3)
            row.grid_columnconfigure(1, weight=1)
            label_text = f"[{i+1}] {s['action']} | Target: {s['element']}"
            ctk.CTkLabel(row, text=label_text, anchor="w").grid(row=0, column=1, sticky="w", padx=(6,6))
            btn_frame = ctk.CTkFrame(row, fg_color="transparent")
            btn_frame.grid(row=0, column=2, sticky="e", padx=(6,0))
            ctk.CTkButton(btn_frame, text="⬆", width=36, command=lambda idx=i: self.move_step_up_idx(idx)).grid(row=0, column=0, padx=2)
            ctk.CTkButton(btn_frame, text="⬇", width=36, command=lambda idx=i: self.move_step_down_idx(idx)).grid(row=0, column=1, padx=2)
            ctk.CTkButton(btn_frame, text="⏫", width=36, command=lambda idx=i: self.move_step_top_idx(idx)).grid(row=0, column=2, padx=2)
            ctk.CTkButton(btn_frame, text="⏬", width=36, command=lambda idx=i: self.move_step_bottom_idx(idx)).grid(row=0, column=3, padx=2)
            ctk.CTkButton(btn_frame, text="✖", width=36, fg_color="#a83232", command=lambda idx=i: self.remove_step_idx(idx)).grid(row=0, column=4, padx=2)
 
    def remove_last_step(self):
        if self.steps:
            self.steps.pop()
            self.refresh_steps_display()

    def move_step_up_idx(self, idx):
        if idx <= 0: return
        self.steps[idx - 1], self.steps[idx] = self.steps[idx], self.steps[idx - 1]
        self.refresh_steps_display()

    def move_step_down_idx(self, idx):
        if idx >= len(self.steps) - 1: return
        self.steps[idx + 1], self.steps[idx] = self.steps[idx], self.steps[idx + 1]
        self.refresh_steps_display()

    def move_step_top_idx(self, idx):
        if idx <= 0: return
        step = self.steps.pop(idx)
        self.steps.insert(0, step)
        self.refresh_steps_display()

    def move_step_bottom_idx(self, idx):
        if idx >= len(self.steps) - 1: return
        step = self.steps.pop(idx)
        self.steps.append(step)
        self.refresh_steps_display()

    def remove_step_idx(self, idx):
        if idx < 0 or idx >= len(self.steps): return
        self.steps.pop(idx)
        self.refresh_steps_display()
 
    def launch_browser(self):
        options = Options()
        options.add_experimental_option("detach", True)
        self.driver = webdriver.Edge(options=options)
        self.driver.get("https://mt-ap1.my.salesforce.com/")
        self.run_btn.configure(state="normal")
        self.log("🌐 Browser Ready.")
 
    def stop_automation(self):
        self.is_running = False
 
    def start_automation_thread(self):
        threading.Thread(target=self.execute_sequence, daemon=True).start()
 
    def execute_sequence(self):
        self.is_running = True
        self.run_btn.configure(state="disabled")
        self.stop_btn.configure(state="normal")
        try:
            if not self.excel_path or not os.path.exists(self.excel_path):
                messagebox.showerror("Missing Excel", "Please select a valid Excel file before starting.")
                self.log("⚠️ No Excel file selected.")
                return
            start_row = int(self.row_entry.get()) - 1
            df = pd.read_excel(self.excel_path)
            for index in range(start_row, len(df)):
                if not self.is_running: break
                row = df.iloc[index]
                self.log(f"▶️ Row {index + 1}")
                self.row_entry.delete(0, 'end')
                self.row_entry.insert(0, str(index + 1))
                for step in self.steps:
                    if not self.is_running: break
                    try:
                        target = step['element']
                        if target.startswith("/") or target.startswith("("):
                            el = self.driver.find_element(By.XPATH, target)
                        else:
                            try: el = self.driver.find_element(By.ID, target)
                            except: el = self.driver.find_element(By.NAME, target)
 
                        if step['action'] == "Type (Send Keys)":
                            val = row[step['column']]
                            clean_val = str(int(val)) if isinstance(val, float) and val.is_integer() else str(val)
                            el.clear()
                            el.send_keys(clean_val)
                        elif step['action'] == "Click Element":
                            self.driver.execute_script("arguments[0].click();", el)
                        elif step['action'] == "Double Click Element":
                            self.driver.execute_script("var evt = new MouseEvent('dblclick', {bubbles:true}); arguments[0].dispatchEvent(evt);", el)
                        elif step['action'] == "Press Enter":
                            el.send_keys(Keys.ENTER)
                        time.sleep(self.speed_slider.get())
                    except Exception as e:
                        self.log(f"⚠️ Error: {str(e)[:30]}")
        finally:
            self.is_running = False
            self.run_btn.configure(state="normal")
            self.stop_btn.configure(state="disabled")
 
    def log(self, msg):
        self.status_log.insert("end", f"[{time.strftime('%H:%M')}] {msg}\n")
        self.status_log.see("end")
 
if __name__ == "__main__":
    app = AutomationApp()
    app.mainloop()