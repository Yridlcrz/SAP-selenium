import customtkinter as ctk
from tkinter import filedialog, messagebox
import pandas as pd
from selenium import webdriver
from selenium.webdriver.edge.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
import threading
import time
import json
import os
from datetime import datetime

class StepWidget(ctk.CTkFrame):
    """Custom widget for a single step with Move and Delete controls."""
    def __init__(self, master, index, step_data, delete_callback, move_callback):
        super().__init__(master, fg_color="#2b2b2b", border_width=1, border_color="#444")
        self.index = index
        
        lbl_text = f"[{index+1}] {step_data['action']}\n🎯 {step_data['element'][:50]}"
        if step_data.get('delay', 0) > 0:
            lbl_text += f" | ⏳ {step_data['delay']}s"
            
        self.label = ctk.CTkLabel(self, text=lbl_text, justify="left", font=("Arial", 11))
        self.label.pack(side="left", padx=10, fill="x", expand=True, pady=5)

        btn_frame = ctk.CTkFrame(self, fg_color="transparent")
        btn_frame.pack(side="right", padx=5)

        ctk.CTkButton(btn_frame, text="▲", width=28, height=28, command=lambda: move_callback(index, -1)).pack(side="left", padx=2)
        ctk.CTkButton(btn_frame, text="▼", width=28, height=28, command=lambda: move_callback(index, 1)).pack(side="left", padx=2)
        ctk.CTkButton(btn_frame, text="✕", width=28, height=28, fg_color="#a83232", command=lambda: delete_callback(index)).pack(side="left", padx=2)

class AutomationApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Salesforce Auto-Pilot v8.4")
        self.geometry("1150x950")
        
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(3, weight=1)

        self.driver = None
        self.is_running = False
        self.is_inspecting = False
        self.excel_path = ""
        self.steps = []
        self.history = []
        self.report_data = []

        # --- UI LAYOUT ---
        self.header_lbl = ctk.CTkLabel(self, text="Salesforce Automation Ultimate v8.4", font=("Arial", 24, "bold"))
        self.header_lbl.grid(row=0, column=0, pady=(15, 5), sticky="ew")

        # 1. URL & FILE CONTROLS
        self.top_frame = ctk.CTkFrame(self)
        self.top_frame.grid(row=1, column=0, padx=20, pady=5, sticky="ew")
        self.top_frame.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(self.top_frame, text="Site URL:").grid(row=0, column=0, padx=10, pady=10)
        self.url_entry = ctk.CTkEntry(self.top_frame)
        self.url_entry.insert(0, "https://mt-ap1.my.salesforce.com/")
        self.url_entry.grid(row=0, column=1, padx=5, pady=10, sticky="ew")

        ctk.CTkButton(self.top_frame, text="📁 Excel", command=self.browse_file, width=90).grid(row=0, column=2, padx=5)
        ctk.CTkButton(self.top_frame, text="💾 Save JSON", command=self.save_json_steps, fg_color="#5d6d7e", width=90).grid(row=0, column=3, padx=5)
        ctk.CTkButton(self.top_frame, text="📂 Load JSON", command=self.load_json_steps, fg_color="#5d6d7e", width=90).grid(row=0, column=4, padx=5)

        # 2. STEP BUILDER
        self.setup_frame = ctk.CTkFrame(self)
        self.setup_frame.grid(row=2, column=0, padx=20, pady=5, sticky="ew")
        self.setup_frame.grid_columnconfigure(2, weight=1) 

        self.action_var = ctk.StringVar(value="Type (Send Keys)")
        # --- ADDED 'Type (Backspace)' TO THE LIST BELOW ---
        self.action_menu = ctk.CTkOptionMenu(self.setup_frame,
                                             values=["Type (Send Keys)", "Type (Backspace)", "Type & Select", "Click Element", "Double Click Element", "Smart Click (Column)", "Press Enter", "Wait (Custom)", "Switch to Frame", "Switch to Default Content"],
                                             variable=self.action_var, width=170)
        self.action_menu.grid(row=0, column=0, padx=5, pady=10)

        self.col_picker = ctk.CTkOptionMenu(self.setup_frame, values=["Pick Column..."], width=130)
        self.col_picker.grid(row=0, column=1, padx=5)

        self.ele_entry = ctk.CTkComboBox(self.setup_frame, values=["(No History)"], height=30)
        self.ele_entry.set("")
        self.ele_entry.grid(row=0, column=2, padx=5, sticky="ew")

        self.clear_ele_btn = ctk.CTkButton(self.setup_frame, text="🗑️", width=40, fg_color="#a83232", command=self.clear_element_entry)
        self.clear_ele_btn.grid(row=0, column=3, padx=2)

        self.add_btn = ctk.CTkButton(self.setup_frame, text="+ Add Step", command=self.add_step, fg_color="#1f538d", width=80)
        self.add_btn.grid(row=0, column=4, padx=5)

        ctk.CTkLabel(self.setup_frame, text="Step Delay:").grid(row=1, column=0, padx=5, pady=5, sticky="e")
        self.step_delay_slider = ctk.CTkSlider(self.setup_frame, from_=0, to=10, number_of_steps=20, width=150, command=self.update_step_delay_label)
        self.step_delay_slider.set(0)
        self.step_delay_slider.grid(row=1, column=1, padx=5, sticky="w")
        self.step_delay_lbl = ctk.CTkLabel(self.setup_frame, text="Default", text_color="gray")
        self.step_delay_lbl.grid(row=1, column=2, sticky="w", padx=5)

        # 3. SEQUENCE LIST
        self.list_frame = ctk.CTkFrame(self, fg_color="transparent")
        self.list_frame.grid(row=3, column=0, padx=20, pady=5, sticky="nsew")
        
        self.record_btn = ctk.CTkButton(self.list_frame, text="🎯 Record/Inspect", command=self.toggle_inspector, fg_color="#cc7a00")
        self.record_btn.pack(side="top", anchor="e", pady=(0, 5))

        self.step_scroll = ctk.CTkScrollableFrame(self.list_frame, label_text="Automation Steps")
        self.step_scroll.pack(fill="both", expand=True)

        # 4. SETTINGS
        self.settings_frame = ctk.CTkFrame(self)
        self.settings_frame.grid(row=4, column=0, padx=20, pady=5, sticky="ew")
        self.settings_frame.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(self.settings_frame, text="Speed:").grid(row=0, column=0, padx=10)
        self.global_speed_slider = ctk.CTkSlider(self.settings_frame, from_=0.1, to=5.0, command=self.update_global_label)
        self.global_speed_slider.set(1.5)
        self.global_speed_slider.grid(row=0, column=1, padx=5, sticky="ew")
        self.global_val_label = ctk.CTkLabel(self.settings_frame, text="1.5s", text_color="#3a7ebf", font=("Arial", 14, "bold"))
        self.global_val_label.grid(row=0, column=2, padx=10)
        
        self.visual_debug_var = ctk.BooleanVar(value=True)
        self.debug_switch = ctk.CTkSwitch(self.settings_frame, text="👁️ Visual Debug", variable=self.visual_debug_var)
        self.debug_switch.grid(row=0, column=3, padx=20)

        ctk.CTkLabel(self.settings_frame, text="Start Row:").grid(row=0, column=4, padx=5)
        self.row_entry = ctk.CTkEntry(self.settings_frame, width=50)
        self.row_entry.insert(0, "1")
        self.row_entry.grid(row=0, column=5, padx=5)

        # 5. CONTROLS
        self.control_frame = ctk.CTkFrame(self)
        self.control_frame.grid(row=5, column=0, padx=20, pady=10, sticky="ew")
        self.control_frame.grid_columnconfigure((0,1,2,3), weight=1)

        self.launch_btn = ctk.CTkButton(self.control_frame, text="1. Open Browser", command=self.launch_browser, height=40)
        self.launch_btn.grid(row=0, column=0, padx=5, pady=10, sticky="ew")
        
        self.run_btn = ctk.CTkButton(self.control_frame, text="2. Start", command=self.start_automation_thread, fg_color="green", state="disabled", height=40)
        self.run_btn.grid(row=0, column=1, padx=5, pady=10, sticky="ew")
        
        self.stop_btn = ctk.CTkButton(self.control_frame, text="🛑 STOP", command=self.stop_automation, fg_color="red", state="disabled", height=40)
        self.stop_btn.grid(row=0, column=2, padx=5, pady=10, sticky="ew")

        self.export_btn = ctk.CTkButton(self.control_frame, text="📊 Export Report", command=self.export_report, fg_color="#555", height=40)
        self.export_btn.grid(row=0, column=3, padx=5, pady=10, sticky="ew")

        self.status_log = ctk.CTkTextbox(self, height=100, fg_color="#1e1e1e", text_color="#00FF00")
        self.status_log.grid(row=6, column=0, padx=20, pady=(0, 20), sticky="ew")

    # --- HELPERS ---
    def get_safe_xpath_string(self, text):
        if "'" in text and '"' in text:
            parts = text.split("'")
            return "concat('" + "', \"'\", '".join(parts) + "')"
        return f'"{text}"'

    def add_step(self):
        d = self.step_delay_slider.get()
        step = {"action": self.action_var.get(), "column": self.col_picker.get(), "element": self.ele_entry.get(), "delay": round(d,1)}
        self.steps.append(step); self.add_to_history(step['element']); self.refresh_step_list()

    def clear_element_entry(self):
        current_val = self.ele_entry.get()
        if current_val in self.history:
            self.history.remove(current_val)
            self.ele_entry.configure(values=self.history)
        self.ele_entry.set("")

    def delete_step(self, i): self.steps.pop(i); self.refresh_step_list()
    def move_step(self, i, d):
        n = i + d
        if 0 <= n < len(self.steps): self.steps[i], self.steps[n] = self.steps[n], self.steps[i]; self.refresh_step_list()

    def refresh_step_list(self):
        for w in self.step_scroll.winfo_children(): w.destroy()
        for i, s in enumerate(self.steps): StepWidget(self.step_scroll, i, s, self.delete_step, self.move_step).pack(fill="x", pady=2, padx=5)

    def toggle_inspector(self):
        if not self.driver: return messagebox.showwarning("Error", "Open Browser first!")
        if not self.is_inspecting: self.start_inspector()
        else: self.stop_inspecting()

    def start_inspector(self):
        self.is_inspecting = True
        self.record_btn.configure(text="🛑 Stop Inspecting", fg_color="#a83232")
        js = """
        document.body.style.cursor = 'crosshair'; window.xpathCaptureActive = true;
        function getXPath(el) { if (el.id !== '') return '//*[@id="' + el.id + '"]'; if (el === document.body) return '/html/body';
            var ix = 0; var sibs = el.parentNode.childNodes;
            for (var i=0; i<sibs.length; i++) { var s = sibs[i]; if (s === el) return getXPath(el.parentNode) + '/' + el.tagName.toLowerCase() + '[' + (ix + 1) + ']';
                if (s.nodeType === 1 && s.tagName === el.tagName) ix++; } }
        document.onclick = function(e) { if(!window.xpathCaptureActive) return true; e.preventDefault(); e.stopPropagation();
            var path = getXPath(e.target); var inp = document.createElement("input");
            inp.setAttribute("id", "captured_xpath_transfer"); inp.setAttribute("value", path); document.body.appendChild(inp); return false; };"""
        self.driver.execute_script(js)
        threading.Thread(target=self.wait_for_capture, daemon=True).start()

    def stop_inspecting(self):
        self.is_inspecting = False
        self.record_btn.configure(text="🎯 Record/Inspect", fg_color="#cc7a00")
        try: self.driver.execute_script("window.xpathCaptureActive = false; document.body.style.cursor = 'default'; document.onclick = null;")
        except: pass

    def wait_for_capture(self):
        while self.is_inspecting:
            try:
                el = self.driver.find_element(By.ID, "captured_xpath_transfer")
                path = el.get_attribute("value"); self.driver.execute_script("arguments[0].remove();", el)
                self.ele_entry.set(path); self.add_to_history(path)
                self.log(f"🎯 Captured: {path}"); self.stop_inspecting(); break
            except: time.sleep(0.3)

    def update_step_delay_label(self, val): self.step_delay_lbl.configure(text="Default" if float(val)==0 else f"Wait: {float(val):.1f}s")
    def update_global_label(self, val): self.global_val_label.configure(text=f"{float(val):.1f}s")
    def add_to_history(self, path):
        if path and path not in self.history: self.history.insert(0, path); self.ele_entry.configure(values=self.history[:10])
    
    def browse_file(self):
        path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xls")])
        if path:
            self.excel_path = path; df = pd.read_excel(path, nrows=1)
            self.col_picker.configure(values=df.columns.tolist()); self.col_picker.set(df.columns.tolist()[0])

    def launch_browser(self):
        o = Options(); o.add_experimental_option("detach", True)
        self.driver = webdriver.Edge(options=o); self.driver.get(self.url_entry.get())
        self.run_btn.configure(state="normal"); self.log("🌐 Connected.")

    def stop_automation(self): self.is_running = False; self.log("🛑 Stopping...")
    def start_automation_thread(self): threading.Thread(target=self.execute_sequence, daemon=True).start()

    def save_json_steps(self):
        p = filedialog.asksaveasfilename(defaultextension=".json")
        if p: json.dump(self.steps, open(p, "w"))
    def load_json_steps(self):
        p = filedialog.askopenfilename(filetypes=[("JSON files", "*.json")])
        if p: self.steps = json.load(open(p, "r")); self.refresh_step_list()

    def export_report(self):
        if not self.report_data: return messagebox.showinfo("Info", "No data to export yet.")
        p = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")])
        if p: pd.DataFrame(self.report_data).to_excel(p, index=False)

    def execute_sequence(self):
        self.is_running = True; self.report_data = []
        self.run_btn.configure(state="disabled"); self.stop_btn.configure(state="normal")
        try:
            df = pd.read_excel(self.excel_path)
            start = int(self.row_entry.get()) - 1
            for index in range(start, len(df)):
                if not self.is_running: break
                row = df.iloc[index]; self.log(f"▶️ Row {index + 1}")
                self.row_entry.delete(0, 'end'); self.row_entry.insert(0, str(index + 1))
                
                try:
                    for step in self.steps:
                        if not self.is_running: break
                        delay = step['delay'] if step['delay'] > 0 else self.global_speed_slider.get()
                        
                        if step['action'] == "Switch to Frame":
                            t = step['element']; self.driver.switch_to.frame(int(t) if t.isdigit() else t); continue
                        elif step['action'] == "Switch to Default Content": self.driver.switch_to.default_content(); continue
                        elif step['action'] == "Wait (Custom)": self.smart_sleep(float(step['element'])); continue
                        
                        target = step['element']
                        if step['action'] == "Smart Click (Column)":
                            val = str(row[step['column']]).strip()
                            safe_val = self.get_safe_xpath_string(val)
                            xpath = f"//a[contains(normalize-space(.), {safe_val})]"
                            el = self.driver.find_element(By.XPATH, xpath)
                        else:
                            if target.startswith("/") or target.startswith("("): el = self.driver.find_element(By.XPATH, target)
                            else:
                                try: el = self.driver.find_element(By.ID, target)
                                except: el = self.driver.find_element(By.NAME, target)

                        # VISUAL DEBUG
                        if self.visual_debug_var.get():
                            self.driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", el)
                            self.driver.execute_script("arguments[0].style.outline = '3px solid #FF00FF';", el)
                            time.sleep(0.3); self.driver.execute_script("arguments[0].style.outline = 'none';", el)

                        if "Click" in step['action'] or step['action'] == "Smart Click (Column)":
                            self.driver.execute_script("arguments[0].click();", el)
                        
                        # --- NEW BACKSPACE LOGIC ---
                        elif step['action'] == "Type (Backspace)":
                            count = 1
                            # If a valid column is picked, try to use the number in that column
                            if step['column'] and step['column'] != "Pick Column...":
                                try:
                                    val = row[step['column']]
                                    count = int(float(str(val).strip()))
                                except:
                                    count = 1
                            # Send the backspace key 'count' times
                            for _ in range(count):
                                el.send_keys(Keys.BACK_SPACE)
                                time.sleep(0.05) 
                        # ---------------------------

                        elif step['action'] in ["Type (Send Keys)", "Type & Select"]:
                            val = str(row[step['column']]).strip()
                            if step['action'] == "Type & Select" or el.tag_name == "select":
                                search_val = val.split("'")[0] if "'" in val else val
                                self.driver.execute_script("var s=arguments[0]; var v=arguments[1].toLowerCase(); for(var i=0;i<s.options.length;i++){if(s.options[i].text.toLowerCase().includes(v)){s.selectedIndex=i;s.dispatchEvent(new Event('change'));break;}}", el, search_val)
                            else:
                                el.clear(); el.send_keys(val)
                        elif step['action'] == "Press Enter": el.send_keys(Keys.ENTER)
                        
                        self.smart_sleep(delay)
                    
                    self.report_data.append({"Row Index": index + 1, "Status": "Success", "Timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S")})
                except Exception as e:
                    self.log(f"⚠️ Row {index+1} Err: {str(e)[:40]}")
                    self.report_data.append({"Row Index": index + 1, "Status": "Failed", "Error": str(e), "Timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S")})

        finally:
            self.is_running = False
            self.run_btn.configure(state="normal"); self.stop_btn.configure(state="disabled")

    def smart_sleep(self, seconds):
        for _ in range(int(seconds * 10)):
            if not self.is_running: break
            time.sleep(0.1)

    def log(self, msg):
        self.status_log.insert("end", f"[{time.strftime('%H:%M')}] {msg}\n"); self.status_log.see("end")

if __name__ == "__main__":
    app = AutomationApp()
    app.mainloop()