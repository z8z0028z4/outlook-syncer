import win32com.client
import os
import re
import json
import time
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
from tkinter import ttk
from datetime import datetime
import pythoncom
import pystray
from PIL import Image, ImageDraw

# --- Constants ---
CONFIG_FILE = "config.json"
DEFAULT_CONFIG = {
    "obsidian_path": "",
    "pst_path": "",
    "mode": "daily",  # 'daily' or 'realtime'
    "schedule_time": "09:00",
    "mirror_local_path": "",
    "mirror_account_email": ""
}
BACKUP_FOLDER_NAME = "我的 Outlook 資料檔(1)"

# --- Helper ---
def create_icon(width=64, height=64, color1="blue", color2="lightblue"):
    # Try to load from file first
    icon_path = "icon.png"
    if os.path.exists(icon_path):
        try:
            return Image.open(icon_path)
        except Exception as e:
            print(f"Error loading icon: {e}")

    image = Image.new("RGB", (width, height), color1)
    dc = ImageDraw.Draw(image)
    dc.rectangle(
        (width // 4, height // 4, width * 3 // 4, height * 3 // 4),
        fill=color2
    )
    return image

def clean_filename(text):
    if not text:
        return "No_Subject"
    # Truncate to reasonable length (e.g. 100 chars) to avoid filesystem limits
    clean = re.sub(r'[\\/*?:"<>|]', "", text).strip()
    if len(clean) > 100:
        clean = clean[:100] + "..."
    return clean

# --- Core Logic: Simple Monitor ---

class OutlookMonitorCore:
    def __init__(self, log_callback=None):
        self.log_callback = log_callback
        self.stop_event = threading.Event()
        self.outlook_app = None
        self.target_folder = None
        self.monitoring_thread = None

    def log(self, message):
        timestamp = datetime.now().strftime("%H:%M:%S")
        msg = f"[{timestamp}] {message}"
        print(msg)
        if self.log_callback:
            self.log_callback(msg)

    def load_config(self):
        if os.path.exists(CONFIG_FILE):
            try:
                with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                    return json.load(f)
            except:
                pass
        return DEFAULT_CONFIG.copy()

    def save_config(self, config):
        try:
            with open(CONFIG_FILE, "w", encoding="utf-8") as f:
                json.dump(config, f, indent=4, ensure_ascii=False)
        except Exception as e:
            self.log(f"Error saving config: {e}")

    def connect_outlook(self, pst_path=None):
        try:
            # Initialize COM for this thread if needed
            pythoncom.CoInitialize()
            self.outlook_app = win32com.client.Dispatch("Outlook.Application")
            namespace = self.outlook_app.GetNamespace("MAPI")
            
            target_store = None
            if pst_path:
                self.log(f"Looking for PST: {pst_path}")
                # Try to find existing store
                for store in namespace.Stores:
                    try:
                        if store.FilePath and os.path.normpath(store.FilePath) == os.path.normpath(pst_path):
                            target_store = store
                            break
                    except: continue
                
                # Mount if not found
                if not target_store and os.path.exists(pst_path):
                    try:
                        namespace.AddStore(pst_path)
                        for store in namespace.Stores:
                            if store.FilePath and os.path.normpath(store.FilePath) == os.path.normpath(pst_path):
                                target_store = store
                                break
                    except Exception as e:
                        self.log(f"Error adding PST: {e}")
                        return None
            
            if target_store:
                return target_store.GetRootFolder()
            
            # Fallback search by name
            self.log(f"Searching by name: {BACKUP_FOLDER_NAME}")
            for store in namespace.Stores:
                try:
                    root = store.GetRootFolder()
                    if store.DisplayName == BACKUP_FOLDER_NAME: return root
                    for f in root.Folders:
                        if f.Name == BACKUP_FOLDER_NAME: return f
                except: continue
            
            return None
            
        except Exception as e:
            self.log(f"Outlook Error: {e}")
            return None

    def export_email(self, message, output_path):
        try:
            if not getattr(message, "ReceivedTime", None): return False
            
            received_time = message.ReceivedTime.strftime("%Y-%m-%d_%H%M")
            subject = clean_filename(message.Subject)
            sender = getattr(message, "SenderName", "Unknown")
            
            file_name = f"{received_time}_{subject}.md"
            full_path = os.path.join(output_path, file_name)
            
            if os.path.exists(full_path):
                return False
                
            body = getattr(message, "Body", "")
            
            # --- Attachment Handling ---
            attachments_content = ""
            if message.Attachments.Count > 0:
                attach_dir = os.path.join(output_path, "attachments")
                if not os.path.exists(attach_dir):
                    os.makedirs(attach_dir)
                
                attachments_list = []
                for i in range(1, message.Attachments.Count + 1):
                    try:
                        attachment = message.Attachments.Item(i)
                        filename = clean_filename(attachment.FileName)
                        
                        # Collision handling
                        save_path = os.path.join(attach_dir, filename)
                        base, ext = os.path.splitext(filename)
                        counter = 1
                        while os.path.exists(save_path):
                            filename = f"{base}_{counter}{ext}"
                            save_path = os.path.join(attach_dir, filename)
                            counter += 1
                        
                        attachment.SaveAsFile(save_path)
                        # Use relative path for Obsidian link
                        attachments_list.append(f"- [{filename}](attachments/{filename})")
                    except Exception as e:
                        self.log(f"Error saving attachment: {e}")
                
                if attachments_list:
                    attachments_content = "\n\n## Attachments\n" + "\n".join(attachments_list)

            content = f"---\ntitle: {message.Subject}\nfrom: {sender}\ndate: {message.ReceivedTime}\n---\n\n{body}{attachments_content}"
            
            if not os.path.exists(output_path):
                os.makedirs(output_path)
                
            with open(full_path, "w", encoding="utf-8") as f:
                f.write(content)
            
            self.log(f"Exported: {file_name}")
            return True
        except Exception as e:
            self.log(f"Failed to export item: {e}")
            return False

    def scan_all(self, folder, output_path):
        self.log(f"Scanning folder: {folder.Name}")
        items = folder.Items
        items.Sort("[ReceivedTime]", True)
        count = 0
        for item in items:
            if self.stop_event.is_set(): break
            if self.export_email(item, output_path):
                count += 1
        return count

    def run_daily_scheduler(self, config):
        output_path = config["obsidian_path"]
        pst_path = config["pst_path"]
        target_time = config["schedule_time"]
        
        self.log(f"Scheduler started. Will run daily at {target_time}")
        
        while not self.stop_event.is_set():
            now = datetime.now().strftime("%H:%M")
            if now == target_time:
                self.log("Scheduled time reached. Starting scan...")
                folder = self.connect_outlook(pst_path)
                if folder:
                    new_count = self.scan_all(folder, output_path)
                    self.log(f"Scan complete. {new_count} new files.")
                # Wait a minute to avoid double trigger
                for _ in range(60):
                    if self.stop_event.is_set(): break
                    time.sleep(1)
            else:
                time.sleep(10) # Check every 10 seconds

    def run_realtime_monitor(self, config):
        output_path = config["obsidian_path"]
        pst_path = config["pst_path"]
        
        self.log("Initializing Real-time Monitor...")
        folder = self.connect_outlook(pst_path)
        
        if not folder:
            self.log("Could not find target folder. Stopping.")
            return

        # Perform initial scan
        self.log("Performing initial scan...")
        self.scan_all(folder, output_path)
        self.log("Initial scan done. Listening for new emails...")

        # Setup Event Handler
        class Handler:
            def OnItemAdd(self, item):
                # 'self.core' is injected after instantiation by DispatchWithEvents
                if hasattr(self, 'core'):
                     self.core.log("New item event received!")
                     self.core.export_email(item, output_path)

        items = folder.Items
        # DispatchWithEvents instantiates Handler without arguments
        events = win32com.client.DispatchWithEvents(items, Handler)
        # Inject core dependency manually
        events.core = self 
        
        # Message loop for COM events
        while not self.stop_event.is_set():
            pythoncom.PumpWaitingMessages()
            time.sleep(0.1)

    def start_monitoring(self, config):
        self.stop_event.clear()
        mode = config["mode"]
        
        if mode == "daily":
            target = self.run_daily_scheduler
        else:
            target = self.run_realtime_monitor
            
        self.monitoring_thread = threading.Thread(target=target, args=(config,))
        self.monitoring_thread.daemon = True
        self.monitoring_thread.start()

    def stop_monitoring(self):
        if self.monitoring_thread and self.monitoring_thread.is_alive():
            self.log("Stopping monitor...")
            self.stop_event.set()
            self.log("Monitor stopped.")

# --- Core Logic: Dynamic Mirror ---

class MirrorCore:
    def __init__(self, log_callback=None):
        self.log_callback = log_callback
        self.stop_event = threading.Event()

    def log(self, message):
        timestamp = datetime.now().strftime("%H:%M:%S")
        msg = f"[Mirror] [{timestamp}] {message}"
        print(msg)
        if self.log_callback:
            self.log_callback(msg)

    def sync_once(self, config):
        local_root = config.get("mirror_local_path")
        account_email = config.get("mirror_account_email")

        if not local_root or not account_email:
            self.log("Error: Missing configuration (Local Path or Account Email).")
            return

        threading.Thread(target=self._run_sync, args=(local_root, account_email)).start()

    def start_auto_sync(self, config):
        self.stop_event.clear()
        local_root = config.get("mirror_local_path")
        account_email = config.get("mirror_account_email")

        if not local_root or not account_email:
            self.log("Error: Missing configuration.")
            return

        self.log("Auto-Sync started (Every 5 mins)")
        threading.Thread(target=self._run_auto_sync_loop, args=(local_root, account_email)).start()

    def stop_auto_sync(self):
        self.stop_event.set()
        self.log("Auto-Sync stopping...")

    def _run_auto_sync_loop(self, local_root, account_email):
        while not self.stop_event.is_set():
            self._run_sync(local_root, account_email)
            
            # Wait 5 minutes (300 seconds), checking stop_event frequently
            for _ in range(300):
                if self.stop_event.is_set(): break
                time.sleep(1)
        self.log("Auto-Sync stopped.")

    def _run_sync(self, local_root, account_email):
        try:
            pythoncom.CoInitialize()
            outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
            
            # Find Account Folder
            root_folder = None
            for folder in outlook.Folders:
                if folder.Name == account_email:
                    root_folder = folder
                    break
            
            if not root_folder:
                self.log(f"Account '{account_email}' not found.")
                return

            self.log(f"Syncing...")
            
            # Sync root folders (recursive)
            self.process_outlook_folder(root_folder, local_root)
            
            self.log("Sync completed.")
        except Exception as e:
            self.log(f"Sync Error: {e}")

    def process_outlook_folder(self, outlook_folder, local_parent_path):
        if self.stop_event.is_set(): return
        
        # Create local folder matching Outlook folder name
        # Sanitizing folder name
        safe_name = clean_filename(outlook_folder.Name)
        current_local_path = os.path.join(local_parent_path, safe_name)
        
        if not os.path.exists(current_local_path):
            os.makedirs(current_local_path)

        # 1. Map Remote Items (EntryID -> Item)
        remote_items = {}
        try:
            items = outlook_folder.Items
            for item in items:
                if self.stop_event.is_set(): return
                try:
                    remote_items[item.EntryID] = item
                except: pass # Skip items without EntryID
        except: pass

        # 2. Check Local Files (Clean up)
        for filename in os.listdir(current_local_path):
            if filename.endswith(".md"):
                entry_id = filename[:-3] # Remove .md
                if entry_id not in remote_items:
                    # Exists locally but not in remote -> Delete
                    try:
                        os.remove(os.path.join(current_local_path, filename))
                        self.log(f"Deleted (Synced): {safe_name}/{filename[:10]}...")
                    except Exception as e:
                        self.log(f"Error deleting {filename}: {e}")

        # 3. Import New/Updated Items
        for entry_id, item in remote_items.items():
            if self.stop_event.is_set(): return
            file_path = os.path.join(current_local_path, f"{entry_id}.md")
            if not os.path.exists(file_path):
                try:
                    # Write MD
                    subject = getattr(item, "Subject", "No Subject")
                    received = getattr(item, "ReceivedTime", "Unknown")
                    sender = getattr(item, "SenderName", "Unknown")
                    body = getattr(item, "Body", "")
                    
                    content = f"---\nsubject: {subject}\nfolder: {outlook_folder.Name}\nfrom: {sender}\nreceived: {received}\n---\n\n{body}"
                    
                    # --- Attachment Handling (Mirror) ---
                    attachments_content = ""
                    if item.Attachments.Count > 0:
                        attach_dir = os.path.join(current_local_path, "attachments")
                        if not os.path.exists(attach_dir):
                            os.makedirs(attach_dir)
                        
                        attachments_list = []
                        for i in range(1, item.Attachments.Count + 1):
                            try:
                                attachment = item.Attachments.Item(i)
                                filename = clean_filename(attachment.FileName)
                                
                                # Collision handling
                                save_path = os.path.join(attach_dir, filename)
                                base, ext = os.path.splitext(filename)
                                counter = 1
                                while os.path.exists(save_path):
                                    filename = f"{base}_{counter}{ext}"
                                    save_path = os.path.join(attach_dir, filename)
                                    counter += 1
                                
                                attachment.SaveAsFile(save_path)
                                attachments_list.append(f"- [{filename}](attachments/{filename})")
                            except Exception as e:
                                self.log(f"Error saving attachment: {e}")
                        
                        if attachments_list:
                            attachments_content = "\n\n## Attachments\n" + "\n".join(attachments_list)

                    with open(file_path, "w", encoding="utf-8") as f:
                        f.write(content + attachments_content)
                    self.log(f"Synced: {safe_name}/{subject[:20]}...")
                except Exception as e:
                    self.log(f"Error writing item: {e}")

        # 4. Recurse Subfolders
        for sub_folder in outlook_folder.Folders:
            if self.stop_event.is_set(): return
            self.process_outlook_folder(sub_folder, current_local_path)

# --- GUI ---

class App:
    def __init__(self, root):
        self.root = root
        self.root.title("Outlook Multi-Sync")
        self.root.geometry("700x550")
        
        self.monitor_core = OutlookMonitorCore(log_callback=self.update_monitor_log_threadsafe)
        self.mirror_core = MirrorCore(log_callback=self.update_mirror_log_threadsafe)
        
        self.config = self.monitor_core.load_config()
        self.monitor_running = False
        self.mirror_running = False
        self.tray_icon = None
        
        self.setup_ui()
        self.load_ui_from_config()
        
        # Override Close Event
        self.root.protocol("WM_DELETE_WINDOW", self.hide_window)

    def setup_ui(self):
        # Custom Style for Notebook
        style = ttk.Style()
        style.configure("TNotebook.Tab", padding=[10, 5], font=('Helvetica', 10))

        # Notebook (Tabs)
        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill="both", expand=True, padx=5, pady=5)
        
        # Tab 1: Simple Monitor
        self.tab_monitor = tk.Frame(self.notebook)
        self.notebook.add(self.tab_monitor, text="Simple Monitor")
        self.setup_monitor_tab(self.tab_monitor)
        
        # Tab 2: Dynamic Mirror
        self.tab_mirror = tk.Frame(self.notebook)
        self.notebook.add(self.tab_mirror, text="Dynamic Mirror")
        self.setup_mirror_tab(self.tab_mirror)

    def setup_monitor_tab(self, parent):
        # 1. Output Path
        frame_path = tk.LabelFrame(parent, text="Output Directory (Obsidian Inbox)", padx=10, pady=10)
        frame_path.pack(fill="x", padx=10, pady=5)
        
        self.entry_path = tk.Entry(frame_path)
        self.entry_path.pack(side="left", fill="x", expand=True)
        tk.Button(frame_path, text="Browse", command=self.browse_output).pack(side="right", padx=5)

        # 2. PST Path
        frame_pst = tk.LabelFrame(parent, text="PST File Path (Optional)", padx=10, pady=10)
        frame_pst.pack(fill="x", padx=10, pady=5)
        
        self.entry_pst = tk.Entry(frame_pst)
        self.entry_pst.pack(side="left", fill="x", expand=True)
        tk.Button(frame_pst, text="Browse", command=self.browse_pst).pack(side="right", padx=5)

        # 3. Mode
        frame_mode = tk.LabelFrame(parent, text="Trigger Mode", padx=10, pady=10)
        frame_mode.pack(fill="x", padx=10, pady=5)
        
        self.var_mode = tk.StringVar(value="daily")
        
        # Real-time Radio
        tk.Radiobutton(frame_mode, text="Real-time (On Receive)", variable=self.var_mode, value="realtime", command=self.toggle_time_input).pack(anchor="w")
        
        # Daily Radio
        frame_daily = tk.Frame(frame_mode)
        frame_daily.pack(anchor="w", fill="x")
        tk.Radiobutton(frame_daily, text="Daily Schedule", variable=self.var_mode, value="daily", command=self.toggle_time_input).pack(side="left")
        
        self.entry_time = tk.Entry(frame_daily, width=10)
        self.entry_time.pack(side="left", padx=10)
        tk.Label(frame_daily, text="(HH:MM, 24h format)").pack(side="left")

        # 4. Controls
        frame_ctrl = tk.Frame(parent, pady=10)
        frame_ctrl.pack(fill="x", padx=10)
        
        self.btn_toggle = tk.Button(frame_ctrl, text="Start Monitoring", bg="#dddddd", command=self.toggle_monitoring, height=2)
        self.btn_toggle.pack(fill="x")
        
        tk.Label(frame_ctrl, text="Tip: Close window to minimize to tray.", fg="gray").pack(pady=5)

        # 5. Logs
        self.text_log_monitor = scrolledtext.ScrolledText(parent, height=10, state="disabled")
        self.text_log_monitor.pack(fill="both", expand=True, padx=10, pady=5)

    def setup_mirror_tab(self, parent):
        tk.Label(parent, text="Dynamic Mirror Mode: Deep Sync Folders", font=("Helvetica", 10, "bold"), pady=10).pack()
        
        # 1. Local Mirror Root
        frame_mirror_path = tk.LabelFrame(parent, text="Local Mirror Root Path (Obsidian)", padx=10, pady=10)
        frame_mirror_path.pack(fill="x", padx=10, pady=5)
        
        self.entry_mirror_path = tk.Entry(frame_mirror_path)
        self.entry_mirror_path.pack(side="left", fill="x", expand=True)
        tk.Button(frame_mirror_path, text="Browse", command=self.browse_mirror_output).pack(side="right", padx=5)
        
        # 2. Account Name
        frame_acc = tk.LabelFrame(parent, text="Outlook Account Email (Root Folder Name)", padx=10, pady=10)
        frame_acc.pack(fill="x", padx=10, pady=5)
        self.entry_account = tk.Entry(frame_acc)
        self.entry_account.pack(fill="x")
        tk.Label(frame_acc, text="e.g., you@company.com", fg="gray", font=("System", 8)).pack(anchor="w")

        # 3. Controls
        frame_ctrl = tk.Frame(parent, pady=10)
        frame_ctrl.pack(fill="x", padx=10)
        
        tk.Button(frame_ctrl, text="Sync Now (Once)", command=self.run_mirror_sync_once).pack(fill="x", pady=2)
        self.btn_mirror_auto = tk.Button(frame_ctrl, text="Start Auto-Sync (Every 5 mins)", bg="#dddddd", command=self.toggle_mirror_auto, height=2)
        self.btn_mirror_auto.pack(fill="x", pady=5)

        # 4. Log
        self.text_log_mirror = scrolledtext.ScrolledText(parent, height=10, state="disabled")
        self.text_log_mirror.pack(fill="both", expand=True, padx=10, pady=5)

    def load_ui_from_config(self):
        # Monitor Tab
        self.entry_path.insert(0, self.config.get("obsidian_path", ""))
        self.entry_pst.insert(0, self.config.get("pst_path", ""))
        self.var_mode.set(self.config.get("mode", "daily"))
        self.entry_time.insert(0, self.config.get("schedule_time", "09:00"))
        
        # Mirror Tab
        self.entry_mirror_path.insert(0, self.config.get("mirror_local_path", ""))
        self.entry_account.insert(0, self.config.get("mirror_account_email", ""))
        
        self.toggle_time_input()

    def get_ui_config(self):
        return {
            "obsidian_path": self.entry_path.get(),
            "pst_path": self.entry_pst.get(),
            "mode": self.var_mode.get(),
            "schedule_time": self.entry_time.get(),
            "mirror_local_path": self.entry_mirror_path.get(),
            "mirror_account_email": self.entry_account.get()
        }

    # --- Actions ---

    def browse_output(self):
        path = filedialog.askdirectory()
        if path:
            self.entry_path.delete(0, tk.END)
            self.entry_path.insert(0, path)

    def browse_pst(self):
        path = filedialog.askopenfilename(filetypes=[("Outlook Data File", "*.pst")])
        if path:
            self.entry_pst.delete(0, tk.END)
            self.entry_pst.insert(0, path)

    def browse_mirror_output(self):
        path = filedialog.askdirectory()
        if path:
            self.entry_mirror_path.delete(0, tk.END)
            self.entry_mirror_path.insert(0, path)

    def toggle_time_input(self):
        if self.var_mode.get() == "daily":
            self.entry_time.config(state="normal")
        else:
            self.entry_time.config(state="disabled")

    def update_monitor_log_threadsafe(self, message):
        self.root.after(0, lambda: self.update_log(self.text_log_monitor, message))

    def update_mirror_log_threadsafe(self, message):
        self.root.after(0, lambda: self.update_log(self.text_log_mirror, message))

    def update_log(self, text_widget, message):
        text_widget.config(state="normal")
        text_widget.insert(tk.END, message + "\n")
        text_widget.see(tk.END)
        text_widget.config(state="disabled")

    def toggle_monitoring(self):
        if not self.monitor_running:
            # Start
            cfg = self.get_ui_config()
            if not cfg["obsidian_path"]:
                messagebox.showerror("Error", "Please select an Output Directory.")
                return
            
            self.config = cfg
            self.monitor_core.save_config(self.config)
            
            self.monitor_core.start_monitoring(self.config)
            self.monitor_running = True
            self.btn_toggle.config(text="Stop Monitoring", bg="#ffcccc")
            self.update_monitor_log_threadsafe("Monitoring started...")
        else:
            # Stop
            self.monitor_core.stop_monitoring()
            self.monitor_running = False
            self.btn_toggle.config(text="Start Monitoring", bg="#dddddd")
            self.update_monitor_log_threadsafe("Monitoring stopped.")

    def run_mirror_sync_once(self):
        cfg = self.get_ui_config()
        if not cfg["mirror_local_path"] or not cfg["mirror_account_email"]:
             messagebox.showerror("Error", "Please fill in Local Path and Account Email.")
             return
        
        self.config = cfg
        self.monitor_core.save_config(self.config) # Save common config
        self.mirror_core.sync_once(self.config)

    def toggle_mirror_auto(self):
        if not self.mirror_running:
            cfg = self.get_ui_config()
            if not cfg["mirror_local_path"] or not cfg["mirror_account_email"]:
                 messagebox.showerror("Error", "Please fill in Local Path and Account Email.")
                 return
            
            self.config = cfg
            self.monitor_core.save_config(self.config)

            self.mirror_core.start_auto_sync(self.config)
            self.mirror_running = True
            self.btn_mirror_auto.config(text="Stop Auto-Sync", bg="#ffcccc")
        else:
            self.mirror_core.stop_auto_sync()
            self.mirror_running = False
            self.btn_mirror_auto.config(text="Start Auto-Sync (Every 5 mins)", bg="#dddddd")

    # --- Tray Logic ---
    def hide_window(self):
        self.root.withdraw()
        if not self.tray_icon:
            image = create_icon()
            menu = pystray.Menu(
                pystray.MenuItem("Show", self.show_window),
                pystray.MenuItem("Quit", self.quit_app)
            )
            self.tray_icon = pystray.Icon("OutlookSync", image, "Outlook Sync", menu)
            threading.Thread(target=self.tray_icon.run, daemon=True).start()

    def show_window(self, icon=None, item=None):
        if self.tray_icon:
            self.tray_icon.stop()
            self.tray_icon = None
        self.root.after(0, self.root.deiconify)

    def quit_app(self, icon=None, item=None):
        if self.tray_icon:
            self.tray_icon.stop()
        if self.monitor_running:
            self.monitor_core.stop_monitoring()
        if self.mirror_running:
            self.mirror_core.stop_auto_sync()
        self.root.after(0, self.root.destroy)

if __name__ == "__main__":
    try:
        root = tk.Tk()
        app = App(root)
        root.mainloop()
    except Exception as e:
        print(f"Failed to start: {e}")


