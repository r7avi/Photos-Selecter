import os
import tkinter as tk
from tkinter import messagebox, ttk
from PIL import Image, ImageTk, ImageOps
import openpyxl
from openpyxl import Workbook
import shutil
import datetime
import json
import threading

# --- CONFIGURATION ---
EXCEL_FILENAME = "selected_photos.xlsx"
SESSION_FILENAME = "session.json"
SELECTED_FOLDER_NAME = "Selected_Photos_Output"
IMAGE_EXTENSIONS = ('.jpg', '.jpeg', '.JPG', '.JPEG', '.png', '.PNG')

class PhotoSelectorApp:
    def __init__(self, root, start_path):
        self.root = root
        self.root.title("Wedding Photo Selector")
        self.root.attributes('-fullscreen', True)
        self.root.configure(bg='black')

        self.start_path = start_path
        self.image_list = self.get_all_images(start_path)
        
        # State
        self.current_index = 0
        self.selected_images = set() # Set of full paths
        self.current_rotation = 0 # 0, 90, 180, 270
        
        # Load Session
        self.load_session()
        
        if not self.image_list:
            messagebox.showerror("Error", "No images found in this folder.")
            self.root.destroy()
            return

        # --- UI LAYOUT ---
        # Main Container
        self.main_frame = tk.Frame(root, bg='black')
        self.main_frame.pack(fill=tk.BOTH, expand=True)

        # Image Canvas
        self.canvas = tk.Canvas(self.main_frame, bg='black', highlightthickness=0)
        self.canvas.pack(fill=tk.BOTH, expand=True)
        
        # --- OVERLAYS ---
        
        # 1. STATUS BADGE (Top Left)
        # Modern semi-transparent look
        self.status_frame = tk.Frame(self.main_frame, bg="#333")
        self.status_frame.place(relx=0.02, rely=0.03, anchor="nw")
        
        self.count_label = tk.Label(self.status_frame, text="0 / 0", fg="#ccc", bg="#333", font=("Segoe UI", 12))
        self.count_label.pack(side=tk.LEFT, padx=(15, 5), pady=8)
        
        tk.Frame(self.status_frame, bg="#555", width=1, height=20).pack(side=tk.LEFT, padx=5) # Divider
        
        self.select_count_label = tk.Label(self.status_frame, text="Selected: 0", fg="#4CAF50", bg="#333", font=("Segoe UI", 12, "bold"))
        self.select_count_label.pack(side=tk.LEFT, padx=(5, 15), pady=8)

        # 2. INFO BUTTON (Bottom Left)
        self.info_btn = tk.Button(self.main_frame, text="i", font=("Times New Roman", 14, "bold", "italic"), 
                                  bg="#FFC107", fg="#000", bd=0, activebackground="#FFD54F",
                                  command=self.toggle_help, cursor="hand2")
        self.info_btn.place(relx=0.02, rely=0.96, anchor="sw", width=40, height=40)
        
        # 3. HELP POPUP (Hidden by default)
        self.help_popup = tk.Frame(self.main_frame, bg="#222", padx=15, pady=15)
        help_lines = [
            ("→ / ←", "Next / Previous Image"),
            ("Space", "Select / Deselect"),
            ("R", "Rotate 90°"),
            ("Esc", "Open Menu"),
        ]
        for key, desc in help_lines:
            row = tk.Frame(self.help_popup, bg="#222")
            row.pack(fill="x", pady=2)
            tk.Label(row, text=key, fg="#FFC107", bg="#222", font=("Consolas", 10, "bold"), width=8, anchor="w").pack(side=tk.LEFT)
            tk.Label(row, text=desc, fg="#EEE", bg="#222", font=("Segoe UI", 10), anchor="w").pack(side=tk.LEFT)

        # --- MENU OVERLAY (Hidden by default) ---
        self.menu_frame = tk.Frame(root, bg='#1a1a1a') # Softer dark background

        self.menu_frame.place(relx=0, rely=0, relwidth=1, relheight=1)
        self.menu_frame.place_forget() # Hide initially
        
        self.build_menu()

        # Input Bindings
        self.root.bind('<Right>', self.next_image)
        self.root.bind('<Left>', self.prev_image)
        self.root.bind('<space>', self.toggle_selection)
        self.root.bind('r', self.rotate_image)
        self.root.bind('R', self.rotate_image)
        self.root.bind('<Escape>', self.toggle_menu)
        
        # Initial Load
        self.load_image()

    def get_all_images(self, path):
        images = []
        for root_dir, dirs, files in os.walk(path):
            files.sort() # Ensure consistent order
            for file in files:
                if file.endswith(IMAGE_EXTENSIONS):
                    full_path = os.path.join(root_dir, file)
                    images.append(full_path)
        return images

    # --- SESSION MANAGEMENT ---
    def load_session(self):
        """Loads index and selections from JSON if exists."""
        if os.path.exists(SESSION_FILENAME):
            try:
                with open(SESSION_FILENAME, 'r') as f:
                    data = json.load(f)
                    
                    # Validate paths still exist
                    saved_selections = set(data.get('selected_images', []))
                    self.selected_images = {p for p in saved_selections if os.path.exists(p)}
                    
                    # Try to restore index
                    last_file = data.get('last_file', '')
                    if last_file and last_file in self.image_list:
                         self.current_index = self.image_list.index(last_file)
                    else:
                        self.current_index = data.get('current_index', 0)
                        
                    # Bound check
                    if self.current_index >= len(self.image_list):
                        self.current_index = 0
                        
            except Exception as e:
                print(f"Failed to load session: {e}")

    def save_session(self):
        """Saves current state to JSON. Skips if no progress (index 0, no selections)."""
        # If nothing selected and we are at the start, don't save a session file.
        # This keeps the folder clean if the user just opened and closed the app.
        if not self.selected_images and self.current_index == 0:
            if os.path.exists(SESSION_FILENAME):
                os.remove(SESSION_FILENAME)
            return

        data = {
            "current_index": self.current_index,
            "last_file": self.image_list[self.current_index] if self.image_list else "",
            "selected_images": list(self.selected_images),
            "timestamp": str(datetime.datetime.now())
        }
        try:
            with open(SESSION_FILENAME, 'w') as f:
                json.dump(data, f, indent=4)
        except Exception as e:
            print(f"Error saving session: {e}")

    def start_fresh(self):
        """Clears session and restarts."""
        if messagebox.askyesno("Start Fresh", "Are you sure? This will clear all selections."):
            self.selected_images.clear()
            self.current_index = 0
            self.current_rotation = 0
            if os.path.exists(SESSION_FILENAME):
                os.remove(SESSION_FILENAME)
            if os.path.exists(EXCEL_FILENAME):
                os.remove(EXCEL_FILENAME)
            
            self.toggle_menu() # Close menu
            self.load_image()

    def toggle_help(self):
        if self.help_popup.winfo_ismapped():
            self.help_popup.place_forget()
        else:
            self.help_popup.place(relx=0.02, rely=0.96, anchor="sw", x=50) # Just to the right of the button

    # --- IMAGE LOGIC ---
    def load_image(self):
        if not self.image_list: return
        
        img_path = self.image_list[self.current_index]
        try:
            image = Image.open(img_path)
            
            # Auto-orient based on EXIF
            image = ImageOps.exif_transpose(image)
            
            # Apply manual rotation
            if self.current_rotation != 0:
                image = image.rotate(-self.current_rotation, expand=True)

            screen_w = self.root.winfo_screenwidth()
            screen_h = self.root.winfo_screenheight()
            
            image.thumbnail((screen_w, screen_h), Image.Resampling.LANCZOS)
            self.tk_image = ImageTk.PhotoImage(image)
            
            self.canvas.delete("all")
            self.canvas.create_image(screen_w//2, screen_h//2, image=self.tk_image, anchor=tk.CENTER)
            
            self.update_status_label()
            
            if img_path in self.selected_images:
                self.draw_green_tick()
                
        except Exception as e:
            print(f"Error loading image: {e}")

    def rotate_image(self, event=None):
        self.current_rotation = (self.current_rotation + 90) % 360
        self.load_image()

    def next_image(self, event=None):
        if self.current_index < len(self.image_list) - 1:
            self.current_index += 1
            self.current_rotation = 0 # Reset rotation for new image
            self.load_image()

    def prev_image(self, event=None):
        if self.current_index > 0:
            self.current_index -= 1
            self.current_rotation = 0
            self.load_image()

    def toggle_selection(self, event=None):
        current_path = self.image_list[self.current_index]
        if current_path in self.selected_images:
            self.selected_images.remove(current_path)
            self.remove_green_tick()
        else:
            self.selected_images.add(current_path)
            self.draw_green_tick()
        
        # Auto-save session on every selection change for safety
        self.save_session()
        self.update_status_label()

    # --- UI UPDATES ---
    def update_status_label(self):
        self.count_label.config(text=f"{self.current_index + 1} / {len(self.image_list)}")
        self.select_count_label.config(text=f"Selected: {len(self.selected_images)}")

    def draw_green_tick(self):
        screen_w = self.root.winfo_screenwidth()
        
        # Modern circular badge top-right
        margin = 30
        r = 30 # radius
        
        x = screen_w - margin - r
        y = margin + r
        
        # Green Circle
        self.canvas.create_oval(x-r, y-r, x+r, y+r, fill="#4CAF50", outline="white", width=2, tags="tick")
        # Checkmark
        self.canvas.create_text(x, y, text="✔", font=("Arial", 24, "bold"), fill="white", tags="tick")

    def remove_green_tick(self):
        self.canvas.delete("tick")

    # --- MENU SYSTEM ---
    def build_menu(self):
        # Card Container
        card = tk.Frame(self.menu_frame, bg="#252526", padx=40, pady=40)
        card.place(relx=0.5, rely=0.5, anchor="center")
        
        # Header
        tk.Label(card, text="MENU", bg="#252526", fg="white", font=("Segoe UI", 24, "bold")).pack(pady=(0, 30))
        
        # Button Styling
        btn_config = {
            "font": ("Segoe UI", 12), 
            "width": 30, 
            "pady": 8, 
            "bd": 0, 
            "relief": "flat",
            "cursor": "hand2"
        }
        
        # Helper to create buttons
        def create_btn(text, cmd, bg_color, hover_color):
            btn = tk.Button(card, text=text, command=cmd, bg=bg_color, fg="white", activebackground=hover_color, activeforeground="white", **btn_config)
            btn.pack(pady=8)
            # Simple hover effect
            btn.bind("<Enter>", lambda e: btn.config(bg=hover_color))
            btn.bind("<Leave>", lambda e: btn.config(bg=bg_color))
            return btn
            
        create_btn("Resume Viewing", self.toggle_menu, "#3e3e42", "#505050")
        create_btn("Save Progress & Exit", self.save_and_exit, "#007acc", "#0098ff")
        
        tk.Frame(card, height=1, bg="#444").pack(fill="x", pady=20)
        
        create_btn("Copy Selected & Exit", lambda: self.process_files('copy'), "#2d8a4e", "#3fb968")
        create_btn("Move Selected & Exit", lambda: self.process_files('move'), "#ce5825", "#f0682b")
        
        tk.Frame(card, height=1, bg="#444").pack(fill="x", pady=20)
        
        create_btn("Start Fresh (Reset)", self.start_fresh, "#d13438", "#f44b50")
        
        # Menu Footer
        tk.Label(card, text="Made by Ravi Kumar | © 2026", bg="#252526", fg="#666", font=("Segoe UI", 8)).pack(pady=(30, 0))

    def toggle_menu(self, event=None):
        if self.menu_frame.winfo_ismapped():
            self.menu_frame.place_forget()
        else:
            self.menu_frame.place(relx=0, rely=0, relwidth=1, relheight=1)
            # Ensure session is saved when menu opens
            self.save_session()

    # --- EXPORT & SAVE ---
    def generate_excel(self):
        """Generates the final Excel file from current selections. Skips if empty."""
        if not self.selected_images:
            if os.path.exists(EXCEL_FILENAME):
                os.remove(EXCEL_FILENAME)
            return

        wb = Workbook()
        ws = wb.active
        ws.title = "Selections"
        ws.append(["File Name", "Full Path", "Export Time"])
        
        time_str = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        for path in self.selected_images:
            ws.append([os.path.basename(path), path, time_str])
            
        wb.save(EXCEL_FILENAME)

    def save_and_exit(self):
        self.save_session()
        self.generate_excel()
        self.root.destroy()
        
    def process_files(self, mode):
        if not self.selected_images:
            messagebox.showwarning("Empty", "No images selected!")
            return

        destination = os.path.join(self.start_path, SELECTED_FOLDER_NAME)
        if not os.path.exists(destination):
            os.makedirs(destination)

        # Show Progress UI
        self.progress_window = tk.Toplevel(self.root)
        self.progress_window.title("Processing...")
        self.progress_window.geometry("400x150")
        tk.Label(self.progress_window, text=f"{mode.title()}ing files... Please wait.", font=("Arial", 12)).pack(pady=20)
        
        self.progress_bar = ttk.Progressbar(self.progress_window, length=300, mode='determinate')
        self.progress_bar.pack(pady=10)
        self.progress_bar['maximum'] = len(self.selected_images)
        self.progress_label = tk.Label(self.progress_window, text="0 / 0")
        self.progress_label.pack()

        # Run in thread
        threading.Thread(target=self._process_worker, args=(mode, destination), daemon=True).start()

    def _process_worker(self, mode, destination):
        count = 0
        total = len(self.selected_images)
        
        # Save Excel first
        self.generate_excel()
        
        for src in list(self.selected_images): # Iterate copy to avoid set modification issues
            try:
                filename = os.path.basename(src)
                dst = os.path.join(destination, filename)
                
                # Handle duplicates
                base, extension = os.path.splitext(filename)
                counter = 1
                while os.path.exists(dst):
                    dst = os.path.join(destination, f"{base}_{counter}{extension}")
                    counter += 1
                
                if mode == 'copy':
                    shutil.copy2(src, dst)
                else:
                    shutil.move(src, dst)
                
                count += 1
                
                # Update UI from thread
                self.root.after(0, self._update_progress, count, total)
                
            except Exception as e:
                print(f"Error processing {src}: {e}")

        self.root.after(0, self._finish_processing, count, mode)

    def _update_progress(self, current, total):
        self.progress_bar['value'] = current
        self.progress_label.config(text=f"{current} / {total}")

    def _finish_processing(self, count, mode):
        self.progress_window.destroy()
        action_word = "Copied" if mode == 'copy' else "Moved"
        messagebox.showinfo("Done", f"Successfully {action_word} {count} photos.\nExcel file has been updated.")
        self.root.destroy()

if __name__ == "__main__":
    current_folder = os.getcwd()
    root = tk.Tk()
    app = PhotoSelectorApp(root, current_folder)
    root.mainloop()