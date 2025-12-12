import os
import tkinter as tk
from tkinter import messagebox
from PIL import Image, ImageTk
import openpyxl
from openpyxl import Workbook
import shutil
import datetime

# --- CONFIGURATION ---
EXCEL_FILENAME = "selected_photos.xlsx"
SELECTED_FOLDER_NAME = "Selected_Photos_Output"
IMAGE_EXTENSIONS = ('.jpg', '.jpeg', '.JPG', '.JPEG')

class PhotoSelectorApp:
    def __init__(self, root, start_path):
        self.root = root
        self.root.title("Wedding Photo Selector")
        self.root.attributes('-fullscreen', True)
        self.root.configure(bg='black')

        self.start_path = start_path
        self.image_list = self.get_all_images(start_path)
        self.current_index = 0
        self.selected_images = set() 
        
        self.init_excel()

        if not self.image_list:
            messagebox.showerror("Error", "No JPG/JPEG images found.")
            self.root.destroy()
            return

        # UI Elements
        self.canvas = tk.Canvas(root, bg='black', highlightthickness=0)
        self.canvas.pack(fill=tk.BOTH, expand=True)
        
        # LABEL: Top Left - Shows Image Number AND Selected Count
        self.info_label = tk.Label(root, text="", fg="white", bg="black", font=("Arial", 16, "bold"))
        self.info_label.place(relx=0.02, rely=0.02, anchor="nw")

        # Bind Keys
        self.root.bind('<Right>', self.next_image)
        self.root.bind('<Left>', self.prev_image)
        self.root.bind('<space>', self.toggle_selection)
        self.root.bind('<Escape>', self.on_close)
        
        self.load_image()

    def get_all_images(self, path):
        images = []
        for root_dir, dirs, files in os.walk(path):
            for file in files:
                if file.endswith(IMAGE_EXTENSIONS):
                    full_path = os.path.join(root_dir, file)
                    images.append(full_path)
        return images

    def init_excel(self):
        if not os.path.exists(EXCEL_FILENAME):
            wb = Workbook()
            ws = wb.active
            ws.title = "Selections"
            ws.append(["File Name", "Full Path", "Selection Time"])
            wb.save(EXCEL_FILENAME)
        else:
            try:
                wb = openpyxl.load_workbook(EXCEL_FILENAME)
                ws = wb.active
                for row in ws.iter_rows(min_row=2, values_only=True):
                    if row[1]: 
                        self.selected_images.add(row[1])
            except:
                pass

    def save_selection_to_excel(self, path):
        try:
            wb = openpyxl.load_workbook(EXCEL_FILENAME)
            ws = wb.active
            filename = os.path.basename(path)
            time_str = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            ws.append([filename, path, time_str])
            wb.save(EXCEL_FILENAME)
        except Exception as e:
            print(f"Error saving excel: {e}")

    def delete_excel_and_reset(self):
        """Deletes the Excel file and clears selections."""
        try:
            if os.path.exists(EXCEL_FILENAME):
                os.remove(EXCEL_FILENAME)
            self.selected_images.clear()
            messagebox.showinfo("Reset", "All selections have been discarded and the Excel file deleted.")
            self.root.destroy()
        except Exception as e:
            messagebox.showerror("Error", f"Could not delete file: {e}")

    def update_status_label(self):
        """Updates the top-left text with clear count."""
        count_str = f"Image: {self.current_index + 1} / {len(self.image_list)}"
        selected_str = f"SELECTED: {len(self.selected_images)}"
        self.info_label.config(text=f"{count_str}   |   {selected_str}")

    def load_image(self):
        img_path = self.image_list[self.current_index]
        image = Image.open(img_path)
        
        screen_w = self.root.winfo_screenwidth()
        screen_h = self.root.winfo_screenheight()
        
        image.thumbnail((screen_w, screen_h), Image.Resampling.LANCZOS)
        self.tk_image = ImageTk.PhotoImage(image)
        
        self.canvas.delete("all")
        self.canvas.create_image(screen_w//2, screen_h//2, image=self.tk_image, anchor=tk.CENTER)
        
        self.update_status_label()
        
        if img_path in self.selected_images:
            self.draw_green_tick()

    def draw_green_tick(self):
        """Draws a SMALLER green checkmark."""
        screen_w = self.root.winfo_screenwidth()
        
        # SIZE SETTINGS: Smaller box
        box_size = 50 
        margin_right = 60
        margin_top = 40
        
        x1 = screen_w - margin_right - box_size
        y1 = margin_top
        x2 = screen_w - margin_right
        y2 = margin_top + box_size
        
        # Draw smaller rectangle
        self.canvas.create_rectangle(x1, y1, x2, y2, fill="green", outline="white", width=2, tags="tick")
        # Draw smaller text
        self.canvas.create_text((x1+x2)//2, (y1+y2)//2, text="✔", font=("Arial", 20, "bold"), fill="white", tags="tick")

    def remove_green_tick(self):
        self.canvas.delete("tick")

    def next_image(self, event=None):
        if self.current_index < len(self.image_list) - 1:
            self.current_index += 1
            self.load_image()

    def prev_image(self, event=None):
        if self.current_index > 0:
            self.current_index -= 1
            self.load_image()

    def toggle_selection(self, event=None):
        current_path = self.image_list[self.current_index]
        if current_path in self.selected_images:
            self.selected_images.remove(current_path)
            self.remove_green_tick()
        else:
            self.selected_images.add(current_path)
            self.draw_green_tick()
            self.save_selection_to_excel(current_path)
        
        self.update_status_label()

    def on_close(self, event=None):
        """Two-step Exit Flow."""
        self.root.attributes('-fullscreen', False)
        
        # Step 1: Just ask if they want to stop viewing
        # This prevents accidental ESC presses from ruining the session
        pause_viewing = messagebox.askyesno("Exit Viewer?", "Do you want to stop viewing photos?")
        
        if not pause_viewing:
            # User said NO, so go back to fullscreen viewing
            self.root.attributes('-fullscreen', True)
            return

        # Step 2: Decide what to do with selections
        count = len(self.selected_images)
        if count == 0:
            self.root.destroy()
            return

        msg = (f"You have selected {count} photos.\n\n"
               "• Click 'Yes' to COPY to a new folder.\n"
               "• Click 'No' to MOVE (Cut/Paste).\n"
               "• Click 'Cancel' to DISCARD EVERYTHING (Delete selections).")
        
        action = messagebox.askyesnocancel("Process Photos", msg, icon='warning')
        
        if action is True:
            # Yes -> Copy
            self.process_files(mode='copy')
            self.root.destroy()
        elif action is False:
            # No -> Move
            confirm_move = messagebox.askyesno("Confirm Move", "Moving files will remove them from original folders.\nAre you sure?")
            if confirm_move:
                self.process_files(mode='move')
                self.root.destroy()
            else:
                self.root.attributes('-fullscreen', True)
        else:
            # Cancel -> ABORT / DELETE
            confirm_abort = messagebox.askyesno("Confirm Abort", "WARNING: This will delete your Excel file and forget all selections.\n\nAre you sure you want to ABORT?")
            if confirm_abort:
                self.delete_excel_and_reset()
            else:
                self.root.attributes('-fullscreen', True)

    def process_files(self, mode):
        destination = os.path.join(self.start_path, SELECTED_FOLDER_NAME)
        if not os.path.exists(destination):
            os.makedirs(destination)
            
        count = 0
        for src in self.selected_images:
            filename = os.path.basename(src)
            dst = os.path.join(destination, filename)
            
            base, extension = os.path.splitext(filename)
            counter = 1
            while os.path.exists(dst):
                dst = os.path.join(destination, f"{base}_{counter}{extension}")
                counter += 1
            
            try:
                if mode == 'copy':
                    shutil.copy2(src, dst)
                else:
                    shutil.move(src, dst)
                count += 1
            except Exception as e:
                print(f"Error: {e}")
        
        action_word = "Copied" if mode == 'copy' else "Moved"
        messagebox.showinfo("Done", f"Successfully {action_word} {count} photos.")

if __name__ == "__main__":
    current_folder = os.getcwd()
    root = tk.Tk()
    app = PhotoSelectorApp(root, current_folder)
    root.mainloop()