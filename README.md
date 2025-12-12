# Wedding Photo Selector 📸

A custom Python application designed to streamline the process of selecting photos from large collections (e.g., wedding albums). It runs in full-screen mode, allows for rapid "Yes/No" selection, logs progress to Excel immediately to prevent data loss, and offers safe Copy/Move operations upon completion.

## 🚀 Features

* **Recursive Scanning:** Automatically finds all `.jpg` and `.jpeg` images in the script's folder and all subfolders.
* **Full-Screen Interface:** Distraction-free viewing on a black background.
* **Instant Excel Logging:** Every selection is immediately saved to `selected_photos.xlsx`. If the app crashes, your selections are safe.
* **Visual Feedback:** A small green tick (✔) appears in the top-right corner of selected photos.
* **Live Counters:** Displays "Image X of Y" and "Selected: Z" in the top-left corner.
* **Flexible Exit Options:**
    * **Copy:** Safer option (keeps originals).
    * **Move:** Organizer option (removes originals).
    * **Abort (Cancel):** Deletes the Excel file and discards all selections.

## 🛠️ Prerequisites

You need Python installed. This script relies on `Tkinter` (usually built-in) and two external libraries for image and Excel handling.

```bash
pip install Pillow openpyxl