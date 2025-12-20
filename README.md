# Wedding Photo Selector 📸

A robust, full-screen Python application designed for rapidly selecting photos from large collections. It features session recovery, image rotation, and safe export tools, making it perfect for culling wedding or event photos.

## 🚀 Key Features

*   **🔄 Resume Anytime:** Your progress is auto-saved. Close the app and reopen it to pick up exactly where you left off.
*   **↩️ Image Rotation:** 
    *   **Auto-Fix:** Automatically corrects orientation for phone photos using EXIF data.
    *   **Manual Rotate:** Press `R` to rotate any image 90° instantly.
*   **📂 recursive Scanning:** Finds all `.jpg`, `.jpeg`, and `.png` images in the folder and subfolders.
*   **🖥️ Distraction-Free:** Full-screen interface with a black background.
*   **⚙️ Smart Dashboard:** Press `Esc` to access a menu overlay to:
    *   **Save & Exit:** Securely save your progress.
    *   **Resume:** Go back to viewing.
    *   **Start Fresh:** Reset all progress and start over.
    *   **Export:** Copy or Move selected files in the background without freezing the app.
*   **📊 Live Feedback:**
    *   Visual Green Tick (✔) on selected photos.
    *   Counter for "Image X of Y" and "Selected: Z".

## 🎮 Controls

| Key | Action |
| :--- | :--- |
| **Space** | Toggle Selection (Select/Deselect) |
| **Right Arrow** | Next Image |
| **Left Arrow** | Previous Image |
| **R** | Rotate Image 90° Clockwise |
| **Esc** | Open **Menu Dashboard** |

## 🛠️ Installation & Usage

1.  **Install Python** (if not already installed).
2.  **Install Dependencies:**
    ```bash
    pip install Pillow openpyxl
    ```
3.  **Run the App:**
    Place the script in your photos folder (or run it from anywhere, it defaults to the current folder) and run:
    ```bash
    python photo_selector.py
    ```

## � Output

*   **Selected Files:** Exported to a folder named `Selected_Photos_Output`.
*   **Excel Report:** A list of all selected files is saved to `selected_photos.xlsx`.
*   **Session File:** A `session.json` file tracks your progress (can be deleted to reset manually).