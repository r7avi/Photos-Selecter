# Wedding Photo Selector 📸

A robust, full-screen Python application designed for rapidly selecting photos from large collections. It features session recovery, image rotation, and a modern, distraction-free UI.

## 🚀 Key Features

*   **🔄 Resume Anytime:** Your progress is auto-saved. Close the app and reopen it to pick up exactly where you left off.
*   **↩️ Image Rotation:** 
    *   **Auto-Fix:** Automatically corrects orientation for phone photos using EXIF data.
    *   **Manual Rotate:** Press `R` to rotate any image 90° instantly.
*   **🖥️ Modern UI:** 
    *   **Floating Badges:** Clean, semi-transparent status counters (Top Left) and selection indicators (Top Right).
    *   **Maximized View:** No persistent bars; photos take up the full screen.
    *   **Info Button:** Click the yellow **`i`** icon (Bottom Left) to view shortcuts.
*   **⚙️ Smart Dashboard:** Press `Esc` to access a styled menu:
    *   **Save & Exit:** Securely save your progress.
    *   **Resume:** Go back to viewing.
    *   **Start Fresh:** Reset all progress.
    *   **Export:** Copy or Move selected files in the background without freezing the app.

## 🎮 Controls

| Key/Action | Function |
| :--- | :--- |
| **Space** | Toggle Selection (Select/Deselect) |
| **Right Arrow** | Next Image |
| **Left Arrow** | Previous Image |
| **R** | Rotate Image 90° Clockwise |
| **Esc** | Open **Menu Dashboard** |
| **Click 'i'** | Toggle Help/Shortcuts Popup |

## 🛠️ Installation & Usage

1.  **Install Python (3.10 or newer):**
    *   Download from the official site: [python.org/downloads](https://www.python.org/downloads/)
    *   *Important:* During installation, check the box that says **"Add Python to PATH"**.
2.  **Install Dependencies:**
    ```bash
    pip install Pillow openpyxl
    ```
3.  **Run the App:**
    Place the script in your photos folder (or run it from anywhere, it defaults to the current folder) and run:
    ```bash
    python photo_selector.py
    ```

## 📂 Output

*   **Selected Files:** Exported to a folder named `Selected_Photos_Output`.
*   **Excel Report:** A list of all selected files is saved to `selected_photos.xlsx`.
*   **Session File:** A `session.json` file tracks your progress.

---
*Made by Ravi Kumar | © 2026*