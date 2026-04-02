# Eval Viewer — Step-by-Step Setup Guide

No coding experience required. Just follow the steps for your computer.

---

## 🍎 Mac Users

### Step 1: Open the folder
Open the **SxS_eval_tool** folder that was shared with you (e.g., from OneDrive, a zip file, or a USB drive).

### Step 2: Double-click the launcher
Find the file called **`run_mac.command`** and **double-click** it.

### Step 3: Allow the file to run (first time only)
macOS may block it the first time. If you see a message like _"can't be opened because it is from an unidentified developer"_:
1. **Close** the warning dialog
2. Open **System Settings** → **Privacy & Security**
3. Scroll down — you'll see a message about `run_mac.command` being blocked
4. Click **Open Anyway**
5. Double-click **`run_mac.command`** again
6. Click **Open** when prompted

> **Alternative shortcut**: Instead of double-clicking, **right-click** (or Control+click) the file → choose **Open** → click **Open** in the dialog. This also bypasses the block.

### Step 4: Wait for setup
A Terminal window will open. The first time you run it, it will:
- Install a tool called **uv** (a Python package manager)
- Download and install the required libraries

This may take **1–2 minutes** on the first run. Subsequent runs will start in seconds.

### Step 5: Use the app
Your default browser will open automatically with the Eval Viewer at:
**http://localhost:8501**

If the browser doesn't open, manually open your browser and go to that address.

### To stop the app
- Close the Terminal window, **or**
- Click inside the Terminal window and press **Ctrl + C**

---

## 🪟 Windows Users

### Step 1: Open the folder
Open the **SxS_eval_tool** folder that was shared with you (e.g., from OneDrive, a zip file, or a USB drive).

### Step 2: Double-click the launcher
Find the file called **`run_windows.bat`** and **double-click** it.

### Step 3: Allow the file to run (first time only)
Windows may show a **SmartScreen** warning:
1. Click **More info**
2. Click **Run anyway**

> If your organization blocks `.bat` files, right-click the file → **Properties** → check **Unblock** at the bottom → click **OK**, then double-click again.

### Step 4: Wait for setup
A Command Prompt (black window) will open. The first time you run it, it will:
- Install a tool called **uv** (a Python package manager)
- Download and install the required libraries

This may take **1–2 minutes** on the first run. Subsequent runs will start in seconds.

### Step 5: Use the app
Your default browser will open automatically with the Eval Viewer at:
**http://localhost:8501**

If the browser doesn't open, manually open your browser and go to that address.

### To stop the app
- Close the Command Prompt window, **or**
- Click inside the Command Prompt window and press **Ctrl + C**

---

## ❓ Troubleshooting

| Problem | Solution |
|---|---|
| **"uv: command not found"** or **"uv is not recognized"** | Close the window, then double-click the launcher again. The first run installs uv but sometimes the current window doesn't pick it up. |
| **Browser doesn't open** | Manually open your browser and go to **http://localhost:8501** |
| **Port 8501 already in use** | Another instance may be running. Close all Terminal / Command Prompt windows and try again. |
| **App shows an error about missing file** | Make sure the Excel evaluation file is in the same folder, or upload it through the app's UI. |
| **Still stuck?** | Ask the person who shared this folder with you for help. |
