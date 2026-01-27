# Outlook to Markdown Monitor with GUI

This application monitors your Outlook for new emails and converts them into Markdown files for Obsidian. It features a graphical interface for easy configuration and real-time monitoring.

## Features
-   **GUI Configuration**: Easily select output folders and PST files.
-   **Real-time Monitoring**: Detects and exports new emails the moment they arrive.
-   **Daily Schedule**: Optionally run a scan once a day at a specific time.
-   **Incremental Updates**: Only exports new emails; skips files that already exist.

## Prerequisites
1.  **Python**: Ensure Python is installed.
2.  **Dependencies**: Install required libraries:
    ```bash
    pip install pywin32 pystray pillow
    ```

## Usage
1.  Double-click `run.bat` or run the script:
    ```bash
    python outlook_monitor.py
    ```
2.  **Configuration**:
    -   **Output Directory**: Select where your Obsidian markdown files should go.
    -   **PST File Path**: (Optional) Select your specific PST file if needed.
    -   **Mode**:
    -   **Mode**:
        -   **Real-time**: Best for background running. Updates immediately when email arrives.
        -   **Daily Schedule**: Runs a scan once a day at the specified time (e.g., 09:00).
3.  Click **Start Monitoring**.
4.  **Minimize to Tray**: Click the **X** (Close) button. The app will keep running in the background and show an icon in the system tray.
    -   Right-click the tray icon to **Show** (Restore) or **Quit** (Exit completely).

## Dynamic Mirror Mode
Switch to the **Dynamic Mirror** tab to use deep synchronization:
1.  **Local Mirror Root Path**: Select an empty folder (e.g., in your Obsidian vault).
2.  **Outlook Account Email**: Enter your email address (e.g., `you@company.com`) which acts as the root folder name in Outlook.
3.  Click **Sync Now** to do a one-time sync.
4.  **Auto-Sync**: Click **Start Auto-Sync (Every 5 mins)** to keep folders in sync automatically in the background.
    -   Ideal for monitoring folder moves and deletes.
    -   Runs every 5 minutes while the app is open (or in tray).

## Notes
-   The configuration is saved to `config.json` automatically.
-   If you use **Real-time**, the script must stay running to catch events.
-   If you use **Daily**, the script must be running at that time to trigger the scan.
