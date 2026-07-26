import os
import sys
import win32com.client

def create_desktop_shortcut():
    desktop = os.path.join(os.path.expanduser("~"), "Desktop")
    shortcut_path = os.path.join(desktop, "HWP to HWPX 변환기.lnk")
    
    target_bat = os.path.abspath(os.path.join(os.path.dirname(__file__), "run.bat"))
    working_dir = os.path.dirname(target_bat)
    
    shell = win32com.client.Dispatch("WScript.Shell")
    shortcut = shell.CreateShortcut(shortcut_path)
    shortcut.TargetPath = target_bat
    shortcut.WorkingDirectory = working_dir
    shortcut.Description = "HWP to HWPX 일괄 변환기"
    shortcut.Save()
    
    print(f"Desktop shortcut created successfully at: {shortcut_path}")

if __name__ == "__main__":
    create_desktop_shortcut()
