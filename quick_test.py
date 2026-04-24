"""Quick MAPI connection test"""
import win32com.client
import pythoncom
import sys

print("Testing MAPI connection...")
try:
    pythoncom.CoInitialize()
    outlook = win32com.client.Dispatch("Outlook.Application")
    namespace = outlook.GetNamespace("MAPI")
    
    print(f"Connected! Found {namespace.Folders.Count} top-level folders:")
    for i in range(1, min(4, namespace.Folders.Count + 1)):
        folder = namespace.Folders.Item(i)
        print(f"  - {folder.Name}")
        del folder
    
    del namespace
    del outlook
    pythoncom.CoUninitialize()
    print("\nMAPI connection OK - Outlook is healthy!")
    sys.exit(0)
except Exception as e:
    print(f"\nMAPI connection FAILED: {e}")
    print("Outlook may still be in resource-exhausted state. Reboot recommended.")
    sys.exit(1)
