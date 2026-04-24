"""
Diagnostic script to verify COM resource exhaustion theory.
This script monitors handle counts before/after GC to prove that
gc.collect() releases COM handles.
"""
import win32com.client
import pythoncom
import gc
import os
import psutil
import time

def get_process_stats():
    """Get current process handle count and memory usage"""
    process = psutil.Process(os.getpid())
    return {
        'handles': process.num_handles(),
        'memory_mb': process.memory_info().rss / (1024 * 1024),
        'threads': process.num_threads()
    }

def log_stats(label, stats):
    print(f"[{label}] Handles: {stats['handles']}, Memory: {stats['memory_mb']:.1f} MB, Threads: {stats['threads']}")

def test_without_gc(account_email, max_items=100):
    """Test accessing items WITHOUT gc.collect() - should show handle growth"""
    print("\n" + "="*60)
    print("TEST 1: WITHOUT gc.collect() - Handles should GROW")
    print("="*60)
    
    pythoncom.CoInitialize()
    try:
        stats_before = get_process_stats()
        log_stats("Before", stats_before)
        
        outlook = win32com.client.Dispatch("Outlook.Application")
        namespace = outlook.GetNamespace("MAPI")
        
        # Find account
        root_folder = None
        for folder in namespace.Folders:
            if folder.Name == account_email:
                root_folder = folder
                break
        
        if not root_folder:
            print(f"Account '{account_email}' not found!")
            return
        
        # Access inbox
        inbox = None
        for f in root_folder.Folders:
            if "收件" in f.Name or "Inbox" in f.Name:
                inbox = f
                break
        
        if not inbox:
            inbox = root_folder.Folders.Item(1)
        
        print(f"Accessing {min(max_items, inbox.Items.Count)} items from: {inbox.Name}")
        
        items = inbox.Items
        accessed_items = []
        
        for i in range(1, min(max_items + 1, items.Count + 1)):
            item = items.Item(i)
            # Access some properties to ensure COM binding
            _ = item.Subject
            _ = item.EntryID
            accessed_items.append(item)  # HOLD the reference (bad practice)
            
            if i % 20 == 0:
                stats = get_process_stats()
                log_stats(f"After {i} items (NO GC)", stats)
        
        stats_after = get_process_stats()
        log_stats("Final (holding refs)", stats_after)
        
        handle_growth = stats_after['handles'] - stats_before['handles']
        print(f"\n>>> Handle growth WITHOUT GC: +{handle_growth}")
        
        # Now release and GC
        accessed_items.clear()
        del items
        gc.collect()
        
        stats_final = get_process_stats()
        log_stats("After release + GC", stats_final)
        print(f">>> Handles recovered: {stats_after['handles'] - stats_final['handles']}")
        
    finally:
        pythoncom.CoUninitialize()

def test_with_gc(account_email, max_items=100):
    """Test accessing items WITH gc.collect() - should show stable handles"""
    print("\n" + "="*60)
    print("TEST 2: WITH gc.collect() - Handles should stay STABLE")
    print("="*60)
    
    pythoncom.CoInitialize()
    try:
        stats_before = get_process_stats()
        log_stats("Before", stats_before)
        
        outlook = win32com.client.Dispatch("Outlook.Application")
        namespace = outlook.GetNamespace("MAPI")
        
        # Find account
        root_folder = None
        for folder in namespace.Folders:
            if folder.Name == account_email:
                root_folder = folder
                break
        
        if not root_folder:
            print(f"Account '{account_email}' not found!")
            return
        
        # Access inbox
        inbox = None
        for f in root_folder.Folders:
            if "收件" in f.Name or "Inbox" in f.Name:
                inbox = f
                break
        
        if not inbox:
            inbox = root_folder.Folders.Item(1)
        
        print(f"Accessing {min(max_items, inbox.Items.Count)} items from: {inbox.Name}")
        
        items = inbox.Items
        
        for i in range(1, min(max_items + 1, items.Count + 1)):
            item = items.Item(i)
            # Access some properties to ensure COM binding
            _ = item.Subject
            _ = item.EntryID
            del item  # Release immediately
            
            if i % 20 == 0:
                gc.collect()  # Force GC every 20 items
                stats = get_process_stats()
                log_stats(f"After {i} items (WITH GC)", stats)
        
        del items
        gc.collect()
        
        stats_after = get_process_stats()
        log_stats("Final (with GC)", stats_after)
        
        handle_growth = stats_after['handles'] - stats_before['handles']
        print(f"\n>>> Handle growth WITH GC: +{handle_growth}")
        
    finally:
        pythoncom.CoUninitialize()

def main():
    # Load config to get account email
    import json
    config_file = "config.json"
    
    if os.path.exists(config_file):
        with open(config_file, 'r', encoding='utf-8') as f:
            config = json.load(f)
        account_email = config.get('mirror_account_email', '')
    else:
        account_email = input("Enter your Outlook account email: ")
    
    if not account_email:
        print("No account email configured!")
        return
    
    print(f"Testing with account: {account_email}")
    print(f"PID: {os.getpid()}")
    
    # Run tests
    test_without_gc(account_email, max_items=50)
    
    # Wait a bit between tests
    time.sleep(2)
    gc.collect()
    
    test_with_gc(account_email, max_items=50)
    
    print("\n" + "="*60)
    print("CONCLUSION")
    print("="*60)
    print("If TEST 1 shows growing handles and TEST 2 shows stable handles,")
    print("then gc.collect() IS helping release COM resources.")
    print("\nIf both tests show similar growth, the issue may be elsewhere")
    print("(e.g., MAPI session limits, not Python GC).")

if __name__ == "__main__":
    main()
