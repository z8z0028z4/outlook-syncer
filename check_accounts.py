import win32com.client

def list_outlook_accounts():
    try:
        outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
        print("\n--- Outlook Accounts / Stores ---")
        for store in outlook.Stores:
            print(f"- {store.DisplayName}")
        print("---------------------------------\n")
        print("Please copy one of the names above (usually your email address) into the 'Account Email' field.")
    except Exception as e:
        print(f"Error: {e}")

if __name__ == "__main__":
    list_outlook_accounts()
    input("Press Enter to exit...")
