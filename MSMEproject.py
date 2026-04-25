import os
import win32com.client

SAVE_FOLDER = r"C:\MSME_Attachments"
TARGET_FOLDER = "MSME Received"

if not os.path.exists(SAVE_FOLDER):
    os.makedirs(SAVE_FOLDER)

outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")

# 🔍 Find folder anywhere
def find_folder(parent, target_name):
    for folder in parent.Folders:
        if folder.Name.strip().lower() == target_name.strip().lower():
            return folder
        sub = find_folder(folder, target_name)
        if sub:
            return sub
    return None

msme_folder = None
for store in outlook.Folders:
    msme_folder = find_folder(store, TARGET_FOLDER)
    if msme_folder:
        break

if not msme_folder:
    print("❌ Folder not found")
    exit()

print("✅ Found folder:", msme_folder.Name)

# 📧 Read messages
messages = msme_folder.Items
messages.Sort("[ReceivedTime]", True)

for message in messages:
    try:
        print("\n📧 Subject:", message.Subject)

        # ✅ Get sender properly
        try:
            sender = message.Sender.GetExchangeUser().PrimarySmtpAddress
        except:
            sender = message.SenderEmailAddress

        print("📨 Sender:", sender)

        # ✅ Attachment count
        print("📎 Attachments:", message.Attachments.Count)

        # 📥 Download attachments
        for attachment in message.Attachments:
            if not attachment.FileName:
                continue

            file_path = os.path.join(SAVE_FOLDER, attachment.FileName)

            try:
                attachment.SaveAsFile(file_path)
                print("✅ Saved:", file_path)
            except Exception as e:
                print("❌ Save error:", e)

    except Exception as e:
        print("❌ Message error:", e)

print("\n🎉 Done!")