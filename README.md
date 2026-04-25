# 📧 Automated Outlook Attachment Downloader (MSME Emails)
📌 Overview

This project automates the process of downloading email attachments from a specific Microsoft Outlook folder using Python. It is designed to help MSMEs and businesses efficiently manage large volumes of email attachments such as invoices, reports, and compliance documents.

Instead of manually opening emails and saving files, this script handles everything automatically—saving time and reducing human error.

# 🧩 Problem Statement

Businesses often receive hundreds of emails daily containing important attachments. Manually:

Opening each email
Identifying relevant attachments
Downloading and organizing files

…is time-consuming, repetitive, and prone to mistakes.

There is a need for an automated solution to:

Extract attachments from emails
Organize them in a local directory
Reduce manual effort and improve efficiency
# 💡 Solution

This project uses Python and Outlook COM automation (win32com.client) to:

Connect to Microsoft Outlook
Locate a specific folder ("MSME Received")
Read all emails sorted by latest first
Extract sender and subject details
Download all attachments automatically
Save them into a local folder
# ⚙️ Features
✅ Automatic folder search (recursive)
✅ Works with nested Outlook folders
✅ Extracts sender email (Exchange + SMTP support)
✅ Bulk attachment download
✅ Error handling for robust execution
✅ Clean and readable console output
# 🛠️ Tech Stack
Python
win32com.client (Outlook Automation)
os module (File handling)
