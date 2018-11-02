```python
import win32com.client

outlook = win32com.client.Dipatch("Outlook.Application")
root_folder = outlook.Folders.Folder("YourEmail@outlook.com").Items
inbox = root_folder.Folder("Inbox")
messages = inbox.Items
message = messages.GetLast()

i = 0
while message:
    print(message.Sender)
    print(message.Sender.Name)
    print(message.Sender.Address)

    print(message.SentOn)
    print(message.CreationTime)

    print(message.Subject)

    print(message.CC)
    print(message.To)
    print(message.Recipients)
    print(message.Body)
    print(message.HTMLBody)

    print(message.Attachments.Item(1).filename)
    
    print()
    print(message.ID)

# Count the number of messages in your 'Inbox' folder
print(messages.Count)
```