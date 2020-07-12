```python
import win32com.client

outlook = win32com.client.Dispatch("Outlook.Application").GetNameSpace("MAPI")

root_folder = outlook.Folders.Item("Inbox")
messages = root_folder.Items
message = messages.GetLast()

i = 0
while message:
    print(message.Subject)
    message.GetPrevious()

    i += 1
    if i > 20:
        break

```