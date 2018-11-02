You can loop through your messages (literally) using a simple for-loop: 
```python
import win32com.client

outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
root_folder = outlook.Folders.Folder("YourEmail@outlook.com").Items
inbox = root_folder.Folder("Inbox")
messages = inbox.Items

for message in messages:
    print(message.Subject)

```
**OR** you can have a bit more control over the amount of messages read and set a counter to allow the amount of emails read. <p> Your script can loop through 30k message items in a breeze but Outlook has to respond too and requesting useless information over and over again doesn't seem too Pythonic.

```python
import win32com.client

outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
root_folder = outlook.Folders.Folder("YourEmail@outlook.com").Items
inbox = root_folder.Folder("Inbox")
messages = inbox.Items
message = messages.GetLast()

i = 0
while message:
    print(message.Subject)
    i+=1
    if i > 5:
        break
```

UPCOMING:
- Filter by date
    * if you're looking for yesterday's emails only, why would you run your script through the whole inbox?
