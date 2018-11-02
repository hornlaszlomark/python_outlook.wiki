```python
import win32com.client

outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
root_folder = outlook.Folders.Item("YourEmail@outlook.com").Items
inbox = root_folder.Folder.Item("Inbox")
messages = inbox.Items

print(f'Number of incoming messages: {messages.Count}')
messages = messages.Restrict('[Unread] = True')
print(f'Number of unread messages: {messages.Count}')

# you can continue as usual 
i = 0
while message:
#     ...
```

```python
# you can use restrict like you filter your emails in Outlook
messages = messages.Restrict('[Subject] = Hello World')
```
```python
messages = messages.Restrict('[SentOn] = yesterday')
```
```python
messages = messages.Restrict('[SenderEmailAddress] = TargetEmail@outlook.com')
```