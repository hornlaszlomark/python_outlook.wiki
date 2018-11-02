```python
# If you're not familiar with f-strings in Python 3.6+
name = "Laci"
print(f'Hello, {name}!')
# [1] Output:
# "Hello, Laci!"
```
```python
# Similar string manipulations like f-strings in Python 3+
name = "Charlie"
print("Hello, {}!".format(name))
# [2] Output:
# Hello, Charlie!
```


```python
import win32com.client

outlook = win32com.client.Dipatch("Outlook.Application")
root_folder = outlook.Folders.Folder("YourEmail@outlook.com").Items
inbox = root_folder.Folder("Inbox")
messages = inbox.Items
message = messages.GetLast()

i = 0
while message:
    print(f'Sender: {message.Sender}')
    print(f'Sender's name: {message.Sender.Name}')
    print(f'Sender's email address: {message.Sender.Address}')

    print(f'Message sent on: {message.SentOn}')
    print(f'Message was created on: {message.CreationTime}')

    print(f'Message's subject: {message.Subject}')
    
    print(f'Recipient: {message.To}')
    print(f'Carbon copy: {message.CC}')
    print(f'Blind carbon copy: {message.BCC}') # recipients here cannot see each others' email addresses

    print(message.Recipients)

    print(message.Body)
    print(message.HTMLBody)

    print(message.Attachments.Item(1).filename)
    
    print(message.Size)
    print(message.ID)

    # Move to the previous email item in the inbox folder
    print(message.GetPrevious())
    # control flow of the 'while' to end the script
    i += 1 # increment i by 1
    if i > 1: # if i is greater than 1
        break # script breaks, otherwise goes on

# Count the number of messages in your 'Inbox' folder
print(messages.Count)
```