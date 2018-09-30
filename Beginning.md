
```python
import win32com.client

outlook = win32com.client.Dispatch("Outlook.Application").GetNameSpace("MAPI")

root_folder = outlook.Folders


# loop through the folders of email addresses you have on your computer
for folder in root_folder:
   print(folder.Name)


```