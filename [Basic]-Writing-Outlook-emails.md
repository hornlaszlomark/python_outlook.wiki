```python
# <UNDER MAINTENANCE>
import win32com.client

outlook = win32com.client.Dispatch("Outlook.Application")

message = outlook.CreateItem(0)
message.To = "anyone@outlook.com"
message.CC = ""

message.Subject = "Hello World"
message.Body = "Congrats on writing your first application!"

attachment = "C:/Users/somebody/Desktop/yourfile.txt"
attachment2 = "C:/Users/somebody/Desktop/your_report.xlsx"

message.Attachments.Add(attachment)
message.Attachments.Add(attachment2)
message.Display(True)
message.Send()

# </UNDER MAINTENANCE>
```