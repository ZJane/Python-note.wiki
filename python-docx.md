```
from win32com import client as wc
def doc2docx(file,newFile):
    word = wc.Dispatch("Word.Application")
    doc = word.Documents.Open(file)
    doc.SaveAs(newFile,12,False,"",True,"",False,False,False,False)
    doc.Close()
    word.Quit()