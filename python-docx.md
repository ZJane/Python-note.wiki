change doc file to docx file:
```from docx import Document
import sys
import pickle
import re
import  codecs
import string
import shutil
from win32com import client as wc

word = wc.Dispatch('Word.Application')
doc = word.Docfrom docx import Documentuments.Open(u'H:\\毕设拟题\\需要更新的拟题表\\er.doc')        # 目标路径下的文件
doc.SaveAs(u'H:\\毕设拟题\\需要更新的拟题表\\二.docx', 12, False, "", True, "", False, False, False, False)  # 转化后路径下的文件    
doc.Close()
word.Quit()```