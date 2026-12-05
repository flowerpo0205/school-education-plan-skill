# -*- coding: utf-8 -*-
"""한글로 열어 텍스트로 저장(빠른 열림 검증). 사용: python quick_open.py 파일.hwpx [제한초]"""
import os, sys, subprocess, time
sys.stdout.reconfigure(encoding='utf-8')
f=os.path.abspath(sys.argv[1]); limit=int(sys.argv[2]) if len(sys.argv)>2 else 180
txt=os.path.splitext(f)[0]+'_check.txt'
if os.path.exists(txt): os.remove(txt)
code=f'''
import win32com.client
h=win32com.client.dynamic.Dispatch("HWPFrame.HwpObject")
h.RegisterModule("FilePathCheckDLL","FilePathCheckerModule")
print("open", h.Open(r"{f}","","forceopen:true"), "pages", h.PageCount, flush=True)
print("txt", h.SaveAs(r"{txt}","TEXT",""), flush=True)
h.Clear(1); h.Quit()
'''
p=subprocess.Popen([sys.executable,'-c',code],stdout=subprocess.PIPE,stderr=subprocess.STDOUT,text=True,encoding='utf-8',errors='replace')
t0=time.time()
while p.poll() is None and time.time()-t0<limit: time.sleep(1)
if p.poll() is None:
    p.kill(); print('TIMEOUT')
else: print(p.stdout.read()[:500], f'{time.time()-t0:.0f}s')
