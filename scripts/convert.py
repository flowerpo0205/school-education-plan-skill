# -*- coding: utf-8 -*-
"""지난해 hwp를 사본으로 hwpx·txt로 바꾼다(원본은 건드리지 않음).
사용: python convert.py 원본.hwp 출력폴더
- gencache.EnsureDispatch는 캐시가 깨져 오류가 날 수 있어 dynamic.Dispatch를 쓴다.
- txt는 cp949로 저장된다. 읽을 때 cp949로 디코드.
"""
import os, sys, shutil, win32com.client
src, out = os.path.abspath(sys.argv[1]), os.path.abspath(sys.argv[2])
os.makedirs(out, exist_ok=True)
base = os.path.splitext(os.path.basename(src))[0]
cp = os.path.join(out, base + '_사본.hwp'); shutil.copy2(src, cp)
hwp = win32com.client.dynamic.Dispatch("HWPFrame.HwpObject")
hwp.RegisterModule("FilePathCheckDLL", "FilePathCheckerModule")
print("open", hwp.Open(cp, "HWP", "forceopen:true"), "pages", hwp.PageCount)
print("txt", hwp.SaveAs(os.path.join(out, base + '.txt'), "TEXT", ""))
print("hwpx", hwp.SaveAs(os.path.join(out, base + '.hwpx'), "HWPX", ""))
hwp.Clear(1); hwp.Quit()
