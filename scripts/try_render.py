# -*- coding: utf-8 -*-
"""hwpx를 한글 COM으로 열어 PDF 저장을 시도하되, 제한 시간 안에 안 되면 Hwp를 죽이고 실패로 보고한다."""
import os, sys, subprocess, time
sys.stdout.reconfigure(encoding='utf-8')
hwpx = os.path.abspath(sys.argv[1]); limit = int(sys.argv[2]) if len(sys.argv) > 2 else 60
pdf = os.path.splitext(hwpx)[0] + '.pdf'
if os.path.exists(pdf): os.remove(pdf)
code = f'''
import win32com.client, sys
hwp = win32com.client.Dispatch("HWPFrame.HwpObject")
hwp.RegisterModule("FilePathCheckDLL", "FilePathCheckerModule")
ok = hwp.Open(r"{hwpx}", "", "forceopen:true")
print("open:", ok, flush=True)
hwp.HAction.GetDefault("FileSaveAs_S", hwp.HParameterSet.HFileOpenSave.HSet)
hwp.HParameterSet.HFileOpenSave.filename = r"{pdf}"
hwp.HParameterSet.HFileOpenSave.Format = "PDF"
r = hwp.HAction.Execute("FileSaveAs_S", hwp.HParameterSet.HFileOpenSave.HSet)
print("pdf:", r, flush=True)
hwp.Clear(1); hwp.Quit()
'''
p = subprocess.Popen([sys.executable, '-c', code], stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, encoding='utf-8', errors='replace')
t0 = time.time()
while p.poll() is None and time.time() - t0 < limit:
    time.sleep(1)
if p.poll() is None:
    subprocess.run(['taskkill', '/F', '/IM', 'Hwp.exe'], capture_output=True)
    p.kill()
    print('TIMEOUT after', limit, 's; output so far:', p.stdout.read()[:500])
else:
    print(p.stdout.read()[:800])
print('PDF exists:', os.path.exists(pdf), os.path.getsize(pdf) if os.path.exists(pdf) else 0)
