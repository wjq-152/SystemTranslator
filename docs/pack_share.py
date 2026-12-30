# -*- coding: utf-8 -*-
import hashlib, json, os, zipfile
root = r"D:\AI\deepseek\translator"
dist = os.path.join(root, "dist")
out = os.path.join(dist, "SystemTranslator-分享包.zip")
files = [
    (os.path.join(dist, "SystemTranslator.exe"), "SystemTranslator.exe"),
    (os.path.join(dist, "translator.config.json"), "translator.config.json"),
    (os.path.join(root, "README.md"), "README.md"),
]
if os.path.exists(out):
    os.remove(out)
with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as z:
    for src, arc in files:
        z.write(src, arc)
with zipfile.ZipFile(out, "r") as z:
    bad = z.testzip()
    print("zip entries:", [(i.filename, i.file_size, i.compress_size) for i in z.infolist()])
    print("testzip:", bad)
    cfg = json.loads(z.read("translator.config.json").decode("utf-8"))
    print("config deepSeekEnabled:", cfg.get("deepSeekEnabled"), "apiKey empty:", cfg.get("deepSeekApiKey") == "", "debug:", cfg.get("debug"))
print("zip size:", os.path.getsize(out))
print("zip sha256:", hashlib.sha256(open(out, "rb").read()).hexdigest())
print("exe sha256:", hashlib.sha256(open(files[0][0], "rb").read()).hexdigest())
