import os
import zipfile

root = r"D:\APP\OmniView"
out = r"D:\Doubao\chats\2026-12-16\OmniView-1.4.3-src.zip"
skip_dirs = {"__pycache__", ".venv", "dist", "build", "samples", "shots", "release", ".git", ".idea"}
os.makedirs(os.path.dirname(out), exist_ok=True)
if os.path.exists(out):
    os.remove(out)
with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
    for base, dirs, files in os.walk(root):
        dirs[:] = [d for d in dirs if d not in skip_dirs]
        for f in files:
            p = os.path.join(base, f)
            rel = os.path.relpath(p, root)
            z.write(p, rel)
print(out, os.path.getsize(out) // 1024, "KB")
