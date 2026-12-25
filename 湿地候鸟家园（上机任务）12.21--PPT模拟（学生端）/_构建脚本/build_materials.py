# -*- coding: utf-8 -*-
"""下载并压缩素材图片，生成背景音乐与音效（低体积，便于打包 <2MB）。"""
import os, math, wave, struct, urllib.request, io
from PIL import Image

BASE = os.path.dirname(os.path.abspath(__file__))
IMG_DIR = os.path.join(BASE, "素材", "图片")
AUD_DIR = os.path.join(BASE, "素材", "音频")
os.makedirs(IMG_DIR, exist_ok=True)
os.makedirs(AUD_DIR, exist_ok=True)

# (保存文件名, 下载地址)
IMAGES = [
    ("01-封面-湿地湖畔.jpg",   "https://aka.doubaocdn.com/l/iNU9uFVHxe"),
    ("02-芦苇荡水鸟.jpg",      "https://aka.doubaocdn.com/l/ty34iTbNax"),
    ("03-候鸟群飞.jpg",        "https://aka.doubaocdn.com/l/fUYD7U3MWR"),
    ("04-丹顶鹤.jpg",          "https://aka.doubaocdn.com/l/2pxbzVDoZd"),
    ("05-湿地倒影.jpg",        "https://aka.doubaocdn.com/l/qDJU2NlJPp"),
    ("06-候鸟迁徙.jpg",        "https://aka.doubaocdn.com/l/VquALI8JWK"),
    ("07-志愿者护鸟.jpg",      "https://aka.doubaocdn.com/l/T3RE4uED35"),
    ("08-鹤影原野.jpg",        "https://aka.doubaocdn.com/l/odP8NYLnRS"),
]

def fetch(url):
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=30) as r:
        return r.read()

def compress(raw, out, max_w=1280, target=110_000):
    img = Image.open(io.BytesIO(raw)).convert("RGB")
    w, h = img.size
    if w > max_w:
        img = img.resize((max_w, int(h * max_w / w)), Image.LANCZOS)
    q = 70
    while q >= 40:
        img.save(out, "JPEG", quality=q, optimize=True, progressive=True)
        if os.path.getsize(out) <= target:
            break
        q -= 8
    return os.path.getsize(out)

for name, url in IMAGES:
    try:
        raw = fetch(url)
        size = compress(raw, os.path.join(IMG_DIR, name))
        print(f"图片 {name}: {size/1024:.1f} KB")
    except Exception as e:
        print(f"失败 {name}: {e}")

# ---------- 音频 ----------
SR = 16000  # Hz

def pad_chord(path, seconds, freqs, level=0.35):
    n = int(SR * seconds)
    with wave.open(path, "w") as w:
        w.setnchannels(1); w.setsampwidth(2); w.setframerate(SR)
        frames = []
        for i in range(n):
            t = i / SR
            # 轻柔包络：起音、保持、尾音
            env = min(1.0, t / 1.5) * min(1.0, (seconds - t) / 2.0)
            v = sum(math.sin(2 * math.pi * f * t) for f in freqs) / len(freqs)
            sample = int(level * env * v * 32767)
            frames.append(struct.pack("<h", sample))
        w.writeframes(b"".join(frames))

# 背景音乐：舒缓和弦（C 大三和弦 + 五音），约 12 秒供学生截取
pad_chord(os.path.join(AUD_DIR, "01-背景音乐.wav"), 12.0,
          [261.63, 329.63, 392.00, 523.25], level=0.30)
# 点击音效：短促清脆的上行音
pad_chord(os.path.join(AUD_DIR, "02-点击音效.wav"), 0.5,
          [880.0, 1174.66], level=0.5)

for f in os.listdir(AUD_DIR):
    p = os.path.join(AUD_DIR, f)
    print(f"音频 {f}: {os.path.getsize(p)/1024:.1f} KB")
