import base64
import re
from io import BytesIO
from pathlib import Path
from PIL import Image

codigo = Path("Estoque.py").read_text(encoding="utf-8")
m = re.search(r'LOGO_PNG_BASE64\s*=\s*\((.*?)\)\s*\n', codigo, re.S)
if not m:
    raise RuntimeError("Não achei LOGO_PNG_BASE64 em Estoque.py")

b64 = "".join(re.findall(r'"([^"]+)"', m.group(1)))
img = Image.open(BytesIO(base64.b64decode(b64))).convert("RGBA")

# Centraliza em quadrado transparente para não esticar o logo
lado = max(img.size)
quadrado = Image.new("RGBA", (lado, lado), (0, 0, 0, 0))
quadrado.paste(img, ((lado - img.width) // 2, (lado - img.height) // 2))

quadrado.save(
    "logo.ico",
    format="ICO",
    sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)],
)
print("Gerado: logo.ico")