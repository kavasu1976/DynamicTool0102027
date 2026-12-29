"""Build assets/kavasu.ico from the embedded logo (run by the GitHub build)."""
import base64
import io
import sys
from pathlib import Path

from PIL import Image

root = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(root))
from app import assets_data  # noqa: E402

img = Image.open(io.BytesIO(base64.b64decode(assets_data.ICON_PNG))).convert("RGBA")
out = root / "assets"
out.mkdir(exist_ok=True)
img.save(out / "kavasu.ico",
         sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128)])
print("wrote", out / "kavasu.ico")
