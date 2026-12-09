#!/usr/bin/env python3
"""生成 Office Web Add-in 图标，并打包单文件离线 HTML 到项目目录和 OneDrive."""

import shutil
from pathlib import Path
from PIL import Image, ImageDraw

ROOT = Path(__file__).resolve().parent
ASSETS = ROOT / "assets"
ASSETS.mkdir(exist_ok=True)


def make_icon(size: int) -> Image.Image:
    # 4x 超采样抗锯齿绘制
    scale = 4
    s = size * scale
    img = Image.new("RGBA", (s, s), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)

    radius = int(s * 0.22)
    draw.rounded_rectangle([0, 0, s - 1, s - 1], radius=radius, fill=(16, 124, 65, 255))

    # 绘制白色居中 X 符号
    pad = int(s * 0.27)
    stroke = max(2, int(s * 0.12))
    draw.line([(pad, pad), (s - pad, s - pad)], fill=(255, 255, 255, 255), width=stroke)
    draw.line([(s - pad, pad), (pad, s - pad)], fill=(255, 255, 255, 255), width=stroke)

    return img.resize((size, size), Image.Resampling.LANCZOS)


for sz in (16, 32, 64, 80, 128):
    make_icon(sz).save(ASSETS / f"icon-{sz}.png")
print("OK: Generated icons 16/32/64/80/128 in assets/")

# 打包单文件 100% 离线版 HTML (内联 JSZip + converter.js，去掉外部 office.js 引用)
html = (ROOT / "index.html").read_text(encoding="utf-8")
jszip_code = (ROOT / "vendor" / "jszip.min.js").read_text(encoding="utf-8")
converter_code = (ROOT / "converter.js").read_text(encoding="utf-8")

# 防止脚本内容中出现 </script> 提前闭合标签
jszip_safe = jszip_code.replace("</script>", "<\\/script>")
converter_safe = converter_code.replace("</script>", "<\\/script>")

html_offline = html.replace(
    '  <!-- OFFICE_JS_SLOT -->\n  <script src="https://appsforoffice.microsoft.com/lib/1/hosted/office.js" async></script>\n',
    "",
)
html_offline = html_offline.replace(
    '  <!-- JSZIP_SLOT -->\n  <script src="./vendor/jszip.min.js"></script>',
    f"  <script>\n{jszip_safe}\n  </script>",
)
html_offline = html_offline.replace(
    '  <!-- CONVERTER_SLOT -->\n  <script src="./converter.js"></script>',
    f"  <script>\n{converter_safe}\n  </script>",
)

offline_out = ROOT / "WPS转Excel兼容版.html"
offline_out.write_text(html_offline, encoding="utf-8")
print(f"OK: Built single-file offline HTML ({offline_out.stat().st_size:,} bytes) -> {offline_out}")

onedrive_dir = Path(r"G:\OneDrive")
if onedrive_dir.exists():
    od_out = onedrive_dir / "WPS转Excel兼容版.html"
    shutil.copy2(offline_out, od_out)
    print(f"OK: Copied to OneDrive -> {od_out}")
else:
    print("WARN: G:\\OneDrive not found, skipped copy.")
