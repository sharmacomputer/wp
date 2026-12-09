import sys
from PIL import Image, ImageOps


def is_paper_pixel(r, g, b):
    brightness = (r + g + b) / 3.0
    spread = max(r, g, b) - min(r, g, b)
    # Neutral light/white paper or card (excludes dark UI and yellow/colored backgrounds)
    return brightness >= 125 and spread <= 52


def longest_true_run(flags, max_gap=4):
    # Bridge tiny gaps (e.g. horizontal/vertical text or table lines)
    n = len(flags)
    bridged = list(flags)
    i = 0
    while i < n:
        if not bridged[i]:
            j = i
            while j < n and not bridged[j]:
                j += 1
            if i > 0 and j < n and (j - i) <= max_gap:
                for k in range(i, j):
                    bridged[k] = True
            i = j
        else:
            i += 1

    best_start, best_end = 0, n - 1
    best_len = 0
    cur_start = None
    for idx, val in enumerate(bridged):
        if val and cur_start is None:
            cur_start = idx
        elif not val and cur_start is not None:
            if idx - cur_start > best_len:
                best_len = idx - cur_start
                best_start, best_end = cur_start, idx - 1
            cur_start = None
    if cur_start is not None and n - cur_start > best_len:
        best_len = n - cur_start
        best_start, best_end = cur_start, n - 1
    return best_start, best_end, best_len


def smart_crop(input_path, output_path):
    img = Image.open(input_path)
    img = ImageOps.exif_transpose(img)
    if img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info):
        bg = Image.new("RGB", img.size, (255, 255, 255))
        rgba = img.convert("RGBA")
        bg.paste(rgba, mask=rgba.split()[3])
        img = bg
    else:
        img = img.convert("RGB")
    w, h = img.size

    # Downsample for fast density scanning
    scan_w = min(w, 300)
    scan_h = max(1, int(h * (scan_w / w)))
    small = img.resize((scan_w, scan_h), Image.Resampling.BILINEAR)
    px = small.load()

    # 1. Row-wise paper density
    row_flags = []
    for y in range(scan_h):
        paper_cnt = sum(1 for x in range(scan_w) if is_paper_pixel(*px[x, y]))
        row_flags.append((paper_cnt / scan_w) >= 0.35)

    y1_s, y2_s, y_len = longest_true_run(row_flags, max_gap=max(6, scan_h // 25))

    # Fallback if paper detection didn't find a clear document band
    if y_len < scan_h * 0.20:
        img.save(output_path, quality=95)
        print(f"NO_CROP_FALLBACK {w}x{h}")
        return

    # 2. Column-wise paper density inside [y1_s .. y2_s]
    band_h = max(1, y2_s - y1_s + 1)
    col_flags = []
    for x in range(scan_w):
        paper_cnt = sum(1 for y in range(y1_s, y2_s + 1) if is_paper_pixel(*px[x, y]))
        col_flags.append((paper_cnt / band_h) >= 0.35)

    x1_s, x2_s, x_len = longest_true_run(col_flags, max_gap=max(4, scan_w // 40))
    if x_len < scan_w * 0.25:
        x1_s, x2_s = 0, scan_w - 1

    # Map back to original image coordinates with small padding
    pad_x = max(4, int(w * 0.01))
    pad_y = max(4, int(h * 0.01))
    x1 = max(0, int(x1_s * (w / scan_w)) - pad_x)
    x2 = min(w, int((x2_s + 1) * (w / scan_w)) + pad_x)
    y1 = max(0, int(y1_s * (h / scan_h)) - pad_y)
    y2 = min(h, int((y2_s + 1) * (h / scan_h)) + pad_y)

    cropped = img.crop((x1, y1, x2, y2))
    cropped.save(output_path, quality=95)
    print(f"CROPPED {w}x{h} -> {cropped.size[0]}x{cropped.size[1]} box=({x1},{y1},{x2},{y2})")


if __name__ == "__main__":
    if len(sys.argv) < 3:
        sys.exit(1)
    smart_crop(sys.argv[1], sys.argv[2])
