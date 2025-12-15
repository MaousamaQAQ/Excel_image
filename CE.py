from PIL import Image
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import PatternFill

# -----------------------------
# 配置：压缩比例（0-1 之间）
# -----------------------------
scale = 0.05  # 这里修改压缩比例

# -----------------------------
# 配置：单元格视觉尺寸
# 行高与列宽关系固定：row_height / col_width ≈ 6.1643835616
# 你只需改下面这个参数即可
# -----------------------------
cell_size = 6  # 行高设为6（你也可以改成10、8等）

ROW_COL_RATIO = 6.1643835616438356
row_height = cell_size
col_width = cell_size / ROW_COL_RATIO

# -----------------------------
# 读取图片并按 scale 进行缩放
# -----------------------------

img = Image.open("malon.jpg").convert("RGB")

if not (0 < scale <= 1):
    raise ValueError("scale 参数必须在 (0, 1] 范围内")

w, h = img.size
new_w = max(1, int(w * scale))
new_h = max(1, int(h * scale))

img = img.resize((new_w, new_h), Image.LANCZOS)
print(f"图片已按比例 {scale} 缩放：原尺寸 {w}x{h} -> 新尺寸 {new_w}x{new_h}")

# -----------------------------
# 生成 HEX 颜色矩阵
# -----------------------------

rgb_matrix = np.array(img)

def rgb_to_hex(r, g, b):
    return f"{r:02X}{g:02X}{b:02X}"

hex_matrix = np.empty((rgb_matrix.shape[0], rgb_matrix.shape[1]), dtype=object)

for i in range(rgb_matrix.shape[0]):
    for j in range(rgb_matrix.shape[1]):
        r, g, b = rgb_matrix[i, j]
        hex_matrix[i, j] = rgb_to_hex(r, g, b)

print("HEX 矩阵生成完毕")
print("Matrix shape:", hex_matrix.shape)

# -----------------------------
# 创建彩色 Excel
# -----------------------------

wb = Workbook()
ws = wb.active

h, w = hex_matrix.shape

# 设置固定比例的行高和列宽
for i in range(1, h + 1):
    ws.row_dimensions[i].height = row_height

for j in range(1, w + 1):
    col_letter = ws.cell(row=1, column=j).column_letter
    ws.column_dimensions[col_letter].width = col_width

# 填入颜色
for i in range(h):
    for j in range(w):
        hex_color = hex_matrix[i, j]
        fill = PatternFill(start_color=hex_color, end_color=hex_color, fill_type="solid")
        ws.cell(row=i + 1, column=j + 1).fill = fill

# 保存
wb.save("colored_pixels.xlsx")
print("已生成 colored_pixels.xlsx")
