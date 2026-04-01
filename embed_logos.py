"""
将logo图片嵌入Excel文件

使用方法:
    python embed_logos.py <Excel文件路径> <logo目录路径> [输出文件路径]
"""
import openpyxl
from openpyxl.drawing.image import Image as XLImage
import os
import sys


def get_logo_path(name, logodir):
    for ext in ['png', 'jpg', 'jpeg']:
        path = os.path.join(logodir, f'{name}.{ext}')
        if os.path.exists(path):
            return path
    return None


def embed_logos(excel_path, logodir, output_path=None):
    if not os.path.exists(excel_path):
        print(f'错误: 找不到Excel文件 {excel_path}')
        return False
    if not os.path.exists(logodir):
        print(f'错误: 找不到logo目录 {logodir}')
        return False
    if output_path is None:
        base, ext = os.path.splitext(excel_path)
        output_path = f'{base}_带logo.xlsx'

    wb = openpyxl.load_workbook(excel_path)
    ws = wb.active
    print(f'工作表: {ws.title}, 数据范围: {ws.dimensions}')

    ws.column_dimensions['F'].width = 20
    ws['F1'] = 'Logo'
    for r in range(2, ws.max_row + 1):
        ws.row_dimensions[r].height = 38

    success = 0
    failed = []
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        name_cell = row[0]
        if name_cell.value is None:
            continue
        name = name_cell.value.strip()
        logo_path = get_logo_path(name, logodir)
        if logo_path:
            try:
                img = XLImage(logo_path)
                img.height = 38
                img.width = 38
                img.anchor = f'F{name_cell.row}'
                ws.add_image(img)
                success += 1
            except Exception as e:
                failed.append((name, str(e)))
        else:
            failed.append((name, 'logo文件未找到'))

    wb.save(output_path)
    print(f'\n保存至: {output_path}')
    print(f'成功嵌入: {success} 家, 失败: {len(failed)} 家')
    if failed:
        for name, err in failed:
            print(f'  - {name}: {err}')
    return True


if __name__ == '__main__':
    if len(sys.argv) < 3:
        print(__doc__)
        sys.exit(1)
    embed_logos(sys.argv[1], sys.argv[2], sys.argv[3] if len(sys.argv) > 3 else None)
