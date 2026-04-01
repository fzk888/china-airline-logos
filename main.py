"""
一键执行：下载logo + 生成带logo的Excel

使用方法:
    python main.py <Excel文件路径> [输出目录]
"""
import os
import sys
sys.path.insert(0, os.path.dirname(__file__))
from download_logos import download_all
from embed_logos import embed_logos


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)
    excel_path = sys.argv[1]
    output_dir = sys.argv[2] if len(sys.argv) > 2 else os.path.dirname(os.path.abspath(excel_path))
    os.makedirs(output_dir, exist_ok=True)

    logodir = os.path.join(output_dir, 'airline_logos')
    print('=' * 50)
    print('步骤1: 下载航空公司logo')
    print('=' * 50)
    success, failed = download_all(logodir)
    if success == 0:
        print('下载logo失败，退出')
        sys.exit(1)

    print()
    print('=' * 50)
    print('步骤2: 将logo嵌入Excel')
    print('=' * 50)
    embed_logos(excel_path, logodir)


if __name__ == '__main__':
    main()
