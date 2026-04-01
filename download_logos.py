"""
下载中国航空公司logo并嵌入Excel的脚本

使用方法:
    python download_logos.py [logo目录]

默认logo保存到当前目录下的 airline_logos 文件夹
"""
import urllib.request
import os
import time
import sys

# 所有航空公司的logo URL
AIRLINE_LOGOS = {
    '中国国际航空': 'https://webresource.airchina.com.cn/_next/static/media/logo.85385003.png',
    '中国东方航空': 'https://upload.wikimedia.org/wikipedia/en/thumb/6/6b/China_Eastern_Airlines_logo.svg/250px-China_Eastern_Airlines_logo.svg.png',
    '中国南方航空': 'https://upload.wikimedia.org/wikipedia/en/thumb/b/b4/China_Southern_Airlines_logo.svg/250px-China_Southern_Airlines_logo.svg.png',
    '海南航空': 'https://www.hnair.com/image_new/logo.png',
    '深圳航空': 'https://www.shenzhenair.com/szair_B2C/static/ued/images/header/logo_202511new.png',
    '四川航空': 'https://upload.wikimedia.org/wikipedia/en/thumb/0/0d/Sichuan_Airlines_logo.svg/250px-Sichuan_Airlines_logo.svg.png',
    '厦门航空': 'https://upload.wikimedia.org/wikipedia/en/thumb/c/c8/XiamenAir.svg/250px-XiamenAir.svg.png',
    '山东航空': 'https://upload.wikimedia.org/wikipedia/en/thumb/b/be/ShandongAirlines.svg/250px-ShandongAirlines.svg.png',
    '上海航空': 'https://upload.wikimedia.org/wikipedia/en/thumb/4/4e/Shanghai_Airlines.svg/250px-Shanghai_Airlines.svg.png',
    '春秋航空': 'https://media.springairlines.com/cache/style/site5/img/logo.png',
    '吉祥航空': 'https://staticb2c.juneyaoair.com/b2cpro1774516029485/logo.CJfyopni.png',
    '中国联合航空': 'https://upload.wikimedia.org/wikipedia/en/thumb/a/a4/China_United_Airlines_logo.svg/250px-China_United_Airlines_logo.svg.png',
    '首都航空': 'https://www.jdair.net/_next/static/media/logo.JD.09159f83.png',
    '天津航空': 'https://upload.wikimedia.org/wikipedia/en/thumb/c/cc/Tianjin_Airlines_logo.svg/250px-Tianjin_Airlines_logo.svg.png',
    '西部航空': 'https://upload.wikimedia.org/wikipedia/en/thumb/1/1b/West_Air_%28China%29_Logo.png/250px-West_Air_%28China%29_Logo.png',
    '华夏航空': 'https://upload.wikimedia.org/wikipedia/en/thumb/6/6c/ChinaExpressAirLogo.svg/250px-ChinaExpressAirLogo.svg.png',
    '成都航空': 'https://upload.wikimedia.org/wikipedia/en/c/c1/Chengdu_Airlines_logo.png',
    '奥凯航空': 'https://upload.wikimedia.org/wikipedia/en/thumb/c/cb/OKAirLogo.png/250px-OKAirLogo.png',
    '长龙航空': 'https://upload.wikimedia.org/wikipedia/en/3/35/LoongAir_logo.png',
    '福州航空': 'https://upload.wikimedia.org/wikipedia/en/8/81/FuzhouAirlinesLogo.png',
    '乌鲁木齐航空': 'https://upload.wikimedia.org/wikipedia/en/3/37/Urumqi_Air_Logo_2014.png',
    '桂林航空': 'https://upload.wikimedia.org/wikipedia/en/7/7c/Air_Guilin_Logo.png',
    '长安航空': 'https://upload.wikimedia.org/wikipedia/en/4/43/Air_Chang%27an_logo.png',
    '金鹏航空': 'https://upload.wikimedia.org/wikipedia/en/thumb/f/fa/Suparna_Airlines_Logo.png/250px-Suparna_Airlines_Logo.png',
    '瑞丽航空': 'https://upload.wikimedia.org/wikipedia/en/8/8f/Ruili_Airlines_logo.png',
    '祥鹏航空': 'https://upload.wikimedia.org/wikipedia/en/thumb/4/43/Lucky_Air_New_Logo_2015.png/120px-Lucky_Air_New_Logo_2015.png',
    '昆明航空': 'https://upload.wikimedia.org/wikipedia/en/f/fa/KunmingAirLogo.png',
    '江西航空': 'https://upload.wikimedia.org/wikipedia/en/thumb/4/4a/Jiangxi_Air_logo.svg/250px-Jiangxi_Air_logo.svg.png',
    '东海航空': 'https://upload.wikimedia.org/wikipedia/en/thumb/1/1c/Donghai_airlines_comlogo.png/250px-Donghai_airlines_comlogo.png',
    '青岛航空': 'https://upload.wikimedia.org/wikipedia/en/thumb/2/2c/QingdaoAirlinesLogo.png/250px-QingdaoAirlinesLogo.png',
    '九元航空': 'https://upload.wikimedia.org/wikipedia/commons/thumb/1/14/9_Air_Logo.svg/250px-9_Air_Logo.svg.png',
    '湖南航空': 'https://upload.wikimedia.org/wikipedia/en/c/c7/Air_Travel_%28airline%29_Logo.png',
    '中原龙浩航空': 'https://upload.wikimedia.org/wikipedia/en/6/67/Air_Central_%28China%29_Logo.png',
    '中国货运航空': 'https://upload.wikimedia.org/wikipedia/en/7/74/ChinaCargoAirLogo.png',
    '顺丰航空': 'https://upload.wikimedia.org/wikipedia/en/thumb/b/b7/SF_Airlines_logo_2.jpg/250px-SF_Airlines_logo_2.jpg',
    '中国邮政航空': 'https://upload.wikimedia.org/wikipedia/en/8/8b/China_Postal_Airlines.png',
    '圆通航空': 'https://upload.wikimedia.org/wikipedia/en/thumb/e/e6/YTO_Cargo_Airlines_logo.png/120px-YTO_Cargo_Airlines_logo.png',
    '河南航空': 'https://upload.wikimedia.org/wikipedia/en/1/11/KunpengAirlinesLogo.png',
    '大新华航空': 'https://upload.wikimedia.org/wikipedia/en/f/f4/GrandChinaLogo.png',
    '西藏航空': 'https://upload.wikimedia.org/wikipedia/en/thumb/3/34/TibetAirlinesLogo.png/250px-TibetAirlinesLogo.png',
}

HEADERS = {
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
    'Accept': 'image/avif,image/webp,image/apng,image/svg+xml,image/*,*/*;q=0.8',
    'Referer': 'https://en.wikipedia.org/',
}


def get_ext_from_url(url):
    if 'svg' in url.lower() and '.png' not in url.lower():
        return 'svg'
    if url.lower().endswith(('.png', '.jpg', '.jpeg')):
        return url.lower().split('.')[-1]
    return 'png'


def download_logo(name, url, outdir, retries=3):
    for attempt in range(retries):
        try:
            req = urllib.request.Request(url, headers=HEADERS)
            resp = urllib.request.urlopen(req, timeout=30)
            data = resp.read()
            ct = resp.headers.get('Content-Type', '')
            ext = get_ext_from_url(url)
            if 'png' in ct.lower() or data[:4] == b'\x89PNG':
                ext = 'png'
            filename = os.path.join(outdir, f'{name}.{ext}')
            with open(filename, 'wb') as f:
                f.write(data)
            return True, len(data)
        except Exception as e:
            if attempt < retries - 1:
                time.sleep(3)
            return False, str(e)
    return False, 'max retries exceeded'


def download_all(outdir=None):
    if outdir is None:
        outdir = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'airline_logos')
    os.makedirs(outdir, exist_ok=True)
    print(f'将下载 {len(AIRLINE_LOGOS)} 家航空公司的logo到: {outdir}')
    print('-' * 50)
    success = 0
    failed = []
    for i, (name, url) in enumerate(AIRLINE_LOGOS.items(), 1):
        ok, result = download_logo(name, url, outdir)
        if ok:
            print(f'[{i}/{len(AIRLINE_LOGOS)}] OK {name} ({result} bytes)')
            success += 1
        else:
            print(f'[{i}/{len(AIRLINE_LOGOS)}] FAIL {name}: {result}')
            failed.append((name, url, result))
        time.sleep(1)
    print('-' * 50)
    print(f'完成: {success}/{len(AIRLINE_LOGOS)} 成功, {len(failed)} 失败')
    if failed:
        print('\n失败列表:')
        for name, url, err in failed:
            print(f'  - {name}: {url}')
    return success, failed


if __name__ == '__main__':
    outdir = sys.argv[1] if len(sys.argv) > 1 else None
    download_all(outdir)
