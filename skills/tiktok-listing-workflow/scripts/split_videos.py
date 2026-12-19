"""Group user-verified TikTok video URLs without opening them."""
import argparse
import json
import re
import sys
from urllib.parse import urlsplit


def video_key(url):
    if re.search(r"\s|\\|[\x00-\x1f]", url) or url.count("://") != 1:
        raise ValueError("每行应只有一个完整的视频链接")
    uri = urlsplit(url)
    host = uri.netloc.lower()
    if uri.scheme != "https":
        raise ValueError("仅支持 HTTPS 链接")
    path = uri.path.rstrip("/")
    if host in {"www.tiktok.com", "tiktok.com", "m.tiktok.com"}:
        video = re.fullmatch(r"/@[^/]+/video/([0-9]+)", path)
        if video:
            return ("video", video.group(1))
        if re.fullmatch(r"/t/[A-Za-z0-9_-]+", path):
            return ("short", path.rsplit("/", 1)[-1])
    if host in {"vm.tiktok.com", "vt.tiktok.com"} and re.fullmatch(r"/[A-Za-z0-9_-]+", path):
        return ("short", path[1:])
    raise ValueError("请检查链接类型，排除商品页、供应商页或不支持的格式")


def split(lines, ordinary=None):
    urls = []
    seen = {}
    for i, line in enumerate(lines, 1):
        url = line.strip()
        if not url:
            continue
        try:
            key = video_key(url)
        except ValueError as exc:
            raise ValueError(f"第 {i} 行链接待核实") from exc
        if key in seen:
            raise ValueError(f"第 {seen[key]} 行和第 {i} 行疑似重复")
        seen[key] = i
        urls.append(url)
    total = len(urls)
    if not total:
        raise ValueError("没有视频，请留空并提示缺失")
    if ordinary is None:
        if total > 8:
            raise ValueError("超过 8 条，请确认容量和普通素材数量")
        ordinary = total if total <= 5 else (total + 1) // 2
    if not 1 <= ordinary <= total:
        raise ValueError("普通素材数量应在 1 和总数之间")
    return {"ordinary": urls[:ordinary], "flexible": urls[ordinary:],
            "short_links_to_verify": sum(key[0] == "short" for key in seen)}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--ordinary", type=int, help="Number of leading ordinary videos")
    args = parser.parse_args()
    try:
        result = split(sys.stdin, args.ordinary)
    except ValueError as exc:
        parser.error(str(exc))
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
