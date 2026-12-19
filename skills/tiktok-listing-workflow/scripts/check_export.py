"""Verify a local Dianxiaomi Shopify XLSX against explicit TikTok product IDs."""
import argparse
import json
import re
import sys
from pathlib import Path
from urllib.parse import urlsplit
from zipfile import BadZipFile, ZipFile

try:
    from openpyxl import load_workbook
except ImportError:
    print("需要 openpyxl 3.1.x，请参阅 references/checks.md", file=sys.stderr)
    raise SystemExit(2)


def product_id(value):
    if re.search(r"\s|\\|[\x00-\x1f]", value) or value.lower().count("://") != 1:
        return None
    uri = urlsplit(value)
    if uri.scheme != "https" or uri.netloc.lower() not in {
        "tiktok.com", "www.tiktok.com", "shop.tiktok.com", "m.tiktok.com"
    }:
        return None
    match = re.fullmatch(
        r"/(?:view/product|(?:[a-z]{2}/)?(?:shop/)?pdp(?:/[^/]+)?)/([0-9]+)/?",
        uri.path
    )
    return match.group(1) if match else None


def clean(value, row, key=""):
    if value is None:
        return ""
    if key in {"SPU", "SKU"} and not isinstance(value, str):
        if type(value) is not int or abs(value) >= 10**15:
            raise ValueError(f"第 {row} 行 {key} 可能丢失精度，请核对原始文本编号")
    return str(value).strip()


def heading(value):
    return re.sub(r"\s+|[（(].*?[）)]", "", str(value or ""))


def inspect_book(path, expected, skus=None):
    path = Path(path)
    if path.suffix.lower() != ".xlsx" or not path.is_file() or not path.stat().st_size:
        raise ValueError("需指定已完成下载的非空 .xlsx 文件")
    with ZipFile(path) as archive:
        if sum(entry.file_size for entry in archive.infolist()) > 128 * 1024 * 1024:
            raise ValueError("文件解压后超过 128 MiB，请分批核验")
        if any(name.endswith("vbaProject.bin") for name in archive.namelist()):
            raise ValueError("不支持含宏的文件")
    book = load_workbook(path, read_only=True, data_only=False, keep_links=False)
    try:
        result = None
        for sheet in book.worksheets:
            sheet.reset_dimensions()
            rows = enumerate(sheet.iter_rows(), 1)
            start = next(((i, r) for i, r in rows if any(c.value is not None for c in r)), None)
            if start is None:
                continue
            if result is not None:
                raise ValueError("存在多个非空工作表，请复核导出范围")
            result = parse_rows(start[1], rows)
        if not result:
            raise ValueError("没有商品记录")
    finally:
        book.close()
    if set(result) != set(expected):
        raise ValueError("商品 ID 集合不一致，请检查漏选、多选或文件取错")
    actual = [v["sku"] for item in result.values() for v in item["variants"]]
    if skus is not None and (len(actual) != len(skus) or set(actual) != set(skus)):
        raise ValueError("SKU 集合或数量不一致，请核对规格与件数")
    return {"product_count": len(result), "variant_count": len(actual),
            "sku_set_checked": skus is not None, "products": result}


def parse_rows(header, rows):
    names = [heading(c.value) for c in header]
    sources = [key for key in names if re.fullmatch(r"来源\d*", key)]
    required = {"SPU", "SKU", "产品标题", "价格"}
    if not sources or not required.issubset(names):
        raise ValueError("表头不匹配，请检查店小秘导出模板")
    nonempty = [name for name in names if name]
    if len(set(nonempty)) != len(nonempty):
        raise ValueError("存在重复表头")
    options = [key for key in names if re.fullmatch(r"变种属性值\d+", key)]
    if {k.replace("属性值", "主题") for k in options} != {k for k in names if re.fullmatch(r"变种主题\d+", k)}:
        raise ValueError("变种主题和属性列未配对")
    products, by_spu, seen_sku = {}, {}, set()
    for i, cells in rows:
        if all(c.value is None for c in cells):
            continue
        if any(c.data_type in {"f", "e"} for c in cells):
            raise ValueError(f"第 {i} 行含公式或错误值，请先核实")
        row = {k: clean(c.value, i, k) for k, c in zip(names, cells) if k}
        spu, sku = row.get("SPU"), row.get("SKU")
        if not spu or not sku or sku in seen_sku:
            raise ValueError(f"第 {i} 行缺少 SPU、SKU 或存在重复 SKU")
        seen_sku.add(sku)
        links = [row[k] for k in sources if row.get(k)]
        try:
            ids = {product_id(url) for url in links}
        except ValueError as exc:
            raise ValueError(f"第 {i} 行商品链接格式异常") from exc
        if None in ids or len(ids) > 1:
            raise ValueError(f"第 {i} 行商品来源不明确，请核对跳转后的商品 ID")
        pid = next(iter(ids), by_spu.get(spu))
        if not pid or by_spu.setdefault(spu, pid) != pid:
            raise ValueError(f"第 {i} 行来源缺失或同一 SPU 指向多个商品")
        title = row.get("产品标题", "")
        product = products.setdefault(pid, {"spu": spu, "title": title, "variants": []})
        if product["spu"] != spu or not product["title"] or (title and title != product["title"]):
            raise ValueError(f"第 {i} 行同一商品的 SPU 或标题存在疑问")
        attributes = []
        for key in options:
            label, value = row.get(key.replace("属性值", "主题"), ""), row.get(key, "")
            if bool(label) != bool(value):
                raise ValueError(f"第 {i} 行规格名或属性缺失")
            if label:
                attributes.append([label, value])
        product["variants"].append({"sku": sku, "options": attributes,
                                    "collected_price": row.get("价格", "")})
    return products


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("file", type=Path)
    parser.add_argument("--product-id", action="append", required=True)
    parser.add_argument("--sku", action="append")
    args = parser.parse_args()
    try:
        result = inspect_book(args.file, args.product_id, args.sku)
    except ValueError as exc:
        parser.error(str(exc))
    except (OSError, BadZipFile, KeyError):
        parser.error("无法读取完整工作簿，请检查文件和下载状态")
    except Exception:
        parser.error("无法解析工作簿，请用只读表格工具核验")
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
