"""用独立的 PDFium 引擎逐页核对分卷。运行示例见 docs/BUILD.md。"""
import argparse
import hashlib
import re
from pathlib import Path

import pypdfium2 as pdfium


def fingerprint(document, index):
    page = document[index]
    try:
        image = page.render(scale=2, draw_annots=True, may_draw_forms=False)
        try:
            return (
                page.get_size(), page.get_rotation(), image.width, image.height,
                hashlib.sha256(image.buffer).digest(),
            )
        finally:
            image.close()
    finally:
        page.close()


def verify(original, folder, require_all=False):
    paths = sorted(folder.glob("*.pdf"))
    if not paths:
        raise ValueError("所选目录没有 PDF 分卷。")
    seen = set()
    total = 0
    errors = []
    with pdfium.PdfDocument(original) as ref:
        for path in paths:
            where = re.match(r"^\d+\s*·\s*p(\d+)(?:-(\d+))?(?:\s|$)", path.stem)
            if not where:
                raise ValueError(f"无法从文件名确定页码范围 {path.name}")
            start = int(where[1])
            end = int(where[2] or where[1])
            if not 1 <= start <= end <= len(ref):
                raise ValueError(f"范围无效 {path.name}")
            with pdfium.PdfDocument(path) as part:
                if len(part) != end - start + 1:
                    raise ValueError(f"页数不符 {path.name}")
                for i in range(len(part)):
                    current = start + i
                    if fingerprint(ref, current - 1) != fingerprint(part, i):
                        errors.append((path.name, current))
                    seen.add(current)
                    total += 1
        missing = sorted(set(range(1, len(ref) + 1)) - seen)
    print(f"分卷 {len(paths)} 份，核对 {total} 页，覆盖 {len(seen)} 个原页，差异 {len(errors)} 页。")
    for name, page in errors:
        print(f"{name} 与原稿物理第 {page} 页存在差异。")
    if require_all and missing:
        print("未覆盖的原页", missing)
    return 1 if errors or (require_all and missing) else 0


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("original", type=Path, help="与分卷处理方式相同的整份 PDF")
    parser.add_argument("folder", type=Path, help="程序生成的单次拆分结果目录")
    parser.add_argument("--require-all", action="store_true", help="要求覆盖整份 PDF")
    args = parser.parse_args()
    raise SystemExit(verify(args.original, args.folder, args.require_all))
