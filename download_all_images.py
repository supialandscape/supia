"""전체 항목 이미지 일괄 다운로드 - Wikipedia + Commons 카테고리 방식"""
import sys
sys.path.insert(0, "C:/project")
from image_fetcher import ITEM_MAP, _cached_images, get_images_for_item

total   = len(ITEM_MAP)
done    = skipped = failed = 0

for i, name in enumerate(ITEM_MAP, 1):
    _, cat = ITEM_MAP[name]
    cached = _cached_images(cat, name)
    if len(cached) >= 5:
        skipped += 1
        print(f"[{i}/{total}] SKIP  {name} ({len(cached)}장)")
        continue
    paths, _ = get_images_for_item(name, count=5)
    n = len(_cached_images(cat, name))
    if n > 0:
        done += 1
        print(f"[{i}/{total}] OK    {name} → {n}장", flush=True)
    else:
        failed += 1
        print(f"[{i}/{total}] FAIL  {name}", flush=True)

print(f"\n완료: 성공 {done} / 스킵 {skipped} / 실패 {failed}")
