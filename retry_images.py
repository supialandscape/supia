"""0장 항목을 get_images_for_item으로 직접 재시도."""
import sys, time
sys.path.insert(0, "C:/project")
from image_fetcher import ITEM_MAP, _cached_images, get_images_for_item

done = failed = skipped = 0
total = len(ITEM_MAP)

for i, (name, (query, category)) in enumerate(ITEM_MAP.items(), 1):
    cached = _cached_images(category, name)
    if len(cached) >= 1:
        skipped += 1
        continue
    time.sleep(0.8)
    paths, cat = get_images_for_item(name, count=5)
    count = len(_cached_images(category, name))
    if count > 0:
        done += 1
        print(f"[{i}/{total}] OK    {name} → {count}장", flush=True)
    else:
        failed += 1
        print(f"[{i}/{total}] FAIL  {name} ({query})", flush=True)

print(f"\n완료: 성공 {done}건 / 스킵 {skipped}건 / 실패 {failed}건")
