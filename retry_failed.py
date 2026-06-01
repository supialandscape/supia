"""실패한 항목 재시도 - 레지스트리 초기화 후 재다운로드"""
import sys, json, shutil
sys.path.insert(0, "C:/project")

# 재시도 대상: 다운로드 실패 항목 (0장)
RETRY_ITEMS = [
    "때죽나무",   # Styrax japonica - likely network error
    "담장",       # changed: Garden wall → Brick wall
    "징검돌",     # changed: Stepping stone → Garden path
    "볼라드",     # Bollard - likely network error
    "벽천",       # changed: Fountain(dup) → Wall fountain
    "치유정원",   # changed: Healing garden → Therapeutic garden
    "영국식정원", # changed: English country house garden → English garden
    "암석정원",   # changed: Rock garden(dup) → Alpine garden
]

from image_fetcher import ITEM_MAP, _cached_images, get_images_for_item, URL_REGISTRY, BASE_IMAGE_DIR
import json

# 레지스트리에서 해당 항목의 URL 제거 + 폴더 초기화
if URL_REGISTRY.exists():
    reg = json.loads(URL_REGISTRY.read_text(encoding="utf-8"))
    # 해당 item이 owner인 URL 제거
    to_remove = [url for url, owner in reg.items() if owner in RETRY_ITEMS]
    for url in to_remove:
        del reg[url]
    URL_REGISTRY.write_text(json.dumps(reg, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"레지스트리에서 {len(to_remove)}개 URL 제거 완료")

# 폴더 삭제 후 재다운로드
for name in RETRY_ITEMS:
    if name not in ITEM_MAP:
        print(f"[SKIP] {name} - ITEM_MAP에 없음")
        continue
    _, cat = ITEM_MAP[name]
    folder = BASE_IMAGE_DIR / cat / name
    if folder.exists():
        shutil.rmtree(folder)
        print(f"폴더 초기화: {folder}")

print("\n=== 재다운로드 시작 ===\n")

total = len(RETRY_ITEMS)
success = failed = 0
for i, name in enumerate(RETRY_ITEMS, 1):
    if name not in ITEM_MAP:
        continue
    _, cat = ITEM_MAP[name]
    paths, _ = get_images_for_item(name, count=5)
    n = len(paths)
    if n > 0:
        success += 1
        print(f"[{i}/{total}] OK    {name} → {n}장")
    else:
        failed += 1
        print(f"[{i}/{total}] FAIL  {name}")

print(f"\n완료: 성공 {success} / 실패 {failed}")
