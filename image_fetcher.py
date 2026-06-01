"""
이미지 검색·저장·표시 모듈 v3
소스: Wikipedia REST API (백과사전 대표 이미지) + Wikimedia Commons 카테고리
중복 방지: _url_registry.json 로 URL 레지스트리 관리
"""
import json
import time
import requests
import streamlit as st
from pathlib import Path
from urllib.parse import quote

BASE_IMAGE_DIR = Path(__file__).parent / "이미지"
URL_REGISTRY    = Path(__file__).parent / "_url_registry.json"
HEADERS = {"User-Agent": "JejuGardenKnowledgeApp/2.0 (educational; contact: supiaclean@gmail.com)"}

# ── 항목 → (Commons 카테고리, 로컬 폴더) ───────────────────
ITEM_MAP = {
    # 교목 상록
    "소나무":       ("Pinus densiflora",              "교목_상록"),
    "해송":         ("Pinus thunbergii",              "교목_상록"),
    "곰솔":         ("Pinus thunbergii",              "교목_상록"),
    "동백나무":     ("Camellia japonica",             "교목_상록"),
    "후박나무":     ("Machilus thunbergii",           "교목_상록"),
    "구실잣밤나무": ("Castanopsis sieboldii",         "교목_상록"),
    "녹나무":       ("Cinnamomum camphora",           "교목_상록"),
    "황칠나무":     ("Dendropanax morbifera",         "교목_상록"),
    "굴거리나무":   ("Daphniphyllum macropodum",      "교목_상록"),
    "가시나무":     ("Quercus salicina",              "교목_상록"),
    "종가시나무":   ("Quercus glauca",               "교목_상록"),
    "사철나무":     ("Euonymus japonicus",            "교목_상록"),
    "호랑가시나무": ("Ilex cornuta",                  "교목_상록"),
    "감귤나무":     ("Citrus unshiu",                "교목_상록"),
    "야자나무":     ("Arecaceae",                    "교목_상록"),
    "워싱턴야자":   ("Washingtonia robusta",          "교목_상록"),
    "당종려":       ("Trachycarpus fortunei",         "교목_상록"),
    "올리브나무":   ("Olea europaea",                "교목_상록"),
    "소철":         ("Cycas revoluta",               "교목_상록"),
    "아왜나무":     ("Viburnum odoratissimum",       "교목_상록"),
    "돈나무":       ("Pittosporum tobira",            "교목_상록"),
    "먼나무":       ("Ilex rotunda",                 "교목_상록"),
    "태산목":       ("Magnolia grandiflora",         "교목_상록"),
    # 교목 낙엽
    "왕벚나무":     ("Prunus serrulata",             "교목_낙엽"),
    "벚나무":       ("Prunus serrulata",             "교목_낙엽"),
    "팽나무":       ("Celtis sinensis",              "교목_낙엽"),
    "느티나무":     ("Zelkova serrata",              "교목_낙엽"),
    "단풍나무":     ("Acer palmatum",               "교목_낙엽"),
    "이팝나무":     ("Chionanthus retusus",          "교목_낙엽"),
    "산딸나무":     ("Cornus kousa",                "교목_낙엽"),
    "배롱나무":     ("Lagerstroemia indica",         "교목_낙엽"),
    "목련":         ("Magnolia kobus",              "교목_낙엽"),
    "백목련":       ("Magnolia denudata",            "교목_낙엽"),
    "자귀나무":     ("Albizia julibrissin",          "교목_낙엽"),
    "은행나무":     ("Ginkgo biloba",               "교목_낙엽"),
    "메타세쿼이아": ("Metasequoia glyptostroboides", "교목_낙엽"),
    "낙우송":       ("Taxodium distichum",           "교목_낙엽"),
    "회화나무":     ("Styphnolobium japonicum",      "교목_낙엽"),
    "층층나무":     ("Cornus controversa",           "교목_낙엽"),
    "때죽나무":     ("Japanese snowbell",            "교목_낙엽"),
    "팥배나무":     ("Sorbus alnifolia",            "교목_낙엽"),
    "자작나무":     ("Betula platyphylla",           "교목_낙엽"),
    "주목":         ("Taxus cuspidata",             "교목_낙엽"),
    # 관목
    "철쭉":         ("Rhododendron schlippenbachii", "관목"),
    "진달래":       ("Rhododendron mucronulatum",   "관목"),
    "영산홍":       ("Rhododendron indicum",        "관목"),
    "수국":         ("Hydrangea macrophylla",       "관목"),
    "장미":         ("Rosa",                       "관목"),
    "라일락":       ("Syringa vulgaris",            "관목"),
    "남천":         ("Nandina domestica",           "관목"),
    "무궁화":       ("Hibiscus syriacus",           "관목"),
    "협죽도":       ("Nerium oleander",             "관목"),
    "치자나무":     ("Gardenia jasminoides",        "관목"),
    "조팝나무":     ("Spiraea prunifolia",          "관목"),
    "회양목":       ("Buxus sinica",               "관목"),
    "피라칸사":     ("Pyracantha coccinea",         "관목"),
    "부겐빌레아":   ("Bougainvillea",              "관목"),
    "히비스커스":   ("Hibiscus rosa-sinensis",      "관목"),
    "꽝꽝나무":     ("Ilex crenata",               "관목"),
    "아벨리아":     ("Abelia grandiflora",          "관목"),
    "수크령":       ("Pennisetum alopecuroides",    "관목"),
    "핑크뮬리":     ("Muhlenbergia capillaris",     "관목"),
    # 지피·초화
    "맥문동":       ("Liriope muscari",             "지피_초화"),
    "수호초":       ("Pachysandra terminalis",      "지피_초화"),
    "라벤더":       ("Lavandula angustifolia",      "지피_초화"),
    "로즈마리":     ("Salvia rosmarinus",           "지피_초화"),
    "억새":         ("Miscanthus sinensis",         "지피_초화"),
    "수선화":       ("Narcissus",                  "지피_초화"),
    "은방울꽃":     ("Convallaria majalis",         "지피_초화"),
    "원추리":       ("Hemerocallis",               "지피_초화"),
    "비비추":       ("Hosta",                     "지피_초화"),
    "금계국":       ("Coreopsis tinctoria",         "지피_초화"),
    "루드베키아":   ("Rudbeckia hirta",            "지피_초화"),
    "아이비":       ("Hedera helix",               "지피_초화"),
    "담쟁이덩굴":   ("Parthenocissus tricuspidata", "지피_초화"),
    "잔디":         ("Zoysia japonica",            "지피_초화"),
    "들잔디":       ("Zoysia japonica",            "지피_초화"),
    "민트":         ("Mentha",                    "지피_초화"),
    "바질":         ("Ocimum basilicum",           "지피_초화"),
    "라벤더밭":     ("Lavandula angustifolia",      "지피_초화"),
    # 시설물 (Wikipedia 문서 제목)
    "파고라":       ("Pergola",                    "시설물"),
    "벤치":         ("Bench (furniture)",          "시설물"),
    "분수":         ("Fountain",                   "시설물"),
    "연못":         ("Pond",                       "시설물"),
    "데크":         ("Deck (building)",            "시설물"),
    "생울타리":     ("Hedge",                      "시설물"),
    "담장":         ("Brick wall",                "시설물"),
    "석가산":       ("Rock garden",               "시설물"),
    "징검돌":       ("Garden path",               "시설물"),
    "조명":         ("Garden lighting",           "시설물"),
    "볼라드":       ("Bollard",                   "시설물"),
    "계류":         ("Stream",                    "시설물"),
    "벽천":         ("Wall fountain",              "시설물"),
    "화단":         ("Flower garden",             "시설물"),
    "잔디밭":       ("Lawn",                      "시설물"),
    "돌담":         ("Dry stone wall",            "시설물"),
    # 포장재
    "투수콘":       ("Permeable paving",          "포장재"),
    "포장":         ("Cobblestone",              "포장재"),
    "판석":         ("Flagstone",               "포장재"),
    "자갈":         ("Gravel",                  "포장재"),
    "벽돌":         ("Brick",                   "포장재"),
    # 자재
    "현무암":       ("Basalt",                  "자재"),
    "화강암":       ("Granite",                 "자재"),
    "점판암":       ("Slate",                   "자재"),
    # 정원유형
    "옥상정원":     ("Green roof",              "정원유형"),
    "치유정원":     ("Therapeutic garden",       "정원유형"),
    "수경정원":     ("Water garden",            "정원유형"),
    "생태정원":     ("Wildlife garden",         "정원유형"),
    "영국식정원":   ("English garden",           "정원유형"),
    "일본식정원":   ("Japanese garden",         "정원유형"),
    "허브정원":     ("Herb garden",             "정원유형"),
    "암석정원":     ("Alpine garden",            "정원유형"),
}

# 식물류 학명 (Wikipedia 문서 = 학명)
PLANT_CATS = {
    "교목_상록", "교목_낙엽", "관목", "지피_초화"
}

# Wikipedia 제목과 Commons 카테고리 이름이 다를 때 오버라이드
# (Commons 카테고리는 보통 복수형)
COMMONS_CAT_OVERRIDE = {
    "때죽나무": "Styrax japonica",
    "담장":     "Brick walls",
    "징검돌":   "Stepping stones",
    "볼라드":   "Bollards",
    "벽천":     "Niche fountains",
    "파고라":   "Pergolas",
    "벤치":     "Garden benches",
    "분수":     "Fountains",
    "연못":     "Garden ponds",
    "데크":     "Garden decks",
    "생울타리": "Hedges",
    "석가산":   "Rock gardens",
    "조명":     "Garden lighting",
    "화단":     "Flower beds",
    "잔디밭":   "Lawns",
    "돌담":     "Dry stone walls",
    "투수콘":   "Permeable paving",
    "포장":     "Cobblestones",
    "판석":     "Flagstones",
    "자갈":     "Gravel",
    "벽돌":     "Bricks",
    "현무암":   "Basalt",
    "화강암":   "Granite",
    "점판암":   "Slate",
    "옥상정원": "Green roofs",
    "치유정원": "Therapeutic gardens",
    "수경정원": "Water gardens",
    "생태정원": "Wildlife gardens",
    "영국식정원": "English gardens",
    "일본식정원": "Japanese gardens",
    "허브정원": "Herb gardens",
    "암석정원": "Alpine gardens",
}


# ── URL 레지스트리 (중복 방지) ─────────────────────────────
def _load_registry() -> dict:
    if URL_REGISTRY.exists():
        try:
            return json.loads(URL_REGISTRY.read_text(encoding="utf-8"))
        except Exception:
            return {}
    return {}

def _save_registry(reg: dict):
    URL_REGISTRY.write_text(json.dumps(reg, ensure_ascii=False, indent=2), encoding="utf-8")

def _is_url_used(url: str, current_item: str, reg: dict) -> bool:
    owner = reg.get(url)
    return owner is not None and owner != current_item

def _register_url(url: str, item: str, reg: dict):
    reg[url] = item


# ── 로컬 캐시 ──────────────────────────────────────────────
def _img_dir(category: str, item_name: str) -> Path:
    d = BASE_IMAGE_DIR / category / item_name
    d.mkdir(parents=True, exist_ok=True)
    return d

def _cached_images(category: str, item_name: str) -> list[Path]:
    d = BASE_IMAGE_DIR / category / item_name
    if not d.exists():
        return []
    exts = {".jpg", ".jpeg", ".png", ".webp"}
    return sorted([f for f in d.iterdir() if f.suffix.lower() in exts])


# ── Wikipedia REST API ─────────────────────────────────────
def fetch_wikipedia_image(article_title: str) -> str:
    """Wikipedia 문서의 대표 이미지 URL 1개 반환."""
    slug = quote(article_title.replace(" ", "_"), safe="")
    for lang in ["en"]:
        try:
            r = requests.get(
                f"https://{lang}.wikipedia.org/api/rest_v1/page/summary/{slug}",
                timeout=12, headers=HEADERS,
            )
            if r.status_code != 200:
                continue
            data = r.json()
            src = (data.get("originalimage") or data.get("thumbnail") or {}).get("source", "")
            if src and not src.lower().endswith(".svg"):
                return src
        except Exception:
            pass
    return ""


# ── Wikimedia Commons 카테고리 ─────────────────────────────
def fetch_commons_category_images(category_name: str, count: int = 5) -> list[str]:
    """Commons Category:{category_name} 의 이미지 URL 목록 반환."""
    params = {
        "action": "query",
        "list": "categorymembers",
        "cmtitle": f"Category:{category_name}",
        "cmtype": "file",
        "cmlimit": str(count * 4),
        "format": "json",
    }
    try:
        r = requests.get("https://commons.wikimedia.org/w/api.php",
                         params=params, timeout=12, headers=HEADERS)
        members = r.json().get("query", {}).get("categorymembers", [])
    except Exception:
        return []

    file_titles = [
        m["title"] for m in members
        if not any(m["title"].lower().endswith(e) for e in (".svg", ".ogg", ".ogv", ".pdf", ".gif"))
    ]

    urls = []
    for title in file_titles:
        if len(urls) >= count:
            break
        try:
            r2 = requests.get(
                "https://commons.wikimedia.org/w/api.php",
                params={"action": "query", "titles": title, "prop": "imageinfo",
                        "iiprop": "url|mime|size", "iiurlwidth": "800", "format": "json"},
                timeout=10, headers=HEADERS,
            )
            for page in r2.json().get("query", {}).get("pages", {}).values():
                ii = page.get("imageinfo", [{}])[0]
                mime = ii.get("mime", "")
                if "image" not in mime or "svg" in mime:
                    continue
                size = ii.get("size", 0)
                if size < 5000:
                    continue
                thumb = ii.get("thumburl") or ii.get("url", "")
                if thumb:
                    urls.append(thumb)
            time.sleep(0.3)
        except Exception:
            pass
    return urls


# ── 다운로드 ───────────────────────────────────────────────
def _download_urls(item_name: str, category: str,
                   urls: list[str], reg: dict) -> list[Path]:
    d = _img_dir(category, item_name)
    existing = _cached_images(category, item_name)
    idx = len(existing) + 1
    saved = list(existing)

    for url in urls:
        if _is_url_used(url, item_name, reg):
            continue
        ext = url.split("?")[0].rsplit(".", 1)[-1].lower()
        if ext not in ("jpg", "jpeg", "png", "webp"):
            ext = "jpg"
        dest = d / f"{idx:02d}.{ext}"
        if dest.exists():
            _register_url(url, item_name, reg)
            saved.append(dest)
            idx += 1
            continue
        for attempt in range(3):
            try:
                time.sleep(0.4 + attempt * 0.5)
                r = requests.get(url, timeout=20, headers=HEADERS)
                if r.status_code == 429:
                    time.sleep(30)
                    continue
                if r.status_code == 200 and len(r.content) > 3000:
                    dest.write_bytes(r.content)
                    _register_url(url, item_name, reg)
                    saved.append(dest)
                    idx += 1
                break
            except Exception:
                time.sleep(1)
    return saved


# ── 메인 API ───────────────────────────────────────────────
def get_images_for_item(item_name: str, count: int = 5) -> tuple[list[Path], str]:
    """
    항목명 → (이미지 Path 목록, 카테고리).
    Wikipedia 대표 이미지 1장 + Commons 카테고리 추가 이미지.
    """
    if item_name not in ITEM_MAP:
        return [], ""

    wiki_title, folder_cat = ITEM_MAP[item_name]
    cached = _cached_images(folder_cat, item_name)
    if len(cached) >= count:
        return cached[:count], folder_cat

    reg = _load_registry()
    collected_urls: list[str] = []

    # 1) Wikipedia 대표 이미지
    main_url = fetch_wikipedia_image(wiki_title)
    if main_url and not _is_url_used(main_url, item_name, reg):
        collected_urls.append(main_url)

    # 2) Commons 카테고리 (오버라이드 → wiki_title 순서로 시도)
    if len(collected_urls) < count:
        cat_names = []
        if item_name in COMMONS_CAT_OVERRIDE:
            cat_names.append(COMMONS_CAT_OVERRIDE[item_name])
        if wiki_title not in cat_names:
            cat_names.append(wiki_title)
        for cat_name in cat_names:
            cat_urls = fetch_commons_category_images(cat_name, count * 2)
            for u in cat_urls:
                if u not in collected_urls and not _is_url_used(u, item_name, reg):
                    collected_urls.append(u)
                if len(collected_urls) >= count * 2:
                    break
            if len(collected_urls) >= count:
                break

    # 3) 다운로드
    if collected_urls:
        saved = _download_urls(item_name, folder_cat, collected_urls, reg)
        _save_registry(reg)
        return saved[:count], folder_cat

    _save_registry(reg)
    return cached[:count], folder_cat


# ── 앱 UI 헬퍼 ────────────────────────────────────────────
def find_items_in_content(content: str) -> list[str]:
    found, seen = [], set()
    for name in ITEM_MAP:
        if name in content and name not in seen:
            found.append(name)
            seen.add(name)
    return found


def inject_plant_links(content: str) -> str:
    names = sorted(ITEM_MAP.keys(), key=len, reverse=True)
    result = content
    placeholder_map = {}
    for i, name in enumerate(names):
        if name in result:
            ph = f"\x00P{i:04d}\x00"
            placeholder_map[ph] = (
                f'<a href="?plant={name}" '
                f'style="color:#2e7d32;font-weight:bold;text-decoration:none;'
                f'border-bottom:1px dotted #27ae60;cursor:pointer;" '
                f'title="📷 {name} 사진 보기">{name}</a>'
            )
            result = result.replace(name, ph)
    for ph, html in placeholder_map.items():
        result = result.replace(ph, html)
    return result
