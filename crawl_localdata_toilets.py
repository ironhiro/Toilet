
# -*- coding: utf-8 -*-
"""
Auto-download Excel for each region on localdata.go.kr (공중화장실) and convert to merged JSON.

Prereqs
-------
pip install selenium webdriver-manager pandas openpyxl requests

Usage
-----
python crawl_localdata_toilets.py --out C:\toilet-project\out\toilets.json --download-dir C:\toilet-project\downloads
# Optional: only run download or only convert
python crawl_localdata_toilets.py --download-only --download-dir C:\toilet-project\downloads
python crawl_localdata_toilets.py --convert-only --in-dir C:\toilet-project\downloads --out C:\toilet-project\out\toilets.json

Notes
-----
- Site: https://www.localdata.go.kr/lif/lifeCtacDataView.do?opnEtcSvcId=12_04_01_E
- The page may change. Adjust selectors in SELECTORS section if needed.
- Downloads are XLSX. We rename each as "<index>_<region>.xlsx".
"""

import argparse, os, sys, time, re, json, math, hashlib
from pathlib import Path
from typing import List, Dict, Any, Optional

import pandas as pd

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.support.ui import Select

URL = "https://www.localdata.go.kr/lif/lifeCtacDataView.do?opnEtcSvcId=12_04_01_E"

# ---------- SELECTORS (adjust if site updates) ----------
SELECTORS = {
    # 1) native <select title="시도선택">
    "sido_select": (By.CSS_SELECTOR, 'select[title="시도선택"]'),
    # 2) 검색 버튼 (일반 텍스트 또는 아이콘 버튼)
    "search_btn_candidates": [
        (By.CSS_SELECTOR, 'button[title="검색"]'),
        (By.XPATH, '//button[contains(., "검색")]'),
        (By.XPATH, '//*[self::a or self::button][contains(., "검색")]'),
    ],
    # 3) Excel 버튼 (초록색 EXCEL 또는 이미지/아이콘)
    "excel_btn_candidates": [
        (By.CSS_SELECTOR, '#download-btn-area-on'),
        (By.XPATH, '//*[self::a or self::button][contains(translate(., "excel", "EXCEL"), "EXCEL")]'),
        (By.XPATH, '//img[contains(@alt, "EXCEL")]/ancestor::*[self::a or self::button]'),
    ],
    # 4) Result grid ready condition (optional): look for total count or table body
    "result_ready_candidates": [
        (By.CSS_SELECTOR, '.tbl, .table, table tbody tr'),
        (By.XPATH, '//table//tr'),
        (By.XPATH, '//*[contains(text(), "검색결과") or contains(text(), "개")]'),
    ]
}

# ---------- Data conversion helpers (same mapping as previous scripts) ----------
BOOL_TRUE = {"y","yes","true","1","t","o","ok","가능","유","있음","예","사용","사용가능","사용 가능","가능함","운영","운영중","운영 중"}
BOOL_FALSE = {"n","no","false","0","f","x","불가","무","없음","아니오","사용불가","사용 불가","미운영","휴무","중지"}

ALIASES = {
    "region": ["시도명","시도","시·도","광역시도", "시도코드", "지역(시도)"],
    "sigungu": ["시군구명","시군구","시·군·구","시군구 코드","지역(시군구)"],
    "id": ["관리번호","관리ID","시설관리번호","화장실ID","화장실 식별번호"],
    "name": ["화장실명","명칭","시설명"],
    "addr_road": ["소재지도로명주소","도로명주소","소재지 도로명주소"],
    "addr_jibun": ["소재지지번주소","지번주소","소재지 지번주소"],
    "phone": ["전화번호","연락처"],
    "lat": ["위도","LAT","Latitude"],
    "lng": ["경도","LON","Longitude","Long"],
    "open_hours": ["개방시간","이용시간","운영시간","개방시간 설명"],
    "male_wc": ["남성용화장실여부","남자화장실여부","남성화장실여부","남자용 화장실 여부"],
    "female_wc": ["여성용화장실여부","여자화장실여부","여성화장실여부","여자용 화장실 여부"],
    "diaper": ["기저귀교환대유무","기저귀교환대 여부","기저귀 교환대 유무"],
    "wheelchair": ["장애인용시설설치여부","장애인시설유무","장애인 이용 가능 여부","장애인 편의시설 여부"],
}

def norm_str(x):
    if pd.isna(x):
        return None
    s = str(x).strip()
    return s if s else None

def norm_bool(x):
    if x is None or (isinstance(x, float) and math.isnan(x)):
        return None
    s = str(x).strip().lower()
    s = re.sub(r"[()\[\]\s]", "", s)
    if s in BOOL_TRUE:
        return True
    if s in BOOL_FALSE:
        return False
    try:
        v = float(s)
        if v == 1: return True
        if v == 0: return False
    except:
        pass
    if s in {"y","t"}: return True
    if s in {"n","f"}: return False
    return None

def find_col(cols, candidates):
    for c in candidates:
        if c in cols:
            return c
    for c in candidates:
        for col in cols:
            if c.replace(" ","") in col.replace(" ",""):
                return col
    return None

def compose_address(road, jibun):
    if road and jibun:
        if road != jibun:
            return f"{road} ({jibun})"
        return road
    return road or jibun

def row_hash(d):
    s = json.dumps(d, ensure_ascii=False, sort_keys=True)
    return hashlib.sha1(s.encode("utf-8")).hexdigest()

def coerce_float(x):
    if x is None or (isinstance(x, float) and math.isnan(x)):
        return None
    try:
        return float(str(x).strip())
    except:
        return None

def transform_df(df: pd.DataFrame) -> list:
    cols = [str(c).strip() for c in df.columns]
    get = {}
    for key, cand in ALIASES.items():
        get[key] = find_col(cols, cand)

    out = []
    for _, r in df.iterrows():
        name = norm_str(r[get["name"]]) if get["name"] else None
        lat = coerce_float(r[get["lat"]]) if get["lat"] else None
        lng = coerce_float(r[get["lng"]]) if get["lng"] else None
        # allow missing lat/lng (we won't geocode here; user may run geocoder later)
        if not name:
            continue

        addr = compose_address(
            norm_str(r[get["addr_road"]]) if get["addr_road"] else None,
            norm_str(r[get["addr_jibun"]]) if get["addr_jibun"] else None,
        )
        item = {
            "source_region": norm_str(r[get["region"]]) if get["region"] else None,
            "source_sigungu": norm_str(r[get["sigungu"]]) if get["sigungu"] else None,
            "source_row_id": norm_str(r[get["id"]]) if get["id"] else None,
            "name": name,
            "address": addr,
            "phone": norm_str(r[get["phone"]]) if get["phone"] else None,
            "open_hours": norm_str(r[get["open_hours"]]) if get["open_hours"] else None,
            "male_wc": norm_bool(r[get["male_wc"]]) if get["male_wc"] else None,
            "female_wc": norm_bool(r[get["female_wc"]]) if get["female_wc"] else None,
            "diaper_table": norm_bool(r[get["diaper"]]) if get["diaper"] else None,
            "wheelchair_access": norm_bool(r[get["wheelchair"]]) if get["wheelchair"] else None,
            "lat": lat,
            "lng": lng,
        }
        item["data_hash"] = row_hash(item)
        out.append(item)
    return out

def convert_xlsx_folder_to_json(in_dir: Path, out_json: Path) -> int:
    all_rows = []
    for x in sorted(in_dir.glob("*.xlsx")):
        try:
            df = pd.read_excel(x, dtype=str, engine="openpyxl")
            rows = transform_df(df)
            all_rows.extend(rows)
        except Exception as e:
            print(f"[WARN] Failed to parse {x.name}: {e}")
    # de-duplicate by (name, lat, lng) with ~6dp
    seen = set()
    uniq = []
    for it in all_rows:
        lat = it.get("lat")
        lng = it.get("lng")
        if lat is not None and lng is not None:
            key = (it["name"], f"{float(lat):.6f}", f"{float(lng):.6f}")
        else:
            key = (it["name"], it.get("address") or "")
        if key in seen: 
            continue
        seen.add(key)
        uniq.append(it)
    out_json.parent.mkdir(parents=True, exist_ok=True)
    with open(out_json, "w", encoding="utf-8") as f:
        json.dump(uniq, f, ensure_ascii=False, indent=2)
    print(f"[OK] Wrote {len(uniq)} records to {out_json}")
    return len(uniq)

def robust_click(driver, candidates):
    for by, sel in candidates:
        try:
            el = WebDriverWait(driver, 10).until(EC.element_to_be_clickable((by, sel)))
            driver.execute_script("arguments[0].scrollIntoView({block:'center'});", el)
            el.click()
            return True
        except Exception:
            continue
    return False

def wait_result_ready(driver):
    for by, sel in SELECTORS["result_ready_candidates"]:
        try:
            WebDriverWait(driver, 10).until(EC.presence_of_element_located((by, sel)))
            return True
        except Exception:
            continue
    # fallback small wait
    time.sleep(2)
    return True

def get_sido_options(driver) -> List[str]:
    # Try native select
    try:
        sel_el = WebDriverWait(driver, 10).until(EC.presence_of_element_located(SELECTORS["sido_select"]))
        sel = Select(sel_el)
        texts = [opt.text.strip() for opt in sel.options if opt.get_attribute("value") and opt.text.strip()]
        return texts
    except Exception as e:
        # Fallback: custom dropdown (not implemented generically)
        raise RuntimeError("시도선택 select를 찾지 못했습니다. SELECTORS를 점검하세요.")

def set_sido(driver, value_text: str) -> bool:
    try:
        sel_el = WebDriverWait(driver, 10).until(EC.presence_of_element_located(SELECTORS["sido_select"]))
        sel = Select(sel_el)
        sel.select_by_visible_text(value_text)
        return True
    except Exception:
        return False

def run_download(download_dir: Path, start_index: int = 0, end_index: Optional[int] = None):
    chrome_options = Options()
    chrome_options.add_argument("--start-maximized")
    # Set download prefs
    prefs = {
        "download.default_directory": str(download_dir.resolve()),
        "download.prompt_for_download": False,
        "download.directory_upgrade": True,
        "safebrowsing.enabled": True
    }
    chrome_options.add_experimental_option("prefs", prefs)
    service = Service(ChromeDriverManager().install())
    driver = webdriver.Chrome(service=service, options=chrome_options)

    try:
        driver.get(URL)
        # allow page scripts to init
        time.sleep(1.5)

        # collect regions
        regions = get_sido_options(driver)
        print(f"[INFO] Found {len(regions)} regions: {regions}")

        if end_index is None:
            end_index = len(regions) - 1

        for idx, region in enumerate(regions):
            if idx < start_index or idx > end_index:
                continue
            print(f"[{idx+1}/{len(regions)}] {region} ...")

            if not set_sido(driver, region):
                print(f"[WARN] Failed to set region: {region}")
                continue

            # click search
            if not robust_click(driver, SELECTORS["search_btn_candidates"]):
                print("[WARN] Could not find '검색' button")
                continue
            wait_result_ready(driver)

            # click excel
            if not robust_click(driver, SELECTORS["excel_btn_candidates"]):
                print("[WARN] Could not find 'EXCEL' button")
                continue

            # wait for download (simple heuristic: watch *.crdownload)
            before = set(download_dir.glob("*.xlsx"))
            for _ in range(60):
                time.sleep(1.0)
                part = list(download_dir.glob("*.crdownload"))
                after = set(download_dir.glob("*.xlsx"))
                if not part and len(after) > len(before):
                    break

            # rename the most recent xlsx to include region
            latest = max(download_dir.glob("*.xlsx"), key=lambda p: p.stat().st_mtime, default=None)
            if latest:
                safe_region = re.sub(r"[^\w가-힣]+", "_", region)
                new_name = f"{idx:02d}_{safe_region}.xlsx"
                target = latest.with_name(new_name)
                try:
                    latest.replace(target)
                    print(f"    -> saved {target.name}")
                except Exception:
                    print(f"    -> downloaded {latest.name} (rename failed)")

    finally:
        driver.quit()

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--download-dir", default=str(Path.cwd() / "downloads"))
    ap.add_argument("--out", default=str(Path.cwd() / "toilets.json"))
    ap.add_argument("--in-dir", default=None, help="If provided with --convert-only, read xlsx from here")
    ap.add_argument("--start-index", type=int, default=0, help="Start region index")
    ap.add_argument("--end-index", type=int, default=None, help="End region index (inclusive)")
    ap.add_argument("--download-only", action="store_true")
    ap.add_argument("--convert-only", action="store_true")
    args = ap.parse_args()

    download_dir = Path(args.download_dir)
    download_dir.mkdir(parents=True, exist_ok=True)

    if not args.convert_only:
        run_download(download_dir, start_index=args.start_index, end_index=args.end_index)

    if not args.download_only:
        in_dir = Path(args.in_dir) if args.in_dir else download_dir
        out_json = Path(args.out)
        convert_xlsx_folder_to_json(in_dir, out_json)

if __name__ == "__main__":
    main()
