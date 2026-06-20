#!/usr/bin/env python3
"""
Universal Product Scraper — Web Interface
يدعم: Shopify, WooCommerce, وأي موقع عام
افتح المتصفح على: http://localhost:8080
"""

from flask import Flask, render_template_string, request, Response, send_file, jsonify
import threading, queue, os, json, zipfile, time, re
import html as html_module
from pathlib import Path
from urllib.parse import urlparse, urljoin, urldefrag
import requests as req_lib
import cloudscraper
from bs4 import BeautifulSoup
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

app = Flask(__name__)

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "ar,en;q=0.9",
}
JOBS = {}
_SCRAPER = cloudscraper.create_scraper(browser={"browser":"chrome","platform":"darwin","mobile":False})

HTML = """<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Qavanti — Store Scraper</title>
<style>
*{box-sizing:border-box;margin:0;padding:0}
body{font-family:'Segoe UI',Arial,sans-serif;background:#f0f5fb;color:#1a2e4a;min-height:100vh;direction:rtl}

/* ── Header ── */
.vh-header{text-align:center;background:#fff;border-bottom:3px solid #e2edf8;padding:18px 24px 16px;box-shadow:0 2px 12px #2a64aa12}
.vh-header-inner{display:flex;justify-content:center;align-items:center;max-width:920px;margin:0 auto 6px}
.logo-wrap{display:flex;align-items:center;gap:12px}
.logo-text{font-size:1.7rem;font-weight:700;color:#2d4fa1;letter-spacing:-.5px}
.vh-subtitle{color:#6a8fad;font-size:.9rem}

/* ── Main ── */
.vh-main{max-width:760px;margin:0 auto;padding:36px 20px 60px}

/* ── Card ── */
.card{background:#fff;border:1px solid #ddeaf5;border-radius:20px;padding:36px;box-shadow:0 2px 16px #2a64aa0f;margin-bottom:20px}
.card-title{font-size:1.1rem;font-weight:700;color:#1a2e4a;margin-bottom:4px}
.subtitle{color:#6a8fad;font-size:.88rem;margin-bottom:28px;line-height:1.6}
.field-lbl{font-size:.88rem;color:#6a8fad;display:block;margin-bottom:9px;font-weight:500}

/* ── Input row ── */
.input-row{display:flex;gap:10px;margin-bottom:20px}
input[type=text]{flex:1;background:#f5f9ff;border:1.5px solid #ddeaf5;border-radius:12px;padding:13px 16px;color:#1a2e4a;font-size:.95rem;outline:none;transition:border-color .2s,box-shadow .2s;direction:ltr;text-align:left;font-family:inherit}
input[type=text]:focus{background:#fff;border-color:#3a9dc8;box-shadow:0 0 0 3px #3a9dc81f}
input[type=text]::placeholder{color:#a0bcd0;text-align:right;direction:rtl}

/* ── Start button ── */
#startBtn{background:linear-gradient(135deg,#2d7fb5 0%,#2d4fa1 100%);color:#fff;border:none;border-radius:12px;padding:13px 26px;font-size:.95rem;font-weight:700;cursor:pointer;transition:opacity .2s,transform .1s,box-shadow .2s;white-space:nowrap;box-shadow:0 4px 16px #2d7fb559;font-family:inherit}
#startBtn:hover{opacity:.92;transform:translateY(-1px);box-shadow:0 6px 20px #2d7fb573}
#startBtn:active{transform:scale(.97)}
#startBtn:disabled{opacity:.5;cursor:not-allowed;transform:none;box-shadow:none}

/* ── Platform badge ── */
.platform-badge{display:none;padding:5px 14px;border-radius:20px;font-size:.8rem;font-weight:700;margin-bottom:18px}
.badge-shopify{background:#96bf48;color:#fff}.badge-woo{background:#7f54b3;color:#fff}.badge-generic{background:#d97706;color:#fff}

/* ── Option buttons ── */
.options-lbl{font-size:.88rem;color:#6a8fad;display:block;margin-bottom:12px;font-weight:500}
.options{display:flex;gap:10px;flex-wrap:wrap;margin-bottom:24px}
.opt{display:flex;align-items:center;gap:9px;background:#f5f9ff;border:1.5px solid #ddeaf5;border-radius:12px;padding:11px 20px;cursor:pointer;font-size:.9rem;color:#4a6a8a;transition:all .2s;user-select:none;font-weight:600}
.opt .icon{font-size:1.1rem}
.opt.checked{border-color:#2d7fb5;color:#2d4fa1;background:#eaf4ff;box-shadow:0 0 0 2px #2d7fb51a}
.opt:hover:not(.checked){border-color:#aac8e8;background:#f0f8ff}

/* ── Progress section ── */
#progress-section{display:none;margin-top:8px}
.progress-bar-wrap{background:#ddeaf5;border-radius:99px;width:100%;height:9px;overflow:hidden;margin-bottom:16px}
.progress-bar{height:100%;width:0%;background:linear-gradient(90deg,#5dc2e8,#2d4fa1);border-radius:99px;transition:width .4s ease}
#log{background:#f5f9ff;border:1.5px solid #ddeaf5;border-radius:12px;padding:14px 16px;font-family:'Courier New',monospace;font-size:.8rem;height:210px;overflow-y:auto;direction:ltr;text-align:left;color:#5a8ab0;line-height:1.65}
.log-ok{color:#2d7fb5;font-weight:600}.log-warn{color:#c07a00}.log-err{color:#c0392b}.log-info{color:#5a8ab0}

/* ── Stats ── */
#stats{display:none;grid-template-columns:repeat(auto-fit,minmax(140px,1fr));gap:12px;margin-top:22px}
.stat{background:#f5f9ff;border:1.5px solid #ddeaf5;border-radius:14px;padding:18px;text-align:center}
.stat .num{font-size:1.8rem;font-weight:800;color:#2d7fb5}
.stat .lbl{font-size:.73rem;color:#7a9abc;margin-top:5px;font-weight:500}

/* ── Download ── */
#dl-section{display:none;margin-top:22px;text-align:center}
.dl-btn{display:inline-flex;align-items:center;gap:10px;background:linear-gradient(135deg,#2d7fb5 0%,#2d4fa1 100%);color:#fff;text-decoration:none;border-radius:14px;padding:15px 40px;font-size:1rem;font-weight:700;transition:opacity .2s,transform .1s;box-shadow:0 4px 16px #2d7fb559;font-family:inherit}
.dl-btn:hover{opacity:.92;transform:translateY(-1px)}

/* ── Divider ── */
.divider{border:none;border-top:1.5px solid #e2edf8;margin:24px 0}

/* ── Footer ── */
.vh-footer{text-align:center;background:#fff;border-top:2px solid #e2edf8;padding:18px;margin-top:auto}
.vh-footer p{color:#8aaac0;font-size:.82rem}

@keyframes spin{to{transform:rotate(360deg)}}
.spinner{display:inline-block;width:14px;height:14px;border:2.5px solid #ffffff4d;border-top-color:#fff;border-radius:50%;animation:spin .7s linear infinite;vertical-align:middle;margin-right:8px}
</style>
</head>
<body>

<!-- ── Header ── -->
<header class="vh-header">
  <div class="vh-header-inner">
    <div class="logo-wrap">
      <svg width="44" height="44" viewBox="0 0 52 52" xmlns="http://www.w3.org/2000/svg">
        <polygon points="26,2 2,26 26,26"  fill="#1d3a7a"/>
        <polygon points="26,2 50,26 26,26" fill="#5ec4e8"/>
        <polygon points="2,26 26,50 26,26" fill="#2b6fad"/>
        <polygon points="50,26 26,50 26,26" fill="#2ba8d8"/>
      </svg>
      <span class="logo-text">Qavanti</span>
    </div>
  </div>
  <p class="vh-subtitle">استخرج بيانات أي متجر إلكتروني — Shopify · WooCommerce · وأكثر</p>
</header>

<!-- ── Main ── -->
<div class="vh-main">
  <div class="card">

    <label class="field-lbl">🔗 رابط المتجر / Store URL</label>
    <div class="input-row">
      <input type="text" id="url" placeholder="https://any-store.com"/>
      <button id="startBtn" onclick="startScrape()">ابدأ الاستخراج ⚡</button>
    </div>

    <div id="platform-badge" class="platform-badge"></div>

    <div class="options-lbl">📦 ماذا تريد أن تنزّل؟</div>
    <div class="options">
      <div class="opt checked" id="opt-excel">   <span class="icon">📊</span> ملف Excel</div>
      <div class="opt checked" id="opt-prod-img"><span class="icon">🖼️</span> صور المنتجات</div>
      <div class="opt checked" id="opt-ban-img"> <span class="icon">🎨</span> صور البانرات</div>
      <div class="opt checked" id="opt-zip">     <span class="icon">📁</span> تنزيل ZIP</div>
    </div>

    <div id="progress-section">
      <div class="progress-bar-wrap"><div class="progress-bar" id="pbar"></div></div>
      <div id="log"></div>
    </div>

    <div id="stats">
      <div class="stat"><div class="num" id="s-products">—</div><div class="lbl">منتج / Products</div></div>
      <div class="stat"><div class="num" id="s-collections">—</div><div class="lbl">تصنيف / Collections</div></div>
      <div class="stat"><div class="num" id="s-images">—</div><div class="lbl">صورة / Images</div></div>
      <div class="stat"><div class="num" id="s-banners">—</div><div class="lbl">بانر / Banners</div></div>
    </div>

    <div id="dl-section">
      <hr class="divider">
      <a id="dl-link" href="#" class="dl-btn">⬇️ تنزيل الملفات</a>
    </div>

  </div>
</div>

<!-- ── Footer ── -->
<footer class="vh-footer">
  <p>Qavanti — Store Data Extractor &nbsp;·&nbsp; يدعم Shopify و WooCommerce وأي متجر إلكتروني</p>
</footer>

<script>
document.querySelectorAll('.opt').forEach(function(el){
  el.addEventListener('click', function(){ el.classList.toggle('checked'); });
});
function log(msg,cls){
  cls=cls||'log-info';
  var b=document.getElementById('log');
  var l=document.createElement('div');l.className=cls;l.textContent=msg;
  b.appendChild(l);b.scrollTop=b.scrollHeight;
}
function setProgress(p){document.getElementById('pbar').style.width=p+'%';}
async function startScrape(){
  var url=document.getElementById('url').value.trim();
  if(!url){alert('أدخل رابط الموقع');return;}
  var dlImg=document.getElementById('opt-prod-img').classList.contains('checked');
  var dlBan=document.getElementById('opt-ban-img').classList.contains('checked');
  var mkZip=document.getElementById('opt-zip').classList.contains('checked');
  document.getElementById('log').innerHTML='';
  document.getElementById('progress-section').style.display='block';
  document.getElementById('stats').style.display='none';
  document.getElementById('dl-section').style.display='none';
  document.getElementById('platform-badge').style.display='none';
  document.getElementById('startBtn').disabled=true;
  document.getElementById('startBtn').innerHTML='<span class="spinner"></span>جاري الاستخراج...';
  setProgress(2);
  var resp=await fetch('/start',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({url:url,dl_images:dlImg,dl_banners:dlBan,make_zip:mkZip})});
  var data=await resp.json();
  var jobId=data.job_id;
  var evtSource=new EventSource('/progress/'+jobId);
  evtSource.onmessage=function(e){
    var msg=JSON.parse(e.data);
    if(msg.type==='platform'){
      var b=document.getElementById('platform-badge');
      b.textContent='🔍 '+msg.name;b.className='platform-badge badge-'+msg.cls;b.style.display='inline-block';
    }else if(msg.type==='log'){
      var cls=msg.level==='ok'?'log-ok':msg.level==='warn'?'log-warn':msg.level==='err'?'log-err':'log-info';
      log(msg.text,cls);if(msg.pct!==undefined)setProgress(msg.pct);
    }else if(msg.type==='done'){
      evtSource.close();setProgress(100);
      document.getElementById('startBtn').disabled=false;
      document.getElementById('startBtn').innerHTML='ابدأ الاستخراج ⚡';
      var st=msg.stats;
      document.getElementById('s-products').textContent=st.products;
      document.getElementById('s-collections').textContent=st.collections;
      document.getElementById('s-images').textContent=st.images;
      document.getElementById('s-banners').textContent=st.banners;
      document.getElementById('stats').style.display='grid';
      document.getElementById('dl-link').href='/download/'+jobId;
      document.getElementById('dl-link').textContent=msg.zip_ready?'⬇️ تنزيل ZIP':'⬇️ تنزيل Excel';
      document.getElementById('dl-section').style.display='block';
      log('✅ اكتمل!','log-ok');
    }else if(msg.type==='error'){
      evtSource.close();log('❌ '+msg.text,'log-err');
      document.getElementById('startBtn').disabled=false;
      document.getElementById('startBtn').innerHTML='ابدأ الاستخراج ⚡';
    }
  };
}
</script>
</body>
</html>"""

def clean_url(u):
    u=u.strip().rstrip("/")
    return ("https://"+u) if not u.startswith("http") else u

def safe_filename(name,max_len=80):
    name=re.sub(r'[\\/*?:"<>|]',"_",str(name)).strip(". ")
    return name[:max_len] or "file"

def strip_html(raw):
    if not raw: return ""
    text=re.sub(r"<[^>]+>"," ",raw)
    return re.sub(r"\s+"," ",html_module.unescape(text)).strip()

def safe_get(url,params=None,timeout=25):
    try:
        return _SCRAPER.get(url,headers=HEADERS,params=params,timeout=timeout)
    except Exception:
        try: return req_lib.get(url,headers=HEADERS,params=params,timeout=timeout)
        except: return None

def get_json(url,params=None):
    r=safe_get(url,params)
    if r and r.status_code==200:
        try: return r.json()
        except: pass
    return None

def get_soup(url):
    r=safe_get(url)
    if r and r.status_code==200:
        return BeautifulSoup(r.text,"lxml")
    return None

def get_img_src(tag):
    for attr in("data-large_image","data-src","data-original","data-lazy-src","src"):
        v=tag.get(attr,"")
        if v and "placeholder" not in v and "blank.gif" not in v and v.startswith("http"):
            return v
    return ""

def download_image(url,dest_path):
    if not url: return False
    if os.path.exists(dest_path): return True
    if url.startswith("//"): url="https:"+url
    try:
        r=_SCRAPER.get(url,headers=HEADERS,timeout=20,stream=True)
        if r.status_code!=200: return False
        os.makedirs(os.path.dirname(dest_path),exist_ok=True)
        with open(dest_path,"wb") as f:
            for chunk in r.iter_content(8192): f.write(chunk)
        return True
    except: return False

def abs_url(base,href):
    if not href: return ""
    href,_=urldefrag(href)
    return urljoin(base,href)

def detect_platform(base_url):
    from urllib.parse import urlparse
    host = urlparse(base_url).netloc.lower()
    if "nahdionline.com" in host: return "nahdi"
    d=get_json(f"{base_url}/products.json",{"limit":1})
    if d and "products" in d: return "shopify"
    r=safe_get(f"{base_url}/wp-json/")
    if r and r.status_code==200: return "woocommerce"
    r2=safe_get(f"{base_url}/shop")
    if r2 and r2.status_code==200 and "woocommerce" in r2.text.lower(): return "woocommerce"
    return "generic"

# ── Nahdi Online Scraper (Algolia-powered) ──────────────────────────────────
_NAHDI_ALGOLIA = {
    "app_id": "H9X4IH7M99",
    "api_key": "2bbce1340a1cab2ccebe0307b1310881",
    "index_ar": "prod_ar_products",
    "index_en": "prod_en_products",
}

def _nahdi_get_algolia_key(base_url):
    """Try to get a fresh Algolia key via Playwright; fall back to hardcoded."""
    try:
        from playwright.sync_api import sync_playwright
        key_holder = {"key": None, "app": None, "index": None}
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            page = browser.new_page()
            def on_resp(resp):
                if "algolia.net" in resp.url and resp.status == 200:
                    h = resp.request.headers
                    if not key_holder["key"]:
                        key_holder["key"]  = h.get("x-algolia-api-key","")
                        key_holder["app"]  = h.get("x-algolia-application-id","")
                    try:
                        body = resp.json()
                        if "results" in body and body["results"] and not key_holder["index"]:
                            key_holder["index"] = body["results"][0].get("index","")
                    except: pass
            page.on("response", on_resp)
            try:
                page.goto(base_url+"/ar-sa/", wait_until="domcontentloaded", timeout=12000)
                page.wait_for_timeout(3000)
            except: pass
            browser.close()
        if key_holder["key"]:
            return key_holder["app"], key_holder["key"], key_holder["index"] or _NAHDI_ALGOLIA["index_ar"]
    except: pass
    return _NAHDI_ALGOLIA["app_id"], _NAHDI_ALGOLIA["api_key"], _NAHDI_ALGOLIA["index_ar"]

def _nahdi_algolia_query(app_id, api_key, index, filters="", page_num=0, hits_per_page=200):
    headers = {
        "x-algolia-application-id": app_id,
        "x-algolia-api-key": api_key,
        "Content-Type": "application/json",
    }
    body = {
        "query": "", "filters": filters,
        "hitsPerPage": hits_per_page, "page": page_num,
        "attributesToRetrieve": [
            "sku","name","store_ar","store_en","price","gtin",
            "categories_without_path","categories_without_path_en",
            "image_url","thumbnail_url","manufacturer","imf_item_brand",
            "visibility_catalog","description","product_type_string",
        ],
    }
    r = safe_get.__func__(f"https://{app_id}-dsn.algolia.net/1/indexes/{index}/query") \
        if False else None
    # Use requests directly
    try:
        import requests as _r
        resp = _r.post(
            f"https://{app_id}-dsn.algolia.net/1/indexes/{index}/query",
            headers=headers, json=body, timeout=20
        )
        if resp.status_code == 200:
            return resp.json()
    except: pass
    return {}

def scrape_nahdi(base_url, emit):
    emit("  🔑 جلب مفاتيح Algolia API...", pct=4)
    app_id, api_key, index_ar = _nahdi_get_algolia_key(base_url)
    # Derive English index name
    index_en = index_ar.replace("_ar_", "_en_") if "_ar_" in index_ar else "prod_en_products"
    emit(f"  ✔ Index: {index_ar}", "ok", pct=7)

    # Get category IDs from site
    emit("  📂 جلب تصنيفات الموقع...", pct=9)
    cat_ids = []
    r = safe_get(base_url + "/ar-sa/categories/clp")
    if r and r.status_code == 200:
        cat_ids = list(set(re.findall(r"/plp/(\d+)", r.text)))
    if not cat_ids:
        cat_ids = ["all"]   # fallback: query all visible products
    emit(f"  ✔ {len(cat_ids)} تصنيف", "ok", pct=11)

    # Query Algolia: collect all hits keyed by SKU
    all_hits_ar, all_hits_en = {}, {}

    def fetch_category(cat_id, lang_index, store):
        filt = f"categoryIds:{cat_id}" if cat_id != "all" else "visibility_catalog:1"
        pg = 0
        while True:
            data = _nahdi_algolia_query(app_id, api_key, lang_index, filt, pg, 200)
            hits = data.get("hits", [])
            if not hits: break
            for h in hits:
                sku = str(h.get("sku", ""))
                if sku: store[sku] = h
            if pg >= data.get("nbPages", 1) - 1: break
            pg += 1; time.sleep(0.15)

    total_cats = len(cat_ids)
    for i, cat_id in enumerate(cat_ids):
        fetch_category(cat_id, index_ar, all_hits_ar)
        fetch_category(cat_id, index_en, all_hits_en)
        pct = 11 + int((i + 1) / max(total_cats, 1) * 36)
        if i % 5 == 0 or i == total_cats - 1:
            emit(f"  [{i+1}/{total_cats}] {len(all_hits_ar)} منتج", pct=pct)
        time.sleep(0.1)

    emit(f"  ✔ {len(all_hits_ar)} منتج فريد من Algolia", "ok", pct=48)

    products = []
    for sku, hit_ar in all_hits_ar.items():
        hit_en  = all_hits_en.get(sku, hit_ar)
        s_ar    = hit_ar.get("store_ar") or {}
        s_en    = hit_en.get("store_en") or hit_ar.get("store_en") or {}
        price_o = hit_ar.get("price") or {}
        sar     = (price_o.get("SAR") or {}) if isinstance(price_o, dict) else {}
        p_reg   = sar.get("default", "")
        p_sale  = sar.get("special_price", p_reg)
        cats_ar = hit_ar.get("categories_without_path") or []
        cats_en = (hit_en.get("categories_without_path_en") or
                   hit_ar.get("categories_without_path_en") or [])
        img     = hit_ar.get("image_url") or hit_ar.get("thumbnail_url") or ""
        brand   = (s_en.get("manufacturer") or hit_ar.get("imf_item_brand") or
                   hit_ar.get("manufacturer") or "")
        gtin    = str(hit_ar.get("gtin", "")).strip()
        desc_ar = strip_html(hit_ar.get("description", ""))
        desc_en = strip_html(hit_en.get("description", ""))
        products.append({
            "name_ar":    s_ar.get("name", hit_ar.get("name", "")),
            "name_en":    s_en.get("name", hit_en.get("name", hit_ar.get("name", ""))),
            "cat_ar":     " | ".join(cats_ar[:3]),
            "cat_en":     " | ".join(cats_en[:3]),
            "price_min":  p_sale,
            "price_max":  p_reg,
            "sku":        sku,
            "barcode":    gtin,
            "vendor":     brand,
            "type_ar":    hit_ar.get("product_type_string", ""),
            "type_en":    hit_en.get("product_type_string", hit_ar.get("product_type_string", "")),
            "desc_ar":    desc_ar,
            "desc_en":    desc_en,
            "tags":       "",
            "url":        f"{base_url}/ar-sa/pdp/{sku}",
            "main_image": img,
            "all_images": img,
        })

    col_images = []   # banners can be fetched separately
    emit(f"  ✔ تم بناء {len(products)} منتج", "ok", pct=50)
    return products, col_images

def shopify_fetch_all(base_url,endpoint,locale=""):
    prefix=f"/{locale}" if locale else ""
    items,page=[],1
    while True:
        d=get_json(f"{base_url}{prefix}/{endpoint}.json",{"limit":250,"page":page})
        if not d: break
        batch=d.get(endpoint,d.get(list(d.keys())[0],[]))
        if not batch: break
        items.extend(batch)
        if len(batch)<250: break
        page+=1
        time.sleep(0.3)
    return items

def shopify_col_products(base_url,handle):
    ids,page=[],1
    while True:
        d=get_json(f"{base_url}/collections/{handle}/products.json",{"limit":250,"page":page,"fields":"id"})
        if not d or not d.get("products"): break
        ids.extend(p["id"] for p in d["products"])
        if len(d["products"])<250: break
        page+=1
        time.sleep(0.3)
    return ids

def scrape_shopify(base_url,emit):
    emit("  جلب التصنيفات EN...",pct=5)
    cols_en=shopify_fetch_all(base_url,"collections","")
    cols_ar=shopify_fetch_all(base_url,"collections","ar")
    emit(f"  ✔ {len(cols_en)} تصنيف","ok",pct=10)
    emit("  جلب المنتجات EN...",pct=12)
    prods_en=shopify_fetch_all(base_url,"products","")
    emit(f"  ✔ {len(prods_en)} منتج EN","ok",pct=22)
    emit("  جلب المنتجات AR...",pct=24)
    prods_ar=shopify_fetch_all(base_url,"products","ar")
    emit(f"  ✔ {len(prods_ar)} منتج AR","ok",pct=32)
    emit("  ربط التصنيفات...",pct=34)
    prod_col_map={p["id"]:{"en":[],"ar":[]} for p in prods_en}
    ar_col_title={c.get("handle",""):c.get("title","") for c in cols_ar}
    for i,col in enumerate(cols_en):
        handle=col.get("handle",""); t_en=col.get("title",""); t_ar=ar_col_title.get(handle,t_en)
        ids=shopify_col_products(base_url,handle)
        for pid in ids:
            if pid in prod_col_map:
                prod_col_map[pid]["en"].append(t_en); prod_col_map[pid]["ar"].append(t_ar)
        emit(f"  [{i+1}/{len(cols_en)}] {t_en}",pct=34+int((i+1)/len(cols_en)*16))
    emit("  ✔ تم ربط التصنيفات","ok",pct=50)
    ar_by_handle={p.get("handle",""):p for p in prods_ar}
    products=[]
    for pe in prods_en:
        pa=ar_by_handle.get(pe.get("handle",""),{})
        variants=pe.get("variants",[])
        prices,skus,barcodes=[],[],[]
        for v in variants:
            try: prices.append(float(v.get("price",0) or 0))
            except: pass
            if v.get("sku"): skus.append(v["sku"])
            if v.get("barcode"): barcodes.append(v["barcode"])
        cd=prod_col_map.get(pe["id"],{"en":[],"ar":[]})
        images=pe.get("images",[])
        products.append({
            "name_ar":pa.get("title",""),"name_en":pe.get("title",""),
            "cat_ar":" | ".join(cd["ar"]) or pa.get("product_type",""),
            "cat_en":" | ".join(cd["en"]) or pe.get("product_type",""),
            "price_min":min(prices) if prices else "","price_max":max(prices) if prices else "",
            "sku":" | ".join(dict.fromkeys(skus)),"barcode":" | ".join(dict.fromkeys(barcodes)),
            "vendor":pe.get("vendor",""),
            "type_ar":pa.get("product_type",""),"type_en":pe.get("product_type",""),
            "desc_ar":strip_html(pa.get("body_html","")),"desc_en":strip_html(pe.get("body_html","")),
            "tags":", ".join(pe.get("tags",[])),
            "url":f"{base_url}/products/{pe.get('handle','')}",
            "main_image":images[0]["src"] if images else "",
            "all_images":" | ".join(img["src"] for img in images),
        })
    col_images=[]
    for c in cols_en:
        img_obj=c.get("image") or {}
        img_url=img_obj.get("src","") if isinstance(img_obj,dict) else ""
        t_en=c.get("title",""); t_ar=ar_col_title.get(c.get("handle",""),t_en)
        col_images.append({"title_ar":t_ar,"title_en":t_en,"handle":c.get("handle",""),"image":img_url})
    return products,col_images

def extract_jsonld_product(soup,page_url=""):
    for script in soup.find_all("script",type="application/ld+json"):
        try:
            data=json.loads(script.string or "")
            items=data if isinstance(data,list) else [data]
            for item in items:
                if item.get("@type")!="Product": continue
                offers=item.get("offers",{})
                if isinstance(offers,list): offers=offers[0] if offers else {}
                price=offers.get("price") or offers.get("lowPrice") or item.get("price","")
                try: price=float(str(price).replace(",",""))
                except: price=""
                imgs=item.get("image",[])
                if isinstance(imgs,str): imgs=[imgs]
                elif isinstance(imgs,dict): imgs=[imgs.get("url","")]
                imgs=[i for i in imgs if i]
                return {"name_ar":item.get("name",""),"name_en":item.get("name",""),
                    "cat_ar":item.get("category",""),"cat_en":item.get("category",""),
                    "price_min":price,"price_max":price,
                    "sku":item.get("sku","") or item.get("mpn",""),
                    "barcode":item.get("gtin","") or item.get("gtin13",""),
                    "vendor":item.get("brand",{}).get("name","") if isinstance(item.get("brand"),dict) else str(item.get("brand","")),
                    "type_ar":item.get("category",""),"type_en":item.get("category",""),
                    "desc_ar":strip_html(item.get("description","")),"desc_en":strip_html(item.get("description","")),
                    "tags":"","url":page_url,
                    "main_image":imgs[0] if imgs else "","all_images":" | ".join(imgs)}
        except: pass
    return None

def is_product_url(url,domain):
    path=urlparse(url).path.lower()
    return any(p in path for p in ["/product/","/products/","/p/","/item/","/items/","/goods/","/pd/","/detail/","/shop/product"])

def is_category_url(url,domain):
    path=urlparse(url).path.lower()
    return any(p in path for p in ["/category/","/categories/","/collections/","/collection/","/cat/","/shop/","/c/","/department/","/product-category/"])

def parse_sitemap_urls(xml_text,domain,product_only=True):
    urls=[]
    soup=BeautifulSoup(xml_text,"xml")
    for loc in soup.find_all("loc"):
        href=loc.get_text(strip=True)
        if not href: continue
        if product_only and not is_product_url(href,domain): continue
        urls.append(href)
    return urls

def try_sitemap(base_url,emit,domain):
    product_urls=[]
    for sm_path in ["/sitemap.xml","/sitemap_index.xml","/product-sitemap.xml","/sitemap-products.xml"]:
        r=safe_get(base_url+sm_path)
        if not r or r.status_code!=200: continue
        emit(f"  ✔ وجدنا sitemap: {sm_path}","ok")
        soup=BeautifulSoup(r.text,"xml")
        child_locs=[s.find("loc") for s in soup.find_all("sitemap")]
        child_locs=[c.get_text(strip=True) for c in child_locs if c]
        if child_locs:
            emit(f"  sitemap index — {len(child_locs)} sub-sitemaps",pct=9)
            for cloc in child_locs:
                cr=safe_get(cloc)
                if cr and cr.status_code==200:
                    product_urls.extend(parse_sitemap_urls(cr.text,domain,True))
        else:
            product_urls.extend(parse_sitemap_urls(r.text,domain,True))
        if product_urls: return list(dict.fromkeys(product_urls))
    return []

def crawl_for_products(base_url,emit,domain,max_products=500):
    product_urls,category_urls,visited=[],[],set()
    seeds=[base_url]+[base_url+s for s in ["/shop","/store","/products","/catalogue","/all"]]
    for seed in dict.fromkeys(seeds):
        if seed in visited: continue
        visited.add(seed)
        soup=get_soup(seed)
        if not soup: continue
        for a in soup.find_all("a",href=True):
            href=abs_url(base_url,a["href"])
            if not href.startswith(base_url): continue
            hc,_=urldefrag(href)
            if hc in visited: continue
            if is_product_url(hc,domain) and hc not in product_urls: product_urls.append(hc)
            elif is_category_url(hc,domain) and hc not in category_urls: category_urls.append(hc)
        if len(product_urls)>=max_products: break
        time.sleep(0.3)
    emit(f"  {len(category_urls)} صفحة تصنيف...",pct=20)
    for cat_url in category_urls[:30]:
        if len(product_urls)>=max_products: break
        if cat_url in visited: continue
        visited.add(cat_url); page=1
        while True:
            purl=cat_url+(f"?page={page}" if page>1 else "")
            soup=get_soup(purl)
            if not soup: break
            found=0
            for a in soup.find_all("a",href=True):
                href=abs_url(base_url,a["href"]); hc,_=urldefrag(href)
                if is_product_url(hc,domain) and hc not in product_urls:
                    product_urls.append(hc); found+=1
            if not found: break
            if not soup.select_one("a.next,.pagination .next,[rel=next]"): break
            page+=1; time.sleep(0.4)
    return list(dict.fromkeys(product_urls))[:max_products]

WOO_TITLE_SEL=["h1.product_title","h1.entry-title",".product_title","h1"]
WOO_PRICE_SEL=[".summary .price .woocommerce-Price-amount",".entry-summary .price bdi",".price .woocommerce-Price-amount",".price bdi",".price",".product-price"]
WOO_DESC_SEL=[".woocommerce-product-details__short-description",".product-short-description",".short-description"]
WOO_SKU_SEL=[".sku",".product_meta .sku","span.sku"]
WOO_CAT_SEL=[".posted_in a",".product_meta .posted_in a","nav.woocommerce-breadcrumb a"]

def woo_extract_images(soup):
    imgs=[]; skip={"placeholder","blank.gif","logo","favicon"}
    for img in soup.select(".woocommerce-product-gallery img,.product-images img,.wp-post-image"):
        src=get_img_src(img)
        if src and not any(s in src for s in skip) and src not in imgs:
            imgs.append(re.sub(r"-\d+x\d+(\.\w+)$",r"\1",src))
    if not imgs:
        for img in soup.select("img"):
            src=get_img_src(img)
            if src and "wp-content/uploads" in src and not any(s in src for s in skip):
                full=re.sub(r"-\d+x\d+(\.\w+)$",r"\1",src)
                if full not in imgs: imgs.append(full)
    return list(dict.fromkeys(imgs))

def woo_scrape_product_page(url_en,url_ar=""):
    def scrape_one(url):
        soup=get_soup(url)
        if not soup: return {}
        d={}
        for sel in WOO_TITLE_SEL:
            el=soup.select_one(sel)
            if el: d["name"]=el.get_text(strip=True); break
        for sel in WOO_PRICE_SEL:
            el=soup.select_one(sel)
            if el:
                nums=re.findall(r"[\d,]+\.?\d*",el.get_text(strip=True).replace(",",""))
                if nums: d["price_min"]=float(nums[0]); d["price_max"]=float(nums[-1]) if len(nums)>1 else float(nums[0])
                break
        for sel in WOO_SKU_SEL:
            el=soup.select_one(sel)
            if el:
                t=el.get_text(strip=True)
                if t and t.lower() not in("sku","n/a","-"): d["sku"]=t; break
        for sel in WOO_DESC_SEL:
            el=soup.select_one(sel)
            if el: d["desc"]=el.get_text(" ",strip=True)[:1000]; break
        cats=[a.get_text(strip=True) for a in soup.select(",".join(WOO_CAT_SEL)) if a.get_text(strip=True) not in("Home","الرئيسية","")]
        d["cats"]=cats
        jld=extract_jsonld_product(soup,url)
        if jld:
            if not d.get("name"): d["name"]=jld.get("name_en","")
            if not d.get("sku"): d["sku"]=jld.get("sku","")
            if not d.get("desc"): d["desc"]=jld.get("desc_en","")
            if not d.get("price_min"): d["price_min"]=jld.get("price_min","")
        d["images"]=woo_extract_images(soup)
        return d
    en=scrape_one(url_en); ar=scrape_one(url_ar) if url_ar else {}
    imgs=en.get("images",ar.get("images",[]))
    return {"name_ar":ar.get("name",en.get("name","")),"name_en":en.get("name",""),
        "cat_ar":" | ".join(ar.get("cats",[])),"cat_en":" | ".join(en.get("cats",[])),
        "price_min":en.get("price_min",ar.get("price_min","")),"price_max":en.get("price_max",ar.get("price_max","")),
        "sku":en.get("sku",ar.get("sku","")),"barcode":"","vendor":en.get("vendor",""),
        "type_ar":"","type_en":"",
        "desc_ar":ar.get("desc","") or en.get("desc",""),"desc_en":en.get("desc",""),
        "tags":"","url":url_en,"main_image":imgs[0] if imgs else "","all_images":" | ".join(imgs)}

def scrape_woocommerce(base_url,emit):
    domain=urlparse(base_url).netloc
    emit("  فحص الـ sitemap...",pct=6)
    all_urls=try_sitemap(base_url,emit,domain)
    if not all_urls:
        emit("  كشف تلقائي...","warn",pct=8)
        all_urls=crawl_for_products(base_url,emit,domain)
    emit(f"  ✔ {len(all_urls)} رابط منتج","ok",pct=14)
    en_urls,ar_urls={},{}
    for url in all_urls:
        path=urlparse(url).path
        if re.match(r"^/ar/",path):
            ar_urls[re.sub(r"^/ar/","/",path).rstrip("//")]=url
        else:
            en_urls[path.rstrip("/")]=url
    paired=[(url_en,ar_urls.get(slug,"")) for slug,url_en in en_urls.items()]
    for slug,url_ar in ar_urls.items():
        if slug not in en_urls: paired.append(("",url_ar))
    bilingual=bool(ar_urls)
    emit(f"  {'ثنائي اللغة ✔' if bilingual else 'لغة واحدة'} — {len(paired)} منتج","ok",pct=16)
    products=[]; total=len(paired)
    for i,(url_en,url_ar) in enumerate(paired):
        primary=url_en or url_ar
        prod=woo_scrape_product_page(primary,url_ar if url_en else "")
        if prod.get("name_en") or prod.get("name_ar"): products.append(prod)
        pct=16+int((i+1)/max(total,1)*34)
        if i%10==0: emit(f"  [{i+1}/{total}] {(prod.get('name_en') or prod.get('name_ar',''))[:40]}",pct=pct)
        time.sleep(0.25)
    emit(f"  ✔ {len(products)} منتج","ok",pct=50)
    return products,[],bilingual

def scrape_generic(base_url,emit):
    domain=urlparse(base_url).netloc
    emit("  البحث في sitemap...",pct=8)
    product_urls=try_sitemap(base_url,emit,domain)
    if not product_urls:
        emit("  كشف تلقائي...","warn",pct=12)
        product_urls=crawl_for_products(base_url,emit,domain)
    if not product_urls:
        soup=get_soup(base_url)
        if soup:
            p=extract_jsonld_product(soup,base_url)
            if p: product_urls=[base_url]
    emit(f"  ✔ {len(product_urls)} رابط منتج","ok",pct=30)
    products=[]; total=len(product_urls)
    for i,url in enumerate(product_urls):
        soup=get_soup(url)
        if soup:
            p=extract_jsonld_product(soup,url)
            if not p:
                og={}
                def og_meta(prop):
                    el=soup.find("meta",attrs={"property":prop}) or soup.find("meta",attrs={"name":prop})
                    return el["content"].strip() if el and el.get("content") else ""
                name=og_meta("og:title"); img=og_meta("og:image"); price=og_meta("product:price:amount")
                if name:
                    try: price=float(price.replace(",",""))
                    except: price=""
                    p={"name_ar":name,"name_en":name,"cat_ar":"","cat_en":"","price_min":price,"price_max":price,"sku":"","barcode":"","vendor":"","type_ar":"","type_en":"","desc_ar":strip_html(og_meta("og:description")),"desc_en":strip_html(og_meta("og:description")),"tags":"","url":url,"main_image":img,"all_images":img}
            if p: products.append(p)
        pct=30+int((i+1)/max(total,1)*20)
        if i%10==0: emit(f"  [{i+1}/{total}] جلب...",pct=pct)
        time.sleep(0.3)
    emit(f"  ✔ {len(products)} منتج","ok",pct=50)
    return products,[]

def fetch_banners(base_url):
    banners=[]; r=safe_get(base_url)
    if not r: return banners
    patterns=[r'src="(https?://[^"]+\.(?:jpg|jpeg|png|webp|gif))"',r"src='(https?://[^']+\.(?:jpg|jpeg|png|webp|gif))'",r'(//cdn\.shopify\.com/s/files/[^\s"\'?]+\.(?:jpg|jpeg|png|webp|gif))',r'data-src="(https?://[^"]+\.(?:jpg|jpeg|png|webp|gif))"']
    skip={"icon","logo","favicon","thumb","thumbnail","avatar","badge","star","pixel","1x1"}
    seen=set()
    for pat in patterns:
        for m in re.findall(pat,r.text):
            url=("https:"+m) if m.startswith("//") else m
            if any(k in url.lower() for k in skip): continue
            if url not in seen: seen.add(url); banners.append(url)
    return banners[:50]

H_GREEN=PatternFill("solid",fgColor="1A6B3C"); H_BLUE=PatternFill("solid",fgColor="1A3C6B")
ALT_FILL=PatternFill("solid",fgColor="E8F5EE")
BORDER=Border(left=Side(style="thin"),right=Side(style="thin"),top=Side(style="thin"),bottom=Side(style="thin"))

def hcell(ws,row,col,text,fill):
    c=ws.cell(row=row,column=col,value=text)
    c.font=Font(bold=True,color="FFFFFF",size=10); c.fill=fill
    c.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True); c.border=BORDER

def dcell(ws,row,col,value,alt=False,wrap=False):
    c=ws.cell(row=row,column=col,value=value)
    c.alignment=Alignment(vertical="center",wrap_text=wrap); c.border=BORDER
    if alt: c.fill=ALT_FILL

COLS=[("#","#",5,False),("اسم المنتج","Product Name",38,True),("التصنيف","Category",30,True),("السعر الأدنى","Price Min",13,False),("السعر الأعلى","Price Max",13,False),("SKU","SKU",20,False),("الباركود","Barcode",20,False),("المورّد","Vendor",18,False),("نوع المنتج","Product Type",18,True),("الوصف","Description",55,True),("التاقات","Tags",28,False),("رابط المنتج","Product URL",50,False),("الصورة الرئيسية","Main Image URL",58,False),("كل الصور","All Images",80,False)]

def build_excel(path,products,col_images,banner_paths,bilingual=True):
    wb=openpyxl.Workbook()
    expanded=[]; idx_map={}
    for(ar,en,w,bi) in COLS:
        if bi and bilingual:
            idx_map[en]=[]
            expanded.append((f"{ar}\n(عربي)",w,True)); idx_map[en].append((len(expanded),True))
            expanded.append((f"{en}\n(EN)",w,False)); idx_map[en].append((len(expanded),False))
        else:
            expanded.append((f"{ar} / {en}",w,False)); idx_map[en]=[(len(expanded),False)]
    def ci(name,ar=False):
        for idx,ia in idx_map.get(name,[]):
            if ia==ar: return idx
        return idx_map[name][0][0]
    ws=wb.active; ws.title="المنتجات - Products"
    for c_i,(lbl,w,is_ar) in enumerate(expanded,1):
        hcell(ws,1,c_i,lbl,H_BLUE if is_ar else H_GREEN)
        ws.column_dimensions[get_column_letter(c_i)].width=w
    ws.row_dimensions[1].height=42; ws.freeze_panes="A2"
    for i,p in enumerate(products,1):
        alt=(i%2==0); row=i+1
        dcell(ws,row,ci("#"),i,alt)
        dcell(ws,row,ci("Product Name",ar=True),p.get("name_ar",""),alt,True)
        if bilingual: dcell(ws,row,ci("Product Name",ar=False),p.get("name_en",""),alt,True)
        dcell(ws,row,ci("Category",ar=True),p.get("cat_ar",""),alt,True)
        if bilingual: dcell(ws,row,ci("Category",ar=False),p.get("cat_en",""),alt,True)
        dcell(ws,row,ci("Price Min"),p.get("price_min",""),alt)
        dcell(ws,row,ci("Price Max"),p.get("price_max",""),alt)
        dcell(ws,row,ci("SKU"),p.get("sku",""),alt)
        dcell(ws,row,ci("Barcode"),p.get("barcode",""),alt)
        dcell(ws,row,ci("Vendor"),p.get("vendor",""),alt)
        dcell(ws,row,ci("Product Type",ar=True),p.get("type_ar",""),alt,True)
        if bilingual: dcell(ws,row,ci("Product Type",ar=False),p.get("type_en",""),alt,True)
        dcell(ws,row,ci("Description",ar=True),p.get("desc_ar",""),alt,True)
        if bilingual: dcell(ws,row,ci("Description",ar=False),p.get("desc_en",""),alt,True)
        dcell(ws,row,ci("Tags"),p.get("tags",""),alt)
        dcell(ws,row,ci("Product URL"),p.get("url",""),alt)
        dcell(ws,row,ci("Main Image URL"),p.get("main_image",""),alt)
        dcell(ws,row,ci("All Images"),p.get("all_images",""),alt,True)
    ws2=wb.create_sheet("التصنيفات - Collections")
    if col_images:
        for c_i,(l,w,ia) in enumerate([("اسم (عربي)\nAR",35,True),("اسم (EN)\nEN",35,False),("Handle",28,False),("صورة\nImage",75,False)],1):
            hcell(ws2,1,c_i,l,H_BLUE if ia else H_GREEN); ws2.column_dimensions[get_column_letter(c_i)].width=w
        ws2.row_dimensions[1].height=42; ws2.freeze_panes="A2"
        for i,c in enumerate(col_images,1):
            alt=(i%2==0)
            for c_i,val in enumerate([c.get("title_ar",""),c.get("title_en",""),c.get("handle",""),c.get("image","")],1):
                dcell(ws2,i+1,c_i,val,alt=alt)
    ws3=wb.create_sheet("البانرات - Banners")
    for c_i,(l,w) in enumerate([("#\n#",5),("رابط البانر\nBanner URL",80),("المسار\nLocal",60)],1):
        hcell(ws3,1,c_i,l,H_GREEN); ws3.column_dimensions[get_column_letter(c_i)].width=w
    ws3.row_dimensions[1].height=42; ws3.freeze_panes="A2"
    for i,(url,local) in enumerate(banner_paths,1):
        for c_i,val in enumerate([i,url,local],1): dcell(ws3,i+1,c_i,val,alt=(i%2==0))
    wb.save(path)

def run_job(job_id,url,dl_images,dl_banners,make_zip):
    q=JOBS[job_id]["queue"]; base_url=clean_url(url)
    domain=urlparse(base_url).netloc.replace("www.","")
    out_dir=Path(f"/tmp/scraper_{job_id}"); out_dir.mkdir(parents=True,exist_ok=True)
    def emit(text,level="info",pct=None):
        msg={"type":"log","text":text,"level":level}
        if pct is not None: msg["pct"]=pct
        q.put(json.dumps(msg))
    try:
        emit("🔍 كشف نوع المنصة...",pct=3)
        platform=detect_platform(base_url)
        names={"shopify":("Shopify","shopify"),"woocommerce":("WooCommerce","woo"),"generic":("Generic Site","generic"),"nahdi":("Nahdi Online — Algolia","generic")}
        pname,pcls=names.get(platform,("Generic Site","generic"))
        q.put(json.dumps({"type":"platform","name":pname,"cls":pcls}))
        emit(f"✔ المنصة: {pname}","ok",pct=5)
        if platform=="shopify":
            products,col_images=scrape_shopify(base_url,emit); bilingual=True
        elif platform=="woocommerce":
            products,col_images,bilingual=scrape_woocommerce(base_url,emit)
        elif platform=="nahdi":
            products,col_images=scrape_nahdi(base_url,emit); bilingual=True
        else:
            products,col_images=scrape_generic(base_url,emit); bilingual=False
        if not products:
            q.put(json.dumps({"type":"error","text":"لم يتم العثور على منتجات. قد يكون الموقع يحتاج JavaScript."})); return
        img_prod_dir=out_dir/"images"/"products"; img_ban_dir=out_dir/"images"/"banners"
        dl_prod=0
        if dl_images:
            emit(f"  تنزيل صور {len(products)} منتج...",pct=52)
            img_prod_dir.mkdir(parents=True,exist_ok=True)
            for k,p in enumerate(products):
                for j,src in enumerate(p.get("all_images","").split(" | "),1):
                    if not src: continue
                    ext=src.split("?")[0].split(".")[-1].lower() or "jpg"
                    fname=str(img_prod_dir/f"{safe_filename(p.get('name_en') or p.get('name_ar','p'))}_{j}.{ext}")
                    if download_image(src,fname): dl_prod+=1
                if k%50==0: emit(f"  صور: {dl_prod}",pct=52+int((k+1)/len(products)*13))
            emit(f"  ✔ {dl_prod} صورة","ok",pct=65)
        if dl_images:
            img_col_dir=out_dir/"images"/"collections"; img_col_dir.mkdir(parents=True,exist_ok=True)
            for c in col_images:
                src=c.get("image","")
                if src:
                    ext=src.split("?")[0].split(".")[-1].lower() or "jpg"
                    download_image(src,str(img_col_dir/f"{safe_filename(c.get('title_en','col'))}.{ext}"))
        dl_ban=0; banner_paths=[]
        if dl_banners:
            emit("  جلب البانرات...",pct=68)
            img_ban_dir.mkdir(parents=True,exist_ok=True)
            for k,burl in enumerate(fetch_banners(base_url),1):
                ext=burl.split("?")[0].split(".")[-1].lower() or "jpg"
                fname=str(img_ban_dir/f"banner_{k:03d}.{ext}")
                ok=download_image(burl,fname); banner_paths.append((burl,fname if ok else ""))
                if ok: dl_ban+=1
            emit(f"  ✔ {dl_ban} بانر","ok",pct=72)
        emit("  بناء Excel...",pct=80)
        excel_path=str(out_dir/f"{domain}_products.xlsx")
        build_excel(excel_path,products,col_images,banner_paths,bilingual=bilingual)
        emit("  ✔ تم بناء Excel","ok",pct=90)
        zip_path=None
        if make_zip:
            emit("  ضغط الملفات...",pct=93)
            zip_path=str(out_dir/f"{domain}.zip")
            with zipfile.ZipFile(zip_path,"w",zipfile.ZIP_DEFLATED) as zf:
                for fp in out_dir.rglob("*"):
                    if fp.is_file() and fp.suffix!=".zip": zf.write(fp,fp.relative_to(out_dir))
            emit("  ✔ تم ZIP","ok",pct=98)
        JOBS[job_id]["excel_path"]=excel_path; JOBS[job_id]["zip_path"]=zip_path
        q.put(json.dumps({"type":"done","zip_ready":zip_path is not None,"stats":{"products":len(products),"collections":len(col_images),"images":dl_prod,"banners":dl_ban}}))
    except Exception as e:
        import traceback
        q.put(json.dumps({"type":"error","text":f"{e}\n{traceback.format_exc()[-300:]}"}))

@app.route("/")
def index(): return render_template_string(HTML)

@app.route("/start",methods=["POST"])
def start():
    data=request.json; job_id=str(int(time.time()*1000))
    JOBS[job_id]={"queue":queue.Queue(),"excel_path":None,"zip_path":None}
    threading.Thread(target=run_job,args=(job_id,data["url"],data.get("dl_images",True),data.get("dl_banners",True),data.get("make_zip",True)),daemon=True).start()
    return jsonify({"job_id":job_id})

@app.route("/progress/<job_id>")
def progress(job_id):
    def generate():
        q=JOBS.get(job_id,{}).get("queue")
        if not q: yield 'data: {"type":"error","text":"job not found"}\n\n'; return
        while True:
            try:
                msg=q.get(timeout=60); yield f"data: {msg}\n\n"
                if json.loads(msg).get("type") in("done","error"): break
            except: yield 'data: {"type":"log","text":"..."}\n\n'
    return Response(generate(),mimetype="text/event-stream",headers={"Cache-Control":"no-cache","X-Accel-Buffering":"no"})

@app.route("/download/<job_id>")
def download(job_id):
    job=JOBS.get(job_id,{})
    for key in("zip_path","excel_path"):
        p=job.get(key)
        if p and os.path.exists(p): return send_file(p,as_attachment=True,download_name=os.path.basename(p))
    return "File not found",404

if __name__=="__main__":
    import webbrowser
    print("\n"+"="*50+"\n  🚀 http://localhost:8080\n"+"="*50+"\n")
    webbrowser.open("http://localhost:8080")
    port = int(os.environ.get("PORT", 8080))
    app.run(debug=False, port=port, host="0.0.0.0", threaded=True)
