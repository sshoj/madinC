# app.py
"""
Made-in-China Persian Search — Full downloadable Streamlit app (app.py)

Features:
- فارسی/انگلیسی ورودی
- ترجمه خودکار فارسی→انگلیسی در صورت نصب googletrans
- حالت Pro برای استفاده از API اختصاصی یا fallback به scraping
- استخراج عنوان، قیمت، تصویر، لینک (سعی می‌کند بهترین موارد را بگیرد)
- فیلتر: حداقل/حداکثر قیمت، فقط با تصویر
- صفحه‌بندی (page)
- خروجی: Excel (همیشه) و PDF (در صورت نصب reportlab)
- حالت تیره/روشن ساده
- نکته حقوقی: این برنامه برای آموزش ساخته شده است — برای استفادهٔ گسترده یا تجاری از API رسمی استفاده کنید.
"""

import streamlit as st
import requests
from bs4 import BeautifulSoup
from urllib.parse import quote_plus, urljoin
import pandas as pd
import io
import re
import base64
import os

# Optional translator and PDF libs
try:
    from googletrans import Translator
    translator = Translator()
    HAS_TRANSLATOR = True
except Exception:
    HAS_TRANSLATOR = False

try:
    from reportlab.lib.pagesizes import letter
    from reportlab.pdfgen import canvas as pdfcanvas
    HAS_REPORTLAB = True
except Exception:
    HAS_REPORTLAB = False

# ---------------- Config ----------------
st.set_page_config(page_title="Made-in-China Search (فارسی)", page_icon="🛒", layout="wide")

# inject simple CSS for cards and dark mode
def inject_css(dark=False):
    if dark:
        css = """
        <style>
        .stApp { background-color: #0b1220; color: #e6eef6 }
        .card { background-color: #0f1724; padding:10px; border-radius:8px; box-shadow: 0 2px 6px rgba(0,0,0,0.6); margin-bottom:10px }
        a { color: #60a5fa }
        .result-title { font-size:18px; font-weight:600 }
        </style>
        """
    else:
        css = """
        <style>
        .card { background-color: #ffffff; padding:10px; border-radius:8px; box-shadow: 0 1px 4px rgba(0,0,0,0.06); margin-bottom:10px }
        .result-title { font-size:18px; font-weight:600 }
        </style>
        """
    st.markdown(css, unsafe_allow_html=True)

# ---------------- Helpers ----------------
def parse_price(price_str):
    if not price_str or price_str in ['—', '-', '']:
        return None
    s = price_str.replace(',', '').replace('٬','')
    nums = re.findall(r"\d+[\d\.]*", s)
    if not nums:
        return None
    try:
        return float(nums[0])
    except:
        return None

def to_excel_bytes(df):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='Results')
    return output.getvalue()

def to_pdf_bytes(df, title="گزارش نتایج"):
    if not HAS_REPORTLAB:
        raise RuntimeError('reportlab نصب نیست. نصب کنید: pip install reportlab')
    buf = io.BytesIO()
    c = pdfcanvas.Canvas(buf, pagesize=letter)
    w, h = letter
    c.setFont('Helvetica', 12)
    y = h - 50
    c.drawString(40, y, title)
    y -= 30
    for i, row in df.iterrows():
        txt = f"{i+1}. {row.get('title','')} | قیمت: {row.get('price','-')}"
        lines = []
        while len(txt) > 90:
            lines.append(txt[:90])
            txt = txt[90:]
        lines.append(txt)
        for l in lines:
            if y < 60:
                c.showPage()
                c.setFont('Helvetica', 12)
                y = h - 50
            c.drawString(40, y, l)
            y -= 16
        y -= 6
    c.save()
    buf.seek(0)
    return buf.read()

# ---------------- Network & Parsing ----------------
@st.cache_data(show_spinner=False)
def fetch_html(q, page=1):
    q_enc = quote_plus(q)
    url = f"https://www.made-in-china.com/search?word={q_enc}&page={page}"
    headers = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"}
    r = requests.get(url, headers=headers, timeout=15)
    r.raise_for_status()
    return r.text

@st.cache_data(show_spinner=False)
def fetch_api(endpoint, q, page, key, per_page):
    params = {"q": q, "page": page, "per_page": per_page}
    headers = {} if not key else {"Authorization": f"Bearer {key}"}
    r = requests.get(endpoint, params=params, headers=headers, timeout=15)
    r.raise_for_status()
    return r.json()

def parse_html(html, limit=50):
    soup = BeautifulSoup(html, 'html.parser')
    results = []
    cards = soup.select('.product-item') or soup.select('.search-result-item') or soup.select("div[class*='product']")
    if not cards:
        anchors = soup.find_all('a', href=True)
        seen = set()
        for a in anchors:
            if '/product/' in a['href'] or 'product' in a['href']:
                href = a['href']
                if href.startswith('/'):
                    href = urljoin('https://www.made-in-china.com', href)
                if href in seen:
                    continue
                seen.add(href)
                title = a.get_text(strip=True) or href
                img = a.find('img')
                img_url = img.get('src') if img and img.get('src') else None
                if img_url and img_url.startswith('//'):
                    img_url = 'https:' + img_url
                results.append({'title': title, 'price': '—', 'image': img_url, 'link': href})
                if len(results) >= limit:
                    break
    else:
        for c in cards[:limit]:
            t = c.select_one('.product-title') or c.select_one('h3') or c.select_one('h2')
            title = t.get_text(strip=True) if t else c.get_text(strip=True)[:120]
            p = c.select_one('.price') or c.select_one('.product-price')
            price = p.get_text(strip=True) if p else '—'
            img = c.select_one('img')
            img_url = None
            if img and img.get('src'):
                img_url = img['src']
                if img_url.startswith('//'):
                    img_url = 'https:' + img_url
                if img_url.startswith('/'):
                    img_url = urljoin('https://www.made-in-china.com', img_url)
            a = c.select_one('a[href]')
            link = a['href'] if a else None
            if link:
                if link.startswith('/'):
                    link = urljoin('https://www.made-in-china.com', link)
                if link.startswith('//'):
                    link = 'https:' + link
            results.append({'title': title, 'price': price, 'image': img_url, 'link': link})
    return results

# ---------------- UI ----------------
st.markdown("<div style='display:flex; align-items:center; gap:12px'><img src='https://upload.wikimedia.org/wikipedia/commons/3/3e/Globe_icon.svg' width='48'/><h2>جستجو در Made-in-China (فارسی)</h2></div>", unsafe_allow_html=True)

col1, col2, col3 = st.columns([4,1,1])
with col1:
    query_fa = st.text_input("نام کالا (فارسی یا انگلیسی)")
with col2:
    per_page = st.selectbox("نتایج در هر صفحه", [10,20,30], index=1)
with col3:
    dark_mode = st.checkbox("حالت تیره", value=False)

inject_css(dark_mode)

pro_mode = st.checkbox("حالت حرفه‌ای (Pro API)")
if pro_mode:
    api_endpoint = st.text_input("API endpoint (مثلاً https://your-api.example/search)")
    api_key = st.text_input("API key (اختیاری)")

colA, colB, colC = st.columns([1,1,1])
with colA:
    page_number = st.number_input("شماره صفحه", min_value=1, value=1, step=1)
with colB:
    translate_toggle = st.checkbox("ترجمهٔ خودکار فارسی→انگلیسی (اختیاری)", value=True)
with colC:
    only_with_image = st.checkbox("فقط محصولات عکس‌دار", value=False)

st.markdown("---")
f1, f2, f3 = st.columns([1,1,2])
with f1:
    price_min = st.number_input('قیمت حداقل (عدد)', value=0.0, step=1.0, format="%f")
with f2:
    price_max = st.number_input('قیمت حداکثر (عدد, 0 برای نامحدود)', value=0.0, step=1.0, format="%f")
with f3:
    sort_by = st.selectbox('مرتب‌سازی', ['مرتبط‌ترین', 'کمترین قیمت', 'بیشترین قیمت'])

# Search action
if st.button('جستجو'):
    if not query_fa or not query_fa.strip():
        st.warning('لطفاً نام کالا را وارد کنید.')
    else:
        with st.spinner('در حال جستجو...'):
            q_for = query_fa
            if translate_toggle and HAS_TRANSLATOR:
                try:
                    q_for = translator.translate(query_fa, src='fa', dest='en').text
                except Exception:
                    q_for = query_fa
            results = []
            err = None
            if pro_mode and api_endpoint:
                try:
                    api_resp = fetch_api(api_endpoint, q_for, page_number, api_key, per_page)
                    if isinstance(api_resp, dict):
                        items = api_resp.get('items') or api_resp.get('results') or api_resp.get('data') or []
                    elif isinstance(api_resp, list):
                        items = api_resp
                    else:
                        items = []
                    for it in items:
                        results.append({
                            'title': it.get('title') or it.get('name') or str(it),
                            'price': it.get('price') or '—',
                            'image': it.get('image') or it.get('img') or None,
                            'link': it.get('link') or it.get('url') or None
                        })
                except Exception as e:
                    err = f'خطا در API: {e}'
            else:
                try:
                    html = fetch_html(q_for, page=page_number)
                    results = parse_html(html, limit=per_page)
                except Exception as e:
                    err = f'خطا در دریافت اطلاعات: {e}'

        if err:
            st.error(err)
        elif not results:
            st.info('نتیجه‌ای یافت نشد.')
        else:
            for r in results:
                r['price_parsed'] = parse_price(r.get('price',''))

            # apply filters
            df = pd.DataFrame(results)
            if only_with_image:
                df = df[df['image'].notnull()]
            if price_min and price_min > 0:
                df = df[df['price_parsed'].notnull() & (df['price_parsed'] >= float(price_min))]
            if price_max and price_max > 0:
                df = df[df['price_parsed'].notnull() & (df['price_parsed'] <= float(price_max))]

            if df.empty:
                st.info('بعد از اعمال فیلترها، نتیجه‌ای باقی نماند.')
            else:
                if sort_by == 'کمترین قیمت':
                    df = df.sort_values(by='price_parsed', ascending=True, na_position='last')
                elif sort_by == 'بیشترین قیمت':
                    df = df.sort_values(by='price_parsed', ascending=False, na_position='last')

                st.success(f"{len(df)} نتیجه یافت شد:")
                st.write("---")
                # Display results in cards
                for idx, row in df.iterrows():
                    colL, colR = st.columns([1,4])
                    with colL:
                        if row.get('image'):
                            st.image(row['image'], width=140)
                    with colR:
                        st.markdown(f"<div class='result-title'>{row.get('title','')}</div>", unsafe_allow_html=True)
                        st.write(f"💰 **قیمت:** {row.get('price','—')}")
                        if row.get('link'):
                            st.markdown(f"[🔗 مشاهده و خرید در سایت]({row.get('link')})")
                    st.write("")

                # Export buttons
                st.markdown('---')
                st.markdown('### خروجی‌ها')
                excel_bytes = to_excel_bytes(df[['title','price','image','link']].rename(columns={
                    'title':'عنوان','price':'قیمت','image':'عکس','link':'لینک'}))

                b64 = base64.b64encode(excel_bytes).decode()
                href = f'<a href="data:application/octet-stream;base64,{b64}" download="madeinchina_results.xlsx">⬇️ دانلود اکسل (XLSX)</a>'
                st.markdown(href, unsafe_allow_html=True)

                if HAS_REPORTLAB:
                    try:
                        pdf_bytes = to_pdf_bytes(df[['title','price']].rename(columns={'title':'عنوان','price':'قیمت'}), title=f'گزارش جستجو: {query_fa}')
                        b64p = base64.b64encode(pdf_bytes).decode()
                        hrefp = f'<a href="data:application/pdf;base64,{b64p}" download="madeinchina_report.pdf">⬇️ دانلود PDF</a>'
                        st.markdown(hrefp, unsafe_allow_html=True)
                    except Exception as e:
                        st.info(f'خطا در ساخت PDF: {e}')
                else:
                    st.info('برای فعال‌سازی خروجی PDF، بستهٔ reportlab را نصب کنید: pip install reportlab')

# Footer / help
st.markdown('---')
st.markdown('**نکته:** این ابزار برای آموزش است. برای استفادهٔ تجاری از داده‌ها از API رسمی یا کسب مجوز استفاده کنید.')


# If run as script: nothing extra needed. The file is ready to use.
