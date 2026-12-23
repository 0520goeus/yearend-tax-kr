#!/usr/bin/env python3
"""Build 2026 Korean Year-End Tax Settlement (연말정산) Golden Ratio & Refund Calculator (yearend-tax-kr)."""
from __future__ import annotations

import html
import json
from datetime import datetime
from pathlib import Path

BASE_URL = "https://0520goeus.github.io/yearend-tax-kr"
STORE_URL = "https://0520goeus.github.io/excel-store/"
KMONG_URL = "https://kmong.com/gig/914848"
PAYLAB_URL = "https://monetization-factory.0520sdh.workers.dev/year-end-tax-2026"
INDEXNOW_KEY = "e71c49d2a8b54063b91f20e6c8a4d517"
ADSENSE_CLIENT = "ca-pub-8749404731911210"
GSC_FILE = "google873809343766a3b6.html"
GSC_CONTENT = "google-site-verification: google873809343766a3b6.html"
TODAY = datetime.now().strftime("%Y-%m-%d")

DIST = Path(__file__).resolve().parent / "dist"

ECOSYSTEM_LINKS = [
    ("2026 연말정산 계산기", "https://0520goeus.github.io/yearend-tax-kr/"),
    ("엑셀 4종 올인원 스토어", "https://0520goeus.github.io/excel-store/"),
    ("부동산·대출·복비 계산기", "https://0520goeus.github.io/house-calc-kr/"),
    ("자동차세·유지비·취등록세", "https://0520goeus.github.io/car-calc-kr/"),
    ("실수령액·금융 계산기", "https://0520goeus.github.io/money-calc-kr/"),
    ("2026 지원금·근로장려금", "https://0520goeus.github.io/benefit-calc-kr/"),
    ("평수별 가전·직구관세", "https://0520goeus.github.io/life-fee-calc/"),
    ("전기세 얼마 계산기", "https://0520goeus.github.io/elec-calc/"),
    ("가성비 VS 비교(124종)", "https://0520goeus.github.io/vs-pick/"),
    ("해뎐 가격노트(588품목)", "https://0520goeus.github.io/price-note/"),
    ("셀러 마진·ROAS 계산기", "https://0520goeus.github.io/seller-margin-calc/"),
]

COUPANG_HTML = """<div style="margin:24px 0;padding:14px;background:#f8fafc;border:1px solid #e2e8f0;border-radius:12px;text-align:center;">
<div style="font-size:12px;color:#64748b;margin-bottom:8px;">이 포스팅은 쿠팡 파트너스 활동의 일환으로, 이에 따른 일정액의 수수료를 제공받습니다.</div>
<script src="https://ads-partners.coupang.com/g.js"></script>
<script>new PartnersCoupang.G({"id":1049499,"template":"carousel","trackingCode":"AF9170267","width":"100%","height":"140","tsource":""});</script>
</div>"""

CSS = """
:root{--bg:#f8fafc;--card:#fff;--ink:#0f172a;--muted:#475569;--brand:#b91c1c;--accent:#1d4ed8;--teal:#0f766e;--line:#e2e8f0;}
*{box-sizing:border-box}
body{margin:0;font-family:-apple-system,BlinkMacSystemFont,'Apple SD Gothic Neo','Malgun Gothic',sans-serif;background:var(--bg);color:var(--ink);line-height:1.7}
header{background:linear-gradient(135deg,#0f172a,#991b1b);color:#fff;padding:28px 18px}
.wrap{max-width:980px;margin:0 auto;padding:0 16px}
header h1{margin:0 0 8px;font-size:26px}
header p{margin:0;opacity:.92;font-size:15px}
nav.top{display:flex;flex-wrap:wrap;gap:8px;margin-top:14px}
nav.top a{color:#fff;text-decoration:none;background:rgba(255,255,255,.16);padding:6px 12px;border-radius:999px;font-size:13px}
main{padding:22px 0 44px}
.card{background:var(--card);border:1px solid var(--line);border-radius:14px;padding:20px;margin-bottom:18px;box-shadow:0 2px 10px rgba(15,23,42,.04)}
.grid2{display:grid;grid-template-columns:repeat(auto-fit,minmax(280px,1fr));gap:14px}
label{display:block;font-size:13px;font-weight:700;color:var(--muted);margin-bottom:8px}
input,select{width:100%;padding:10px 12px;border:1px solid #cbd5e1;border-radius:10px;font-size:15px;margin-top:4px}
button.btn{background:var(--brand);color:#fff;border:none;border-radius:10px;padding:11px 16px;font-size:15px;font-weight:700;cursor:pointer;width:100%}
.res{background:#fef2f2;border-left:4px solid var(--brand);padding:14px 16px;border-radius:10px;margin-top:14px;font-size:15px}
.res strong{color:#991b1b;font-size:18px}
table{width:100%;border-collapse:collapse;margin:14px 0;font-size:14px}
th,td{padding:10px;border:1px solid var(--line);text-align:left}
th{background:#f1f5f9;font-weight:700}
.pill{display:inline-block;background:#fee2e2;color:#991b1b;padding:2px 9px;border-radius:999px;font-size:12px;font-weight:700}
.linklist{display:grid;grid-template-columns:repeat(auto-fill,minmax(220px,1fr));gap:8px}
.linklist a{display:block;padding:10px 12px;border:1px solid var(--line);border-radius:10px;text-decoration:none;color:var(--ink);font-size:14px;background:#fff}
.linklist a:hover{border-color:var(--brand);background:#fef2f2}
.cta{background:linear-gradient(135deg,#0f172a,#0f766e);color:#fff;border-radius:14px;padding:18px 20px;margin:20px 0}
.cta a{display:inline-block;margin-top:10px;background:#facc15;color:#0f172a;padding:10px 18px;border-radius:10px;text-decoration:none;font-weight:800;font-size:14px}
footer{background:#0f172a;color:#cbd5e1;padding:28px 16px;font-size:13px}
footer a{color:#fca5a5;text-decoration:none}
.eco{display:flex;flex-wrap:wrap;gap:8px;margin:12px 0 16px}
.eco a{background:#1e293b;padding:5px 10px;border-radius:8px;font-size:12px;color:#e2e8f0}
"""


def _render_page(title: str, desc: str, canonical_path: str, body: str, faq: list[tuple[str, str]]) -> str:
    canonical = f"{BASE_URL}/{canonical_path.lstrip('/')}" if canonical_path else f"{BASE_URL}/"
    ld = [
        {"@context": "https://schema.org", "@type": "WebApplication", "name": title, "url": canonical, "applicationCategory": "FinanceApplication", "operatingSystem": "All", "inLanguage": "ko", "description": desc}
    ]
    if faq:
        ld.append({"@context": "https://schema.org", "@type": "FAQPage", "mainEntity": [{"@type": "Question", "name": q, "acceptedAnswer": {"@type": "Answer", "text": a}} for q, a in faq]})
    ld_html = "".join(f'<script type="application/ld+json">{json.dumps(b, ensure_ascii=False)}</script>' for b in ld)
    eco_html = "".join(f'<a href="{u}" target="_blank" rel="noopener">{html.escape(n)}</a>' for n, u in ECOSYSTEM_LINKS)
    faq_html = f'<section class="card"><h2>자주 묻는 질문 (FAQ)</h2>{"".join(f"<p><strong>Q. {html.escape(q)}</strong><br>A. {html.escape(a)}</p>" for q, a in faq)}</section>' if faq else ""
    return f"""<!doctype html>
<html lang="ko">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{html.escape(title)}</title>
<meta name="description" content="{html.escape(desc)}">
<link rel="canonical" href="{canonical}">
<meta property="og:type" content="website">
<meta property="og:title" content="{html.escape(title)}">
<meta property="og:description" content="{html.escape(desc)}">
<meta name="google-site-verification" content="E0MKLI_9g0wTNR9pjNKmxb_QGiA51AIK93dV9qBKumg">
<script async src="https://pagead2.googlesyndication.com/pagead/js/adsbygoogle.js?client={ADSENSE_CLIENT}" crossorigin="anonymous"></script>
{ld_html}
<style>{CSS}</style>
</head>
<body>
<header>
  <div class="wrap">
    <h1><a href="{BASE_URL}/" style="color:#fff;text-decoration:none">2026 연말정산 환급액 · 카드 황금비율 계산기</a></h1>
    <p>12월 31일 마감 전 필독! 신용카드 vs 체크카드 25% 기준선 · 연금저축/IRP 900만 · 월세 세액공제 즉시 계산 ({TODAY})</p>
    <nav class="top">
      <a href="{BASE_URL}/#card">카드 25% 황금비율</a>
      <a href="{BASE_URL}/#irp">연금저축·IRP 환급</a>
      <a href="{BASE_URL}/#rent">월세 세액공제</a>
      <a href="{BASE_URL}/#directory">연봉별 표 28종</a>
    </nav>
  </div>
</header>
<main class="wrap">
{body}
{faq_html}
<section class="cta">
  <div style="font-size:18px;font-weight:800">입력값을 저장하고 제출 서류까지 챙기려면: 2026 연말정산 엑셀 9,000원</div>
  <div style="font-size:14px;opacity:.92;margin-top:4px">월세 세액공제, 연금저축·IRP 남은 한도, 카드 공제 문턱, 서류 체크를 6개 시트에 담았습니다. 이 사이트 운영자가 파는 상품이며, 참고용 추정 계산기라 환급을 보장하지 않습니다.</div>
  <a href="{KMONG_URL}" target="_blank" rel="noopener">크몽에서 엑셀 보기</a>
  <div style="font-size:13px;margin-top:12px">자녀 수와 세금 한도까지 반영한 계산은 <a href="{PAYLAB_URL}" style="all:unset;cursor:pointer;text-decoration:underline">급여랩 연말정산 계산기</a>에서 무료로 할 수 있습니다.</div>
</section>
{COUPANG_HTML}
</main>
<footer>
  <div class="wrap">
    <strong>해뎐 무료 생활금융·절약 계산기 네트워크 (12개 사이트)</strong>
    <div class="eco">{eco_html}</div>
    <div>2026년 귀속 소득세법 공개 기준 참고용 모의계산기입니다. 실제 신고는 국세청 홈택스 간소화 서비스 기준을 따릅니다. · Updated {TODAY}</div>
  </div>
</footer>
</body>
</html>"""


def main() -> None:
    DIST.mkdir(parents=True, exist_ok=True)
    (DIST / "p").mkdir(exist_ok=True)
    urls: list[str] = [f"{BASE_URL}/"]
    sal_links, rent_links, guide_links = [], [], []

    # 1. Salary Card 25% Golden Ratio Pages (14)
    for sal_man in [2400, 2800, 3000, 3500, 4000, 4500, 5000, 5500, 6000, 7000, 8000, 9000, 10000, 12000]:
        cut25 = round(sal_man * 0.25)
        lim = 300 if sal_man <= 7000 else 250
        kid1, kid2 = (350, 400) if sal_man <= 7000 else (275, 300)
        add_lim = 300 if sal_man <= 7000 else 200
        tax_rate = 6.6 if sal_man <= 3000 else (16.5 if sal_man <= 7000 else (26.4 if sal_man <= 10000 else 38.5))
        max_refund = round(lim * (tax_rate / 100.0), 1)
        irp_rate = 16.5 if sal_man <= 5500 else 13.2
        irp_refund = round(900 * (irp_rate / 100.0), 1)
        slug = f"salary-{sal_man}"
        title = f"연봉 {sal_man:,}만원 2026 연말정산 카드 25% 기준액({cut25:,}만원) · 최대 환급표"
        desc = f"총급여 {sal_man:,}만원 직장인의 신용카드 25% 최저사용금액({cut25:,}만원), 체크카드 전환 시점, 기본 공제한도({lim}만원), 연금저축·IRP 최대 환급({irp_refund}만원) 정리."
        body = f"""<section class="card"><span class="pill">연봉별 연말정산 공식표</span><h2>{html.escape(title)}</h2>
<table><thead><tr><th>항목</th><th>기준 금액 / 한도</th><th>예상 절세·환급액</th></tr></thead><tbody>
<tr><td>신용카드 25% 기준선 (최저사용액)</td><td><strong>{cut25:,}만원</strong></td><td>여기까지 신용카드 포인트·할인 극대화</td></tr>
<tr><td>25% 초과분 체크카드·현금영수증 (30%)</td><td>기본 한도 {lim}만원 (자녀 1명 {kid1}만원, 2명 이상 {kid2}만원) + 전통시장·대중교통 등 추가 한도 {add_lim}만원</td><td>기본 한도를 다 채우면 약 <strong>{max_refund}만원</strong> 절세 (세율 {tax_rate}% 가정)</td></tr>
<tr><td>연금저축(600만)+IRP(300만) 합산 900만</td><td>세액공제율 {irp_rate}%</td><td>최대 <strong>{irp_refund}만원</strong> 절세 (낼 세금 범위 안에서)</td></tr>
<tr><td>고향사랑기부금 10만원 납부</td><td>10만원 이하 100% 전액 세액공제</td><td><strong>10만원 환급 + 3만원 답례품 = +3만원 이득</strong></td></tr>
</tbody></table>
<p>👉 <a href="{BASE_URL}/#card"><strong>내 올해 카드 사용액 직접 입력해 환급액 계산하기 →</strong></a></p></section>"""
        faq = [
            (f"연봉 {sal_man:,}만원은 얼마부터 체크카드를 쓰는 게 유리한가요?", f"총급여의 25%인 {cut25:,}만원을 넘기는 시점부터 공제율이 2배(30%)인 체크카드·현금영수증으로 전환하는 것이 가장 유리합니다."),
            (f"연봉 {sal_man:,}만원의 연금저축·IRP 900만원 납입 환급액은 얼마인가요?", f"세액공제율 {irp_rate}%가 적용되어 12월 31일까지 900만원 납입 시 최대 {irp_refund}만원을 돌려받을 수 있습니다."),
        ]
        (DIST / "p" / f"{slug}.html").write_text(_render_page(title, desc, f"p/{slug}.html", body, faq), encoding="utf-8")
        urls.append(f"{BASE_URL}/p/{slug}.html")
        sal_links.append((f"연봉 {sal_man:,}만 카드 25%({cut25:,}만)", f"p/{slug}.html"))

    # 2. Monthly Rent Tax Credit Pages (7)
    for rent_man in [40, 50, 60, 70, 80, 90, 100]:
        yr = min(1000, rent_man * 12)
        r17 = round(yr * 0.17, 1)
        r15 = round(yr * 0.15, 1)
        slug = f"rent-{rent_man}"
        title = f"월세 {rent_man}만원 2026 연말정산 월세 세액공제 환급액 총정리 (최대 {r17}만원)"
        desc = f"매달 월세 {rent_man}만원(연 {rent_man*12:,}만원) 납부 시 총급여 5,500만 이하 17%({r17}만원)·8,000만 이하 15%({r15}만원) 환급 조건과 필수 서류."
        body = f"""<section class="card"><span class="pill">월세 세액공제표</span><h2>{html.escape(title)}</h2>
<table><thead><tr><th>총급여 구간 (무주택 세대주)</th><th>연간 공제 대상액(최대 1,000만)</th><th>공제율</th><th>예상 환급액</th></tr></thead><tbody>
<tr><td>총급여 5,500만원 이하</td><td>{yr:,}만원</td><td>17%</td><td><strong>약 {r17}만원 (소득세 기준, 낼 세금 범위 안에서)</strong></td></tr>
<tr><td>총급여 5,500만 초과 ~ 8,000만 이하</td><td>{yr:,}만원</td><td>15%</td><td><strong>약 {r15}만원</strong></td></tr>
</tbody></table>
<p>필수 조건: 무주택 세대주, 국민주택규모(85㎡) 이하 또는 기준시가 4억원 이하 주택, 주민등록등본 주소지 전입 완료 + 임대차계약서 사본 + 계좌이체 내역서 제출.</p></section>"""
        (DIST / "p" / f"{slug}.html").write_text(_render_page(title, desc, f"p/{slug}.html", body, []), encoding="utf-8")
        urls.append(f"{BASE_URL}/p/{slug}.html")
        rent_links.append((f"월세 {rent_man}만 환급({r17}만)", f"p/{slug}.html"))

    # 3. High-Impact 12/31 Deadline Guides (6)
    guides = [
        ("dec31-checklist", "12월 31일 전 챙길 것: 2026 연말정산 막판 체크리스트 5가지",
         "연금저축·IRP 900만원 입금, 고향사랑기부금 10만원, 체크카드 전환, 주택청약 월 25만원, 안경·렌즈 영수증 정리.",
         "연말정산 공제 대상은 12월 31일 결제·입금 완료분까지입니다. 1월이 되면 되돌릴 수 없으므로 ① 연금저축·IRP 추가납입(최대 148.5만원 환급) ② 고향사랑기부금 10만원(10만원 전액 환급+3만원 답례품) ③ 25% 초과분 체크카드 결제 전환 ④ 주택청약 무주택 확인서 등록 ⑤ 안경·콘택트렌즈 구입 영수증(1인 연 50만원)을 반드시 12월 안에 챙기세요."),
        ("irp-pension-900", "2026 연금저축 600만 + IRP 300만 = 900만원 세액공제 148.5만원 환급 전략",
         "총급여 5,500만원 이하 16.5%(148.5만원), 초과 13.2%(118.8만원) 세액공제 완벽 가이드.",
         "연금저축펀드 단독은 600만원 한도, IRP 단독 또는 합산은 최대 900만원까지 세액공제됩니다. 중도해지 시 기타소득세 16.5%가 부과되므로 여유자금 범위에서 납입하는 것이 핵심입니다."),
        ("hometown-100k", "고향사랑기부금 10만원 전액 환급 + 3만원 답례품 받는 법 (실질 수익률 30%)",
         "직장인이라면 무조건 챙겨야 하는 10만원 100% 세액공제 + 3만원 지역 특산물 무료 수령 방법.",
         "고향사랑e음 또는 은행 앱에서 본인 주소지 외 지자체에 10만원을 기부하면 연말정산에서 10만원 전액을 세액공제로 돌려받고, 추가로 3만원 상당의 한우·쌀·상품권 등 답례품을 받을 수 있습니다."),
        ("medical-3pct", "연말정산 의료비 3% 문턱 넘기는 법 — 맞벌이 부부 몰아주기 & 안경·실손보험 주의",
         "총급여 3% 초과분 15% 세액공제, 맞벌이 저소득자 몰아주기 전략과 실손보험금 차감 규정.",
         "의료비는 총급여의 3%를 초과한 금액부터 15% 세액공제되므로, 맞벌이 부부는 연봉이 낮은 배우자 카드로 몰아 써야 3% 문턱을 쉽게 넘겨 환급액을 키울 수 있습니다. 단, 실손보험으로 보전받은 금액은 제외해야 합니다."),
        ("housing-250k", "주택청약저축 연 300만원(월 25만원) 소득공제 조건 — 무주택확인서 제출 필수",
         "총급여 7,000만원 이하 무주택 세대주 납입액 40%(최대 120만원) 소득공제 방법.",
         "납입 인정 한도가 월 25만원(연 300만원)으로 상향되어 최대 120만원 소득공제가 가능합니다. 은행 앱에서 '무주택확인서'를 등록해 두어야 홈택스 간소화에 자동 반영됩니다."),
        ("dependent-150", "연말정산 부양가족 인적공제 1인당 150만원 — 소득요건 100만원·근로소득 500만원 기준",
         "부모님·배우자·자녀 인적공제 나이·소득 기준과 맞벌이 부부 중복공제 가산세 예방법.",
         "기본공제 대상자는 연간 소득금액 합계 100만원 이하(근로소득만 있으면 총급여 500만원 이하)여야 하며, 맞벌이 부부가 자녀나 부모님을 중복 공제하면 추후 가산세가 부과되므로 반드시 한쪽으로 합의해야 합니다."),
    ]
    for slug, title, desc, content in guides:
        body = f"""<section class="card"><span class="pill">2026 연말정산 핵심 절세</span><h2>{html.escape(title)}</h2><p>{html.escape(content)}</p><p>👉 <a href="{BASE_URL}/"><strong>연말정산 환급액 모의계산기로 돌아가기 →</strong></a></p></section>"""
        (DIST / "p" / f"{slug}.html").write_text(_render_page(title, desc, f"p/{slug}.html", body, []), encoding="utf-8")
        urls.append(f"{BASE_URL}/p/{slug}.html")
        guide_links.append((title.split("—")[0].strip(), f"p/{slug}.html"))

    # 4. Interactive Index
    home_body = f"""
<div class="grid2">
  <section class="card" id="card">
    <span class="pill">1. 카드 25% 황금비율</span>
    <h2>신용·체크카드 공제 & 환급 계산기</h2>
    <label>연간 총급여 (만원)<input id="ySal" type="number" value="4800"></label>
    <label>신용카드 연간 사용액 (만원)<input id="yCre" type="number" value="1500"></label>
    <label>체크카드·현금영수증 사용액 (만원)<input id="yChk" type="number" value="900"></label>
    <label>전통시장·대중교통 (만원)<input id="yMkt" type="number" value="200"></label>
    <label>기본공제 받는 20세 이하 자녀
      <select id="yKid"><option value="0">없음</option><option value="1">1명</option><option value="2">2명 이상</option></select>
    </label>
    <button class="btn" onclick="calcCard()">카드 공제·환급액 계산</button>
    <div class="res" id="cOut"></div>
  </section>

  <section class="card" id="irp">
    <span class="pill">2. 연금저축·IRP·월세·고향기부</span>
    <h2>12월 막판 세액공제 환급 합계</h2>
    <label>연간 총급여 구간
      <select id="sTier"><option value="low">5,500만원 이하 (연금 16.5% · 월세 17%)</option><option value="mid">5,500만~8,000만원 (연금 13.2% · 월세 15%)</option><option value="high">8,000만원 초과 (연금 13.2% · 월세 불가)</option></select>
    </label>
    <label>연금저축 + IRP 연간 납입액 (만원, 최대 900)<input id="sIrp" type="number" value="600"></label>
    <label>월세 연간 납입액 (만원, 최대 1000)<input id="sRent" type="number" value="600"></label>
    <label>고향사랑기부금 (만원, 10만원 추천)<input id="sDon" type="number" value="10"></label>
    <button class="btn" onclick="calcCredits()">예상 총 환급액 계산</button>
    <div class="res" id="sOut"></div>
  </section>
</div>

<section class="card" id="directory">
  <h2>연봉별·월세별 연말정산 상세표 ({len(urls)-1}페이지)</h2>
  <h3>연봉별 카드 25% 기준액 & 최대 환급표</h3>
  <div class="linklist">{''.join(f'<a href="{u}">{html.escape(t)}</a>' for t, u in sal_links)}</div>
  <h3>월세 금액별 세액공제 환급표</h3>
  <div class="linklist">{''.join(f'<a href="{u}">{html.escape(t)}</a>' for t, u in rent_links)}</div>
  <h3>12월 31일 마감 전 필수 절세 가이드</h3>
  <div class="linklist">{''.join(f'<a href="{u}">{html.escape(t)}</a>' for t, u in guide_links)}</div>
</section>
""" + """
<script>
function fmt(n){return Math.round(n).toLocaleString('ko-KR');}
function calcCard(){
  const sal=+document.getElementById('ySal').value||0;
  const cre=+document.getElementById('yCre').value||0;
  const chk=+document.getElementById('yChk').value||0;
  const mkt=+document.getElementById('yMkt').value||0;
  const cut=sal*0.25;
  const creOver=Math.max(0, cre-cut);
  const remCut=Math.max(0, cut-cre);
  const chkOver=Math.max(0, chk-remCut);
  const kid=+document.getElementById('yKid').value||0;
  const lim=sal<=7000?300+50*kid:250+25*kid;
  const mktOver=Math.max(0, mkt-Math.max(0, remCut-chk));
  const raw=creOver*0.15 + chkOver*0.30 + mktOver*0.40;
  const baseDed=Math.min(lim, raw);
  const addDed=Math.min(Math.max(0, raw-lim), mkt*0.40, sal<=7000?300:200);
  const totDed=baseDed+addDed;
  const rate=sal<=3000?0.066:(sal<=7000?0.165:(sal<=10000?0.264:0.385));
  const refund=totDed*rate;
  document.getElementById('cOut').innerHTML=
    `총급여 25% 기준선: <strong>${fmt(cut)}만원</strong> (현재 총사용 ${fmt(cre+chk+mkt)}만원)<br>`+
    `예상 소득공제액: <strong>약 ${fmt(totDed)}만원</strong> (기본 ${fmt(baseDed)}만 + 추가 ${fmt(addDed)}만)<br>`+
    `예상 절세액: <strong>약 ${fmt(refund*10000)}원</strong>`;
}
function calcCredits(){
  const t=document.getElementById('sTier').value;
  const irp=Math.min(900, +document.getElementById('sIrp').value||0);
  const rent=Math.min(1000, +document.getElementById('sRent').value||0);
  const don=+document.getElementById('sDon').value||0;
  const irpR=t==='low'?0.165:0.132;
  const rentR=t==='low'?0.17:(t==='mid'?0.15:0);
  const rIrp=irp*irpR;
  const rRent=rent*rentR;
  const rDon=Math.min(10, don) + Math.max(0, don-10)*0.165;
  const tot=rIrp+rRent+rDon;
  document.getElementById('sOut').innerHTML=
    `연금·IRP 환급: 약 ${fmt(rIrp*10000)}원 · 월세 환급: 약 ${fmt(rRent*10000)}원 · 기부금: 약 ${fmt(rDon*10000)}원<br>`+
    `세액공제 총 예상 환급액: <strong>약 ${fmt(tot*10000)}원</strong>`;
}
calcCard();calcCredits();
</script>
"""
    home_faq = [
        ("2026 연말정산 신용카드와 체크카드 황금비율은?", "총급여의 25%까지는 할인·포인트 혜택이 좋은 신용카드를 쓰고, 25% 초과분부터 공제율이 2배(30%)인 체크카드·현금영수증을 쓰는 것이 가장 유리합니다."),
        ("연말정산 환급을 가장 크게 늘리는 12월 막판 항목은?", "연금저축·IRP 합산 900만원 납입(최대 148.5만원 환급), 고향사랑기부금 10만원(전액 환급+3만원 답례품), 월세 세액공제(최대 170만원) 3가지입니다."),
    ]
    (DIST / "index.html").write_text(
        _render_page(
            "2026 연말정산 환급액·신용카드 25% 황금비율·월세·IRP 무료 계산기",
            "연봉별 신용카드 vs 체크카드 25% 기준액, 연금저축·IRP 900만원 세액공제, 월세 세액공제 17%, 고향사랑기부금 환급액을 10초 만에 계산하세요.",
            "",
            home_body,
            home_faq,
        ),
        encoding="utf-8",
    )

    (DIST / "ads.txt").write_text(f"google.com, {ADSENSE_CLIENT.replace('ca-', '')}, DIRECT, f08c47fec0942fa0\n", encoding="utf-8")
    (DIST / GSC_FILE).write_text(GSC_CONTENT, encoding="utf-8")
    (DIST / f"{INDEXNOW_KEY}.txt").write_text(INDEXNOW_KEY, encoding="utf-8")
    (DIST / "robots.txt").write_text(f"User-agent: *\nAllow: /\nSitemap: {BASE_URL}/sitemap.xml\n", encoding="utf-8")
    sm = '<?xml version="1.0" encoding="UTF-8"?>\n<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">\n' + "\n".join(f"  <url><loc>{u}</loc><lastmod>{TODAY}</lastmod></url>" for u in urls) + "\n</urlset>\n"
    (DIST / "sitemap.xml").write_text(sm, encoding="utf-8")
    print(f"Built yearend-tax-kr: {len(urls)} pages -> {DIST}")


if __name__ == "__main__":
    main()
