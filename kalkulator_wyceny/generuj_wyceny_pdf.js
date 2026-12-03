'use strict';

const fs = require('node:fs');
const path = require('node:path');
const os = require('node:os');
const { execFileSync } = require('node:child_process');
const { pathToFileURL } = require('node:url');
const P = require('./pricing.js');

function resolveBrowser() {
  const candidates = [
    process.env.CHROME_PATH,
    'C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe',
    'C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe',
    '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
    '/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge'
  ].filter(Boolean);
  for (const candidate of candidates) {
    if (fs.existsSync(candidate)) return candidate;
  }
  throw new Error('Nie znaleziono Chrome ani Edge do wygenerowania PDF.');
}

const CHROME_PATH = resolveBrowser();
const ROOT_DIR = path.resolve(__dirname, '..');

const LOGO_SVG = `
<svg width="42" height="38" viewBox="0 0 64 58" fill="none" xmlns="http://www.w3.org/2000/svg">
  <polygon points="14,4 50,4 61,19 32,54 3,19" fill="#E6F2FA" stroke="#1E6B9E" stroke-width="2.5" stroke-linejoin="round"/>
  <polygon points="14,4 32,4 22,19 3,19" fill="#9BC8E4"/>
  <polygon points="32,4 50,4 61,19 42,19" fill="#4B97C7"/>
  <polygon points="22,19 42,19 32,4" fill="#6FB1DA"/>
  <polygon points="3,19 22,19 32,54" fill="#2A79AD"/>
  <polygon points="22,19 42,19 32,54" fill="#1E6B9E"/>
  <polygon points="42,19 61,19 32,54" fill="#12395B"/>
</svg>`;

function esc(val) {
  return String(val == null ? '' : val)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function buildHtmlDocument(doc) {
  const meta = P.OFFER_DATA.meta;
  const hero = doc.hero;
  const lines = doc.primaryCalc.lineItems;
  const money = doc.formatMoney || P.formatPLN;
  const exclusions = doc.exclusions || P.OFFER_DATA.EXCLUSIONS;
  const ui = Object.assign({
    htmlLang: 'pl',
    kicker: 'Wycena audytu greenwashingu',
    dateLabel: 'Data wyceny',
    quoteDate: doc.quoteDate || '2 grudnia 2026 r.',
    basisPrefix: 'Podstawa: informacja handlowa z ',
    basisDate: meta.offerDate,
    basisSuffix: ' Stawki orientacyjne. Dokument nie jest ofertą w rozumieniu art. 66 § 1 Kodeksu cywilnego.',
    nettoWord: 'netto',
    calcHeading: 'Kalkulacja wariantu rekomendowanego (ceny netto i brutto)',
    colItem: 'Pozycja wyceny',
    colNet: 'Netto',
    colVat: 'VAT',
    colGross: 'Brutto',
    totalLabel: 'RAZEM (przykładowy podział: 50% przed startem i 50% po raporcie)',
    pillDelivery: 'Termin realizacji',
    pillWorkshop: 'Warsztat z ekspertem',
    pillEvidence: 'Limit dowodów',
    evidenceValue: function (pages) { return 'do ' + pages + ' stron'; },
    pillPayment: 'Zaliczka / po raporcie',
    paymentValue: function (a, b) { return money(a) + ' / ' + money(b) + ' netto'; },
    colVariant: 'Wariant / Opcja',
    colScope: 'Zakres i założenia',
    colTimeline: 'Termin',
    colGrossVat: 'Brutto (23%)',
    termsTitle: 'Warunki realizacji i płatności',
    terms: [
      'Stawki i zakres są orientacyjne. Prace zaczynają się po umowie albo pisemnym potwierdzeniu zamówienia.',
      'Przykładowe rozliczenie: 50% przed rozpoczęciem prac, 50% po dostarczeniu raportu. Ostateczny podział określa umowa.',
      'Bieg terminu liczony w dniach roboczych od przekazania kompletu materiałów i dowodów.',
      'W cenie 1 runda uwag redakcyjnych zgłoszonych w ciągu 5 dni rob. (kolejna: 500 zł netto/h).',
      'Raport wskazuje statusy Czerwony (do usunięcia/zastąpienia) i Pomarańczowy (do zawężenia) wraz z podstawą prawną.'
    ],
    exclusionsTitle: 'Czego audyt nie obejmuje',
    footerLeft: 'ESG Institute · Wycena audytu greenwashingu',
    footerRight: 'Dokument sporządzony kalkulatorem wyceny na podstawie informacji handlowej z ' + meta.offerDate
  }, doc.ui || {});
  const contact = Object.assign({
    company: meta.company,
    address: meta.address,
    website: meta.website,
    contactName: meta.contactName,
    contactEmail: meta.contactEmail,
    contactPhone: meta.contactPhone
  }, doc.contact || {});

  return `<!DOCTYPE html>
<html lang="${esc(ui.htmlLang)}">
<head>
<meta charset="utf-8" />
<title>${esc(doc.title)}</title>
<style>
  @page {
    size: A4;
    margin: 13mm 14mm 15mm 14mm;
  }
  * { box-sizing: border-box; }
  html, body {
    margin: 0;
    padding: 0;
    color: #172330;
    background: #FFFFFF;
    font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif;
    font-size: 9.5pt;
    line-height: 1.42;
  }
  .top-accent {
    height: 4px;
    background: linear-gradient(90deg, #12395B 0%, #1E6B9E 65%, #4EA1D3 100%);
    margin-bottom: 12px;
    -webkit-print-color-adjust: exact;
    print-color-adjust: exact;
  }
  .doc-header {
    display: flex;
    justify-content: space-between;
    align-items: center;
    border-bottom: 1.5px solid #D5E0EA;
    padding-bottom: 10px;
    margin-bottom: 14px;
  }
  .brand {
    display: flex;
    align-items: center;
    gap: 10px;
  }
  .wordmark {
    display: flex;
    flex-direction: column;
    line-height: 1.05;
  }
  .wordmark strong {
    font-size: 16pt;
    letter-spacing: 0.22em;
    color: #12395B;
  }
  .wordmark span {
    font-size: 7.5pt;
    letter-spacing: 0.24em;
    color: #1E6B9E;
    font-weight: 700;
    margin-top: 2px;
  }
  .doc-tag {
    text-align: right;
    flex-shrink: 0;
  }
  .doc-tag .kicker {
    font-size: 8.5pt;
    font-weight: 700;
    letter-spacing: 0.12em;
    text-transform: uppercase;
    color: #1E6B9E;
  }
  .doc-tag .date-line {
    font-size: 8.2pt;
    color: #5A6B7C;
    margin-top: 2px;
    line-height: 1.35;
  }
  h1.main-title {
    margin: 0 0 4px;
    font-size: 17pt;
    line-height: 1.2;
    color: #12395B;
  }
  p.subtitle {
    margin: 0 0 12px;
    font-size: 9.5pt;
    color: #4B5D6F;
  }
  .grid-2 {
    display: grid;
    grid-template-columns: 1fr 1fr;
    gap: 10px;
    margin-bottom: 12px;
  }
  .info-card {
    border: 1px solid #D5E0EA;
    border-radius: 8px;
    padding: 9px 11px;
    background: #FAFBFD;
    break-inside: avoid;
    -webkit-print-color-adjust: exact;
    print-color-adjust: exact;
  }
  .info-card h3 {
    margin: 0 0 5px;
    font-size: 8.5pt;
    text-transform: uppercase;
    letter-spacing: 0.06em;
    color: #1E6B9E;
  }
  .info-card p, .info-card ul {
    margin: 0;
    font-size: 8.8pt;
    color: #1F2E3D;
  }
  .info-card ul {
    padding-left: 15px;
  }
  .info-card li { margin-bottom: 2px; }

  .hero-box {
    background: linear-gradient(135deg, #12395B 0%, #1E6B9E 100%);
    color: #FFFFFF;
    border-radius: 10px;
    padding: 13px 16px;
    margin-bottom: 12px;
    break-inside: avoid;
    -webkit-print-color-adjust: exact;
    print-color-adjust: exact;
  }
  .hero-top {
    display: flex;
    justify-content: space-between;
    align-items: flex-start;
    gap: 12px;
  }
  .hero-kicker {
    font-size: 8pt;
    text-transform: uppercase;
    letter-spacing: 0.1em;
    opacity: 0.85;
    font-weight: 700;
  }
  .hero-title {
    font-size: 13.5pt;
    font-weight: 700;
    margin: 2px 0 3px;
  }
  .hero-desc {
    font-size: 8.8pt;
    opacity: 0.92;
  }
  .hero-price {
    text-align: right;
    flex-shrink: 0;
    max-width: 245px;
  }
  .hero-price .netto {
    font-size: 18pt;
    font-weight: 800;
    line-height: 1.1;
    white-space: nowrap;
  }
  .hero-price .brutto {
    font-size: 8.4pt;
    opacity: 0.92;
    margin-top: 3px;
    line-height: 1.3;
  }
  .hero-pills {
    display: grid;
    grid-template-columns: repeat(4, 1fr);
    gap: 8px;
    margin-top: 10px;
    padding-top: 9px;
    border-top: 1px solid rgba(255,255,255,0.22);
  }
  .hero-pill span {
    display: block;
    font-size: 7.5pt;
    opacity: 0.82;
  }
  .hero-pill strong {
    display: block;
    font-size: 9pt;
    margin-top: 1px;
  }

  .section-block {
    margin-bottom: 12px;
    break-inside: avoid;
  }
  .section-heading {
    margin: 0 0 6px;
    font-size: 10.5pt;
    color: #12395B;
    border-left: 3px solid #1E6B9E;
    padding-left: 8px;
  }

  table.quote-table {
    width: 100%;
    border-collapse: collapse;
    font-size: 8.8pt;
    margin-bottom: 8px;
  }
  table.quote-table th,
  table.quote-table td {
    padding: 6px 8px;
    border-bottom: 1px solid #D5E0EA;
    vertical-align: top;
    text-align: left;
  }
  table.quote-table th {
    background: #F0F6FA;
    color: #12395B;
    font-weight: 700;
    font-size: 8.2pt;
    -webkit-print-color-adjust: exact;
    print-color-adjust: exact;
  }
  table.quote-table td.num,
  table.quote-table th.num {
    text-align: right;
    white-space: nowrap;
  }
  table.quote-table tr.total-row td {
    background: #F4F9FD;
    font-weight: 700;
    color: #12395B;
    border-top: 1.5px solid #1E6B9E;
    border-bottom: 1.5px solid #1E6B9E;
    -webkit-print-color-adjust: exact;
    print-color-adjust: exact;
  }
  table.quote-table tr.highlight-row td {
    background: #EAF4FB;
    -webkit-print-color-adjust: exact;
    print-color-adjust: exact;
  }
  .sub-detail {
    display: block;
    font-size: 7.8pt;
    color: #5A6B7C;
    margin-top: 1px;
  }

  .alert-box {
    border-radius: 8px;
    padding: 8px 11px;
    font-size: 8.6pt;
    margin-bottom: 10px;
    break-inside: avoid;
    -webkit-print-color-adjust: exact;
    print-color-adjust: exact;
  }
  .alert-box.warn {
    background: #FEF3C7;
    border: 1px solid #F59E0B;
    color: #78350F;
  }
  .alert-box.info {
    background: #F0F6FA;
    border: 1px solid #B6C7D8;
    color: #12395B;
  }
  .alert-box strong {
    display: block;
    margin-bottom: 2px;
  }

  .terms-grid {
    display: grid;
    grid-template-columns: 1fr 1fr;
    gap: 10px;
    margin-bottom: 10px;
    break-inside: avoid;
  }
  .terms-box {
    border: 1px solid #D5E0EA;
    border-radius: 8px;
    padding: 8px 11px;
    font-size: 8.3pt;
  }
  .terms-box strong {
    display: block;
    color: #12395B;
    margin-bottom: 4px;
    font-size: 8.8pt;
  }
  .terms-box ul {
    margin: 0;
    padding-left: 15px;
  }
  .terms-box li { margin-bottom: 2px; }

  .contact-banner {
    background: #1E6B9E;
    color: #FFFFFF;
    border-radius: 8px;
    padding: 10px 14px;
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 12px;
    font-size: 8.8pt;
    break-inside: avoid;
    -webkit-print-color-adjust: exact;
    print-color-adjust: exact;
  }
  .contact-banner strong { font-size: 9.5pt; }
  .contact-right { text-align: right; }

  .page-footer {
    margin-top: 8px;
    font-size: 7.8pt;
    color: #6B7B8C;
    display: flex;
    justify-content: space-between;
  }
</style>
</head>
<body>
  <div class="top-accent"></div>

  <header class="doc-header">
    <div class="brand">
      ${LOGO_SVG}
      <div class="wordmark">
        <strong>ESG</strong>
        <span>INSTITUTE</span>
      </div>
    </div>
    <div class="doc-tag">
      <div class="kicker">${esc(ui.kicker)}</div>
      <div class="date-line">${esc(ui.dateLabel)}: ${esc(ui.quoteDate)}<br/>${esc(ui.basisPrefix)}${esc(ui.basisDate)}${esc(ui.basisSuffix)}</div>
    </div>
  </header>

  <h1 class="main-title">${esc(doc.title)}</h1>
  <p class="subtitle">${esc(doc.subtitle)}</p>

  <div class="grid-2">
    ${doc.metaCards.map(card => `
      <div class="info-card">
        <h3>${esc(card.heading)}</h3>
        ${card.bodyHtml}
      </div>
    `).join('')}
  </div>

  <div class="hero-box">
    <div class="hero-top">
      <div>
        <div class="hero-kicker">${esc(hero.kicker)}</div>
        <div class="hero-title">${esc(hero.title)}</div>
        <div class="hero-desc">${esc(hero.description)}</div>
      </div>
      <div class="hero-price">
        <div class="netto">${esc(money(doc.primaryCalc.totals.netto))} ${esc(ui.nettoWord)}</div>
        <div class="brutto">${esc(hero.bruttoLabel)}</div>
      </div>
    </div>
    <div class="hero-pills">
      <div class="hero-pill"><span>${esc(ui.pillDelivery)}</span><strong>${esc(doc.primaryCalc.delivery.workingDaysLabel)}</strong></div>
      <div class="hero-pill"><span>${esc(ui.pillWorkshop)}</span><strong>${esc(doc.primaryCalc.delivery.workshopLabel)}</strong></div>
      <div class="hero-pill"><span>${esc(ui.pillEvidence)}</span><strong>${esc(ui.evidenceValue(doc.primaryCalc.delivery.evidenceLimitPages))}</strong></div>
      <div class="hero-pill"><span>${esc(ui.pillPayment)}</span><strong>${esc(ui.paymentValue(doc.primaryCalc.paymentSchedule.tranche1Netto, doc.primaryCalc.paymentSchedule.tranche2Netto))}</strong></div>
    </div>
  </div>

  <div class="section-block">
    <h2 class="section-heading">${esc(ui.calcHeading)}</h2>
    <table class="quote-table">
      <thead>
        <tr>
          <th>${esc(ui.colItem)}</th>
          <th class="num">${esc(ui.colNet)}</th>
          <th class="num">${esc(ui.colVat)} (${Math.round(doc.primaryCalc.totals.vatRate * 100)}%)</th>
          <th class="num">${esc(ui.colGross)}</th>
        </tr>
      </thead>
      <tbody>
        ${lines.map(item => {
          const vat = Math.round((item.totalNetto * doc.primaryCalc.totals.vatRate + Number.EPSILON) * 100) / 100;
          const brutto = Math.round((item.totalNetto + vat + Number.EPSILON) * 100) / 100;
          return `
            <tr>
              <td><strong>${esc(item.label)}</strong><span class="sub-detail">${esc(item.detail)}</span></td>
              <td class="num">${esc(money(item.totalNetto))}</td>
              <td class="num">${esc(money(vat))}</td>
              <td class="num">${esc(money(brutto))}</td>
            </tr>`;
        }).join('')}
        <tr class="total-row">
          <td>${esc(ui.totalLabel)}</td>
          <td class="num">${esc(money(doc.primaryCalc.totals.netto))}</td>
          <td class="num">${esc(money(doc.primaryCalc.totals.vatAmount))}</td>
          <td class="num">${esc(money(doc.primaryCalc.totals.brutto))}</td>
        </tr>
      </tbody>
    </table>
  </div>

  ${doc.alerts.map(a => `
    <div class="alert-box ${esc(a.kind)}">
      <strong>${esc(a.title)}</strong>
      ${esc(a.text)}
    </div>
  `).join('')}

  <div class="section-block">
    <h2 class="section-heading">${esc(doc.variantsHeading)}</h2>
    <table class="quote-table">
      <thead>
        <tr>
          <th>${esc(ui.colVariant)}</th>
          <th>${esc(ui.colScope)}</th>
          <th class="num">${esc(ui.colTimeline)}</th>
          <th class="num">${esc(ui.colNet)}</th>
          <th class="num">${esc(ui.colGrossVat)}</th>
        </tr>
      </thead>
      <tbody>
        ${doc.variants.map(v => `
          <tr${v.highlight ? ' class="highlight-row"' : ''}>
            <td><strong>${esc(v.name)}</strong></td>
            <td>${esc(v.scope)}</td>
            <td class="num">${esc(v.timeline)}</td>
            <td class="num"><strong>${esc(money(v.calc.totals.netto))}</strong></td>
            <td class="num">${esc(money(v.calc.totals.brutto))}</td>
          </tr>
        `).join('')}
      </tbody>
    </table>
    <div style="font-size:8.2pt; color:#5A6B7C;">${esc(doc.addonsFooterNote)}</div>
  </div>

  <div class="terms-grid">
    <div class="terms-box">
      <strong>${esc(ui.termsTitle)}</strong>
      <ul>
        ${ui.terms.map(item => `<li>${esc(item)}</li>`).join('')}
      </ul>
    </div>
    <div class="terms-box">
      <strong>${esc(ui.exclusionsTitle)}</strong>
      <ul>
        ${exclusions.map(e => `<li>${esc(e)}</li>`).join('')}
      </ul>
    </div>
  </div>

  <div class="contact-banner">
    <div>
      <strong>${esc(contact.company)}</strong><br/>
      ${esc(contact.address)} · ${esc(contact.website)}
    </div>
    <div class="contact-right">
      <strong>${esc(contact.contactName)}</strong><br/>
      ${esc(contact.contactEmail)} · ${esc(contact.contactPhone)}
    </div>
  </div>

  <div class="page-footer">
    <span>${esc(ui.footerLeft)}</span>
    <span>${esc(ui.footerRight)}</span>
  </div>
</body>
</html>`;
}

function renderPdf(html, outPdfPath) {
  const tmpHtml = path.join(os.tmpdir(), `esg_wycena_${Date.now()}_${Math.random().toString(36).slice(2)}.html`);
  fs.writeFileSync(tmpHtml, html, 'utf8');
  try {
    execFileSync(CHROME_PATH, [
      '--headless=new',
      '--disable-gpu',
      '--no-pdf-header-footer',
      `--print-to-pdf=${outPdfPath}`,
      pathToFileURL(tmpHtml).href
    ], { stdio: 'pipe' });
  } finally {
    if (fs.existsSync(tmpHtml)) fs.unlinkSync(tmpHtml);
  }
}

function generateAll(target) {
  target = target || 'all';
  const out = {};
  if (target === 'all' || target === 'erste') {
  // === 1. ERSTE LEASING S.A. (Wariant B) ===
  const ersteStandard = P.calculateOneOff({ mode: 'scope', scopeType: 'website', sites: 1, subpages: 24, evidencePages: 120 });
  const ersteCompactPlus10 = P.calculateOneOff({ mode: 'manual', packageId: 'compact', extraSubpagesPacks10: 1, evidencePages: 80 });
  const ersteStandardDict = P.calculateOneOff({ mode: 'scope', scopeType: 'website', sites: 1, subpages: 24, dictionary: true, evidencePages: 120 });
  const ersteStandardEN = P.calculateOneOff({ mode: 'scope', scopeType: 'website', sites: 1, subpages: 24, english: true, evidencePages: 120 });
  const ersteExpress = P.calculateOneOff({ mode: 'scope', scopeType: 'website', sites: 1, subpages: 24, express: true, evidencePages: 120 });
  const ersteShortReview = P.calculateOneOff({ mode: 'manual', packageId: 'przeglad', evidencePages: 50 });

  const ersteHtml = buildHtmlDocument({
    title: 'Wycena audytu regulacyjnego greenwashingu — Erste Leasing S.A.',
    subtitle: 'Wycena sporządzona wg oferty Wariant B (z 29 listopada 2026 r.) na podstawie przeglądu witryny https://www.erste.pl/erste-leasing z 24 listopada 2026 r.',
    metaCards: [
      {
        heading: 'Badany podmiot',
        bodyHtml: `<p><strong>Erste Leasing S.A.</strong> (grupa Erste Bank Polska S.A., poprzednio Santander Leasing S.A.)<br/>ul. Kolorowa 8, 60-198 Poznań · KRS 0000026084 · NIP 521-12-95-779<br/>Kanały: B2B oraz B2C (konsumenci).</p>`
      },
      {
        heading: 'Zbadany zakres materiału',
        bodyHtml: `<ul>
          <li><strong>1 serwis WWW</strong> (<code>erste.pl/erste-leasing</code>), łącznie <strong>24 unikalne podstrony</strong> (strona główna, hub <code>/zielone-rozwiazania</code> + 10 podstron ofertowych, 4 usługi cyfrowe, 4 karty PV/EBI, 4 podstrony informacyjne; bez regulaminów i RODO).</li>
          <li><strong>4 główne przypadki naruszeń</strong> oraz załączone PDF: ISO 14001:2015, Kodeks ESG dla dostawców, Skonsolidowane sprawozdanie zarządu za 2025 r., Sprawozdanie finansowe za 2025 r.</li>
        </ul>`
      }
    ],
    hero: {
      kicker: 'Rekomendowany pakiet dla pełnego zakresu (24 podstrony) — Wariant B',
      title: ersteStandard.selectedPackage.name,
      description: 'W ofercie Wariant B pakiet Standard obejmuje do 45 podstron (1 serwis) oraz do 120 stron dokumentacji dowodowej — mieści więc cały 24-podstronowy zakres Erste Leasing bez wyceny Enterprise.',
      bruttoLabel: `${P.formatPLN(ersteStandard.totals.brutto)} brutto (VAT 23%)`
    },
    primaryCalc: ersteStandard,
    alerts: [
      {
        kind: 'info',
        title: 'Korzystny limit dokumentacji dowodowej (120 stron) w pakiecie Standard',
        text: 'Pakiet Standard (Wariant B) obejmuje analizę do 120 stron dokumentacji dowodowej wskazanej przez Zamawiającego. Pozwala to ująć certyfikat ISO 14001:2015, Kodeks ESG dla dostawców oraz wybrane fragmenty Skonsolidowanego sprawozdania zarządu za 2025 r. (np. s. 201), bez potrzeby badania pełnego sprawozdania finansowego. Limit podstron nie obejmuje regulaminów, polityk RODO/cookies ani formularzy.'
      }
    ],
    variantsHeading: 'Warianty cenowe i opcje rozszerzenia dla Erste Leasing S.A.',
    variants: [
      {
        name: 'Strona www Standard (pełne 24 podstrony) — rekomendowany',
        scope: 'Cały zbadany zakres (24 podstrony, limit do 45), warsztat z ekspertem 90 min., do 120 str. dowodów.',
        timeline: ersteStandard.delivery.workingDaysLabel,
        calc: ersteStandard,
        highlight: true
      },
      {
        name: 'Strona www Compact + pakiet +10 podstron (wariant ekonomiczny)',
        scope: 'Compact (do 20 podstron, 16 500 zł) + 1 dodatkowy pakiet +10 podstron (+2 500 zł) = pokrycie 30 podstron, warsztat 60 min., dowody 80 str.',
        timeline: ersteCompactPlus10.delivery.workingDaysLabel,
        calc: ersteCompactPlus10
      },
      {
        name: 'Standard + Słownik dozwolonych twierdzeń (do 40 haseł)',
        scope: 'Pakiet Standard (24 podstrony, do 120 str. dowodów) + słownik gotowych bezpiecznych sformułowań (+8 000 zł).',
        timeline: ersteStandardDict.delivery.workingDaysLabel,
        calc: ersteStandardDict
      },
      {
        name: 'Standard z werdyktem i zdaniami po angielsku (+25%)',
        scope: 'Pełne 24 podstrony + werdykt i bezpieczne sformułowania w języku angielskim (np. dla centrali Erste Group).',
        timeline: ersteStandardEN.delivery.workingDaysLabel,
        calc: ersteStandardEN
      },
      {
        name: 'Standard w trybie Ekspres (+40%)',
        scope: 'Pełne 24 podstrony w skróconym o połowę czasie realizacji (bez warsztatu w cenie, po potwierdzeniu terminu).',
        timeline: ersteExpress.delivery.workingDaysLabel,
        calc: ersteExpress
      },
      {
        name: 'Audyt materiału przed publikacją (próbka)',
        scope: 'Wstępny audyt strony kampanii (do 3 podstron) albo do 10 haseł/kreacji (dowody do 50 str.).',
        timeline: ersteShortReview.delivery.workingDaysLabel,
        calc: ersteShortReview
      }
    ],
    addonsFooterNote: 'Opcje abonamentowe (umowa roczna): Starter (4 900 zł/mies., 15 jedn.) daje rabat -30% na audyt Standard (16 100 zł netto); Pro (11 900 zł/mies., 40 jedn., do 2 marek) daje rabat -40% na audyt Standard (13 800 zł netto) + 2 skany różnicowe do 45 podstron/rok. Dopłaty: +10 podstron +2 500 zł, warsztat +600 zł/h, poprawki +500 zł/h.'
  });

  const erstePdfPath = path.join(ROOT_DIR, 'ERSTE_LEASING', 'Wycena_Audytu_Greenwashingu_Erste_Leasing.pdf');
  renderPdf(ersteHtml, erstePdfPath);
  out.erstePdfPath = erstePdfPath;
  }

  if (target === 'all' || target === 'mowi') {
  // === 2. MOWI ASA / Mowi Poland S.A. ===
  const mowiComCompactEN = P.calculateOneOff({ mode: 'scope', scopeType: 'website', sites: 1, subpages: 20, english: true, evidencePages: 80 });
  const mowiComStdPL = P.calculateOneOff({ mode: 'scope', scopeType: 'website', sites: 1, subpages: 22, evidencePages: 120 });
  const mowiComStdEN = P.calculateOneOff({ mode: 'scope', scopeType: 'website', sites: 1, subpages: 22, english: true, evidencePages: 120 });
  const mowiPolandCompactPL = P.calculateOneOff({ mode: 'scope', scopeType: 'website', sites: 1, subpages: 19, evidencePages: 80 });
  const mowiBothEnterprisePL = P.calculateOneOff({ mode: 'manual', packageId: 'enterprise', evidencePages: 200 });
  const mowiBothEnterpriseEN = P.calculateOneOff({ mode: 'manual', packageId: 'enterprise', english: true, evidencePages: 200 });
  const mowiExpressEN = P.calculateOneOff({ mode: 'scope', scopeType: 'website', sites: 1, subpages: 22, english: true, express: true, evidencePages: 120 });

  const mowiHtml = buildHtmlDocument({
    title: 'Wycena audytu regulacyjnego greenwashingu — MOWI ASA / Mowi Poland S.A.',
    quoteDate: '2 grudnia 2026 r.',
    subtitle: 'Wycena sporządzona według informacji handlowej z 29 listopada 2026 r. dla witryny globalnej https://mowi.com/ oraz polskiej https://mowi.com/pl/.',
    metaCards: [
      {
        heading: 'Mowi ASA — globalna witryna (mowi.com)',
        bodyHtml: `<ul>
          <li><strong>Podmiot:</strong> Mowi ASA, Bergen, Norwegia (OSE, 26 krajów).</li>
          <li><strong>Zakres:</strong> 1 serwis anglojęzyczny, <strong>20 podstron w raporcie</strong> (22 w materiale źródłowym), <strong>7 obszarów ryzyka</strong> (prawo żywnościowe UE: rozp. 1169/2011, 1924/2006, 432/2012, 2018/848 oraz UPNPR/UZNK).</li>
          <li>Bez badania Annual Report 2025 / ESG Library (dowody do 120 str. w pakiecie Standard).</li>
        </ul>`
      },
      {
        heading: 'Mowi Poland S.A. — witryna PL (mowi.com/pl/)',
        bodyHtml: `<ul>
          <li><strong>Podmiot:</strong> Mowi Poland S.A., zakład przetwórstwa w Ustce.</li>
          <li><strong>Zakres:</strong> 1 serwis polskojęzyczny, <strong>~19 unikalnych podstron</strong> (O nas, Produkty, Mowi Feed, Mowi Farming, Zrównoważony rozwój, Kariera), <strong>13 przypadków naruszeń</strong> (EmpCo/ECGT, UPNPR, UZNK, rozp. 1169/2011 i 2018/848).</li>
          <li>Bez badania raportu rocznego grupy (dowody do 80 str. w Compact).</li>
        </ul>`
      }
    ],
    hero: {
      kicker: 'Rekomendowany wariant dla mowi.com (22 podstrony, werdykt i zdania po angielsku)',
      title: `${mowiComStdEN.selectedPackage.name} + język angielski (+25%)`,
      description: 'Pakiet Standard (do 45 podstron, do 120 str. dowodów) z zapasem obejmuje wszystkie 22 podstrony materiału źródłowego mowi.com oraz 7 obszarów ryzyka wraz z werdyktem i zdaniami zastępczymi po angielsku dla centrali Mowi ASA.',
      bruttoLabel: `${P.formatPLN(mowiComStdEN.totals.brutto)} brutto (VAT 23%) · przy fakturze na Norwegię (0%/NP): ${P.formatPLN(mowiComStdEN.totals.netto)}`
    },
    primaryCalc: mowiComStdEN,
    alerts: [
      {
        kind: 'info',
        title: 'Zakres łączny obu serwisów (mowi.com + mowi.com/pl/ = około 39–41 podstron)',
        text: 'Pakiet Enterprise obejmuje obecnie do 3 serwisów albo 100 podstron oraz do 200 stron dowodów. Połączenie mowi.com (22 podstrony) i mowi.com/pl/ (~19 podstron) mieści się w całości w limicie Enterprise BEZ dopłaty za drugi serwis: 39 000 zł netto (PL) albo 48 750 zł netto (z EN +25%) — z rezerwą na 3. serwis lokalny (np. rynek niemiecki, gdzie EmpCo obowiązuje od 27.09.2026 r.).'
      }
    ],
    variantsHeading: 'Porównanie wszystkich wariantów wyceny dla MOWI',
    variants: [
      {
        name: 'Wariant S1: mowi.com Standard (22 podstrony, raport PL)',
        scope: '1 serwis (mowi.com), Standard (do 45 podstron), warsztat 90 min., do 120 str. dowodów.',
        timeline: mowiComStdPL.delivery.workingDaysLabel,
        calc: mowiComStdPL
      },
      {
        name: 'Wariant S2: mowi.com Standard + EN (+25%) — rekomendowany',
        scope: 'Jak S1 + werdykt i bezpieczne sformułowania po angielsku dla Mowi ASA (+25%).',
        timeline: mowiComStdEN.delivery.workingDaysLabel,
        calc: mowiComStdEN,
        highlight: true
      },
      {
        name: 'Wariant C1: mowi.com Compact + EN (ściśle 20 podstron)',
        scope: 'Compact (limit równo 20 podstron, 80 str. dowodów, warsztat 60 min.) + EN (+25%).',
        timeline: mowiComCompactEN.delivery.workingDaysLabel,
        calc: mowiComCompactEN
      },
      {
        name: 'Wariant PL: mowi.com/pl/ Compact (Mowi Poland, ~19 podstron, raport PL)',
        scope: '1 serwis (mowi.com/pl/), Compact (do 20 podstron), warsztat 60 min., do 80 str. dowodów.',
        timeline: mowiPolandCompactPL.delivery.workingDaysLabel,
        calc: mowiPolandCompactPL
      },
      {
        name: 'Wariant E1: Oba serwisy Enterprise (mowi.com + /pl/, ~41 podstron, PL)',
        scope: 'Enterprise (do 3 serwisów / 100 podstron), warsztat 3 godz., do 200 str. dowodów (bez dopłaty za 2. serwis).',
        timeline: mowiBothEnterprisePL.delivery.workingDaysLabel,
        calc: mowiBothEnterprisePL
      },
      {
        name: 'Wariant E2: Oba serwisy Enterprise + EN (+25%)',
        scope: 'Enterprise dla obu witryn (~41 podstron) + werdykt i propozycje zdań po angielsku (+25%).',
        timeline: mowiBothEnterpriseEN.delivery.workingDaysLabel,
        calc: mowiBothEnterpriseEN
      },
      {
        name: 'Wariant S2 Ekspres: mowi.com Standard z EN (+25%) i Ekspres (+40%)',
        scope: 'Połowa czasu realizacji (5 dni rob., bez warsztatu w cenie, po potwierdzeniu terminu).',
        timeline: mowiExpressEN.delivery.workingDaysLabel,
        calc: mowiExpressEN
      }
    ],
    addonsFooterNote: 'Opcja abonamentu Pro (11 900 zł netto/mies., 40 jedn., do 2 marek): pełny audyt strony z rabatem -40% (Standard 13 800 zł zamiast 23 000 zł; Enterprise 23 400 zł zamiast 39 000 zł) oraz 2 skany różnicowe do 45 podstron rocznie w cenie.'
  });

  const mowiPdfPath = path.join(ROOT_DIR, 'MOWI', 'Wycena_Audytu_Greenwashingu_MOWI.pdf');
  renderPdf(mowiHtml, mowiPdfPath);
  out.mowiPdfPath = mowiPdfPath;
  }

  if (target === 'all' || target === 'mowi-en') {
    const enStd = localizeCalcEn(P.calculateOneOff({ mode: 'scope', scopeType: 'website', sites: 1, subpages: 22, english: true, evidencePages: 120 }));
    const enStdPl = localizeCalcEn(P.calculateOneOff({ mode: 'scope', scopeType: 'website', sites: 1, subpages: 22, evidencePages: 120 }));
    const enCompact = localizeCalcEn(P.calculateOneOff({ mode: 'scope', scopeType: 'website', sites: 1, subpages: 20, english: true, evidencePages: 80 }));
    const enPoland = localizeCalcEn(P.calculateOneOff({ mode: 'scope', scopeType: 'website', sites: 1, subpages: 19, evidencePages: 80 }));
    const enBoth = localizeCalcEn(P.calculateOneOff({ mode: 'manual', packageId: 'enterprise', evidencePages: 200 }));
    const enBothEn = localizeCalcEn(P.calculateOneOff({ mode: 'manual', packageId: 'enterprise', english: true, evidencePages: 200 }));
    const enExpress = localizeCalcEn(P.calculateOneOff({ mode: 'scope', scopeType: 'website', sites: 1, subpages: 22, english: true, express: true, evidencePages: 120 }));

    const mowiEnHtml = buildHtmlDocument({
      title: 'Pricing of a regulatory greenwashing audit — MOWI ASA / Mowi Poland S.A.',
      subtitle: 'Pricing prepared from the commercial information of 29 November 2026 for the global website https://mowi.com/ and the Polish website https://mowi.com/pl/.',
      formatMoney: formatMoneyEn,
      exclusions: [
        'Assurance of ESG reports and the audit of financial statements.',
        'Reconstruction of a life-cycle assessment (LCA), or calculation of a carbon footprint.',
        'Preparation of submissions to the Polish competition authority (UOKiK) and of opinions for contentious proceedings.',
        'A guarantee that a regulator will not challenge the communication.'
      ],
      ui: {
        htmlLang: 'en',
        kicker: 'Greenwashing audit pricing',
        dateLabel: 'Pricing date',
        quoteDate: '2 December 2026',
        basisPrefix: 'Basis: commercial information of ',
        basisDate: '29 November 2026.',
        basisSuffix: ' Indicative rates. This document is not an offer within the meaning of Article 66 § 1 of the Polish Civil Code.',
        nettoWord: 'net',
        calcHeading: 'Calculation of the recommended option (net and gross)',
        colItem: 'Pricing item',
        colNet: 'Net',
        colVat: 'VAT',
        colGross: 'Gross',
        totalLabel: 'TOTAL (illustrative split: 50% before the start and 50% on delivery of the report)',
        pillDelivery: 'Delivery time',
        pillWorkshop: 'Expert workshop',
        pillEvidence: 'Evidence limit',
        evidenceValue: function (pages) { return 'up to ' + pages + ' pages'; },
        pillPayment: 'Advance / on delivery',
        paymentValue: function (a, b) { return formatMoneyEn(a) + ' / ' + formatMoneyEn(b) + ' net'; },
        colVariant: 'Option',
        colScope: 'Scope and assumptions',
        colTimeline: 'Timing',
        colGrossVat: 'Gross (23%)',
        termsTitle: 'Delivery and payment',
        terms: [
          'The rates and the scope are indicative. Work starts after a contract or a written confirmation of the order.',
          'Illustrative settlement: 50% before work starts and 50% on delivery of the report. The contract sets the final split.',
          'The time limit runs in working days from handover of the complete materials and evidence.',
          'The fee includes one round of editorial comments submitted within 5 working days (a further round: PLN 500 net per hour).',
          'The report marks findings as Red (to be removed or replaced) and Amber (to be narrowed), together with the legal basis.'
        ],
        exclusionsTitle: 'What the audit does not cover',
        footerLeft: 'ESG Institute · Greenwashing audit pricing',
        footerRight: 'Document prepared by the pricing calculator from the commercial information of 29 November 2026'
      },
      contact: {
        address: 'Rondo ONZ 1, 10th floor, 00-124 Warsaw'
      },
      metaCards: [
        {
          heading: 'Mowi ASA — global website (mowi.com)',
          bodyHtml: `<ul>
            <li><strong>Entity:</strong> Mowi ASA, Bergen, Norway (Oslo Stock Exchange, 26 countries).</li>
            <li><strong>Scope:</strong> 1 English-language website, <strong>20 subpages in the report</strong> (22 in the source material), <strong>7 areas of risk</strong> (EU food law: Regulations 1169/2011, 1924/2006, 432/2012 and 2018/848, and the UPNPR/UZNK).</li>
            <li>The Annual Report 2025 and the ESG Library are outside the review (evidence up to 120 pages in the Standard package).</li>
          </ul>`
        },
        {
          heading: 'Mowi Poland S.A. — Polish website (mowi.com/pl/)',
          bodyHtml: `<ul>
            <li><strong>Entity:</strong> Mowi Poland S.A., processing plant in Ustka.</li>
            <li><strong>Scope:</strong> 1 Polish-language website, <strong>about 19 unique subpages</strong> (About us, Products, Mowi Feed, Mowi Farming, Sustainability, Careers), <strong>13 findings</strong> (EmpCo/ECGT, the UPNPR, the UZNK, Regulations 1169/2011 and 2018/848).</li>
            <li>The group annual report is outside the review (evidence up to 80 pages in Compact).</li>
          </ul>`
        }
      ],
      hero: {
        kicker: 'Recommended option for mowi.com (22 subpages, verdict and wording in English)',
        title: enStd.selectedPackage.name + ' + English (+25%)',
        description: 'The Standard package (up to 45 subpages and up to 120 pages of evidence) covers, with room to spare, all 22 subpages of the mowi.com source material and the 7 areas of risk, together with the verdict and the replacement sentences in English for Mowi ASA headquarters.',
        bruttoLabel: formatMoneyEn(enStd.totals.brutto) + ' gross (VAT 23%) · if invoiced to Norway (0% / outside the scope of Polish VAT): ' + formatMoneyEn(enStd.totals.netto)
      },
      primaryCalc: enStd,
      alerts: [
        {
          kind: 'info',
          title: 'Combined scope of both websites (mowi.com + mowi.com/pl/ = about 39–41 subpages)',
          text: 'The Enterprise package currently covers up to 3 websites or 100 subpages, and up to 200 pages of evidence. mowi.com (22 subpages) and mowi.com/pl/ (about 19 subpages) fit entirely within the Enterprise limit, with no surcharge for the second website: PLN 39,000 net (Polish-language report) or PLN 48,750 net (with English at +25%), and with capacity left for a third local website (for example the German market, where EmpCo has applied since 27 September 2026).'
        }
      ],
      variantsHeading: 'Comparison of all pricing options for MOWI',
      variants: [
        {
          name: 'Option S1: mowi.com Standard (22 subpages, report in Polish)',
          scope: '1 website (mowi.com), Standard (up to 45 subpages), 90-minute workshop, up to 120 pages of evidence.',
          timeline: enStdPl.delivery.workingDaysLabel,
          calc: enStdPl
        },
        {
          name: 'Option S2: mowi.com Standard + English (+25%) — recommended',
          scope: 'As S1, plus the verdict and safe wording in English for Mowi ASA (+25%).',
          timeline: enStd.delivery.workingDaysLabel,
          calc: enStd,
          highlight: true
        },
        {
          name: 'Option C1: mowi.com Compact + English (exactly 20 subpages)',
          scope: 'Compact (a limit of exactly 20 subpages, 80 pages of evidence, 60-minute workshop) + English (+25%).',
          timeline: enCompact.delivery.workingDaysLabel,
          calc: enCompact
        },
        {
          name: 'Option PL: mowi.com/pl/ Compact (Mowi Poland, about 19 subpages, report in Polish)',
          scope: '1 website (mowi.com/pl/), Compact (up to 20 subpages), 60-minute workshop, up to 80 pages of evidence.',
          timeline: enPoland.delivery.workingDaysLabel,
          calc: enPoland
        },
        {
          name: 'Option E1: both websites, Enterprise (mowi.com + /pl/, about 41 subpages, Polish)',
          scope: 'Enterprise (up to 3 websites / 100 subpages), 3-hour workshop, up to 200 pages of evidence (no surcharge for the second website).',
          timeline: enBoth.delivery.workingDaysLabel,
          calc: enBoth
        },
        {
          name: 'Option E2: both websites, Enterprise + English (+25%)',
          scope: 'Enterprise for both websites (about 41 subpages), plus the verdict and proposed sentences in English (+25%).',
          timeline: enBothEn.delivery.workingDaysLabel,
          calc: enBothEn
        },
        {
          name: 'Option S2 Express: mowi.com Standard with English (+25%) and Express (+40%)',
          scope: 'Half the delivery time (5 working days, workshop not included in the fee, after the slot is confirmed).',
          timeline: enExpress.delivery.workingDaysLabel,
          calc: enExpress
        }
      ],
      addonsFooterNote: 'Pro subscription option (PLN 11,900 net per month, 40 units, up to 2 brands): a full website audit at a 40% discount (Standard PLN 13,800 instead of PLN 23,000; Enterprise PLN 23,400 instead of PLN 39,000), and 2 differential scans of up to 45 subpages a year included in the fee.'
    });

    const mowiEnPdfPath = path.join(ROOT_DIR, 'MOWI', 'Wycena_Audytu_Greenwashingu_MOWI_EN.pdf');
    renderPdf(mowiEnHtml, mowiEnPdfPath);
    out.mowiEnPdfPath = mowiEnPdfPath;
  }

  return out;
}

function formatMoneyEn(amount) {
  const rounded = Math.round((Number(amount) + Number.EPSILON) * 100) / 100;
  const hasFraction = Math.abs(rounded - Math.round(rounded)) > 0.001;
  const formatted = rounded.toLocaleString('en-GB', {
    minimumFractionDigits: hasFraction ? 2 : 0,
    maximumFractionDigits: 2
  });
  return 'PLN ' + formatted;
}

function localizeCalcEn(calc) {
  const packages = {
    'Audyt strony www Standard': {
      name: 'Website audit — Standard',
      includedSummary: 'Up to 45 subpages (1 website). Evidence up to 120 pages. Expert workshop of 90 minutes.'
    },
    'Audyt strony www Compact': {
      name: 'Website audit — Compact',
      includedSummary: 'Up to 20 subpages (1 website). Evidence up to 80 pages. Expert workshop of 60 minutes.'
    },
    'Audyt strony www Enterprise': {
      name: 'Website audit — Enterprise',
      includedSummary: 'Up to 3 websites or 100 subpages. Evidence up to 200 pages. Expert workshop of 3 hours.'
    }
  };
  const copy = JSON.parse(JSON.stringify(calc));
  const mapped = packages[copy.selectedPackage.name];
  if (mapped) {
    copy.selectedPackage.name = mapped.name;
    copy.selectedPackage.includedSummary = mapped.includedSummary;
  }
  copy.lineItems = copy.lineItems.map((item) => {
    if (item.id === 'base_package' && mapped) {
      return Object.assign({}, item, { label: mapped.name, detail: mapped.includedSummary });
    }
    if (item.id === 'english') {
      const scope = Math.round((item.totalNetto / 0.25 + Number.EPSILON) * 100) / 100;
      return Object.assign({}, item, {
        label: 'Verdict and proposed wording in English (+25%)',
        detail: '25% of the audit-scope value (' + formatMoneyEn(scope) + ')'
      });
    }
    if (item.id === 'express') {
      const scope = Math.round((item.totalNetto / 0.4 + Number.EPSILON) * 100) / 100;
      return Object.assign({}, item, {
        label: 'Express delivery: half the standard timeline (+40%)',
        detail: '40% of the audit-scope value (' + formatMoneyEn(scope) + '), subject to confirmation of the slot'
      });
    }
    return item;
  });
  const daysMatch = String(copy.delivery.workingDaysLabel).match(/^(\d+)/);
  if (daysMatch) {
    const n = Number(daysMatch[1]);
    copy.delivery.workingDaysLabel = n + (n === 1 ? ' working day' : ' working days');
  }
  const workshops = {
    'Brak w pakiecie': 'Not included',
    '90 minut': '90 minutes',
    '60 minut': '60 minutes',
    '3 godziny': '3 hours'
  };
  copy.delivery.workshopLabel = workshops[copy.delivery.workshopLabel] || copy.delivery.workshopLabel;
  return copy;
}

const out = generateAll((process.argv[2] || 'all').toLowerCase());
for (const [k, p] of Object.entries(out)) {
  const st = fs.statSync(p);
  console.log(`${k}: ${p} (${st.size} bytes)`);
}
