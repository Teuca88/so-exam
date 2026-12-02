// Generează imaginile proiectului (PNG) din HTML cu Playwright.
// Rulare: node scripts/render_imagini.js (din folderul proiect-crp)
const { chromium } = require('playwright');
const path = require('path');
const fs = require('fs');

const OUT = path.join(__dirname, '..', 'imagini');
const QR = 'data:image/png;base64,' + fs.readFileSync(path.join(OUT, 'qr_clip.png')).toString('base64');
const LINK = 'youtu.be/EDFsCuGVJ5U';

const base = `
<style>
*{box-sizing:border-box;margin:0;padding:0}
body{font-family:'DejaVu Sans','Liberation Sans',Arial,sans-serif;color:#fff}
.checker{background-image:
  linear-gradient(45deg,#fff 25%,transparent 25%),linear-gradient(-45deg,#fff 25%,transparent 25%),
  linear-gradient(45deg,transparent 75%,#fff 75%),linear-gradient(-45deg,transparent 75%,#fff 75%);
  background-size:40px 40px;background-position:0 0,0 20px,20px -20px,-20px 0;background-color:#111}
</style>`;

// Cască stilizată (desen generic, fără branduri și fără persoane)
const helmet = (size, c1 = '#e6007e', c2 = '#ffd400') => `
<svg width="${size}" height="${size}" viewBox="0 0 200 200">
  <path d="M30 120 C30 55 80 25 120 25 C165 25 185 65 185 110 L185 150 C185 160 178 165 170 165 L60 165 C42 165 30 150 30 120 Z" fill="${c1}"/>
  <path d="M95 75 L182 75 L182 120 L110 120 C98 120 92 110 92 98 Z" fill="#1b1b2f"/>
  <path d="M100 82 L175 82 L175 92 L100 92 Z" fill="#3c3c6e" opacity=".8"/>
  <path d="M38 130 C70 128 120 140 185 140 L185 150 L40 150 Z" fill="${c2}"/>
  <circle cx="70" cy="95" r="10" fill="${c2}"/>
</svg>`;

const pages = {
  poster: { w: 1080, h: 1350, html: `${base}
<body style="width:1080px;height:1350px;background:linear-gradient(160deg,#14142b 0%,#2a0f3d 55%,#e6007e 140%);position:relative;overflow:hidden">
 <div class="checker" style="position:absolute;top:0;left:0;right:0;height:80px;opacity:.9"></div>
 <div style="position:absolute;top:120px;left:70px;right:70px">
  <div style="font-size:30px;letter-spacing:6px;color:#ffd400;font-weight:bold">FEMALE RACING DRIVERS · EPISODUL 33</div>
  <div style="font-size:84px;font-weight:900;line-height:1.05;margin-top:30px">Pe pistă nu contează cine ești,<br><span style="color:#ffd400">ci cum conduci.</span></div>
  <div style="font-size:36px;margin-top:40px;line-height:1.4;color:#f1e9ff">Povestea Teodorei Merlă, pilot de rallycross,<br>într-un interviu de 21 de minute.</div>
 </div>
 <div style="position:absolute;right:40px;top:640px;opacity:.95">${helmet(380)}</div>
 <div style="position:absolute;left:70px;bottom:130px;display:flex;align-items:center;gap:36px">
  <img src="${QR}" style="width:260px;height:260px;border:10px solid #fff;border-radius:12px">
  <div>
   <div style="font-size:34px;font-weight:bold">Scanează și urmărește</div>
   <div style="font-size:40px;color:#ffd400;font-weight:bold;margin-top:10px">${LINK}</div>
   <div style="font-size:26px;margin-top:14px;color:#ddd">Canal YouTube: Romania Culture Cars</div>
   <div style="font-size:26px;margin-top:6px;color:#ddd">Like · Comentariu · Distribuie</div>
  </div>
 </div>
 <div class="checker" style="position:absolute;bottom:0;left:0;right:0;height:60px;opacity:.9"></div>
</body>` },

  infografic: { w: 1080, h: 1350, html: `${base}
<body style="width:1080px;height:1350px;background:#f6f4fb;color:#1b1b2f;position:relative">
 <div style="background:#1b1b2f;color:#fff;padding:50px 60px 40px">
  <div style="font-size:26px;letter-spacing:5px;color:#ffd400">INFOGRAFIC</div>
  <div style="font-size:54px;font-weight:900;margin-top:12px;line-height:1.1">Teodora Merlă în 4 repere</div>
  <div style="font-size:26px;margin-top:12px;color:#cfc8e8">Female Racing Drivers · Episodul 33 · Romania Culture Cars</div>
 </div>
 ${[
   ['33', 'episodul seriei', 'Seria „Female Racing Drivers” a canalului prezintă femei pilot din motorsportul românesc. Episodul 33 durează 21 de minute.', '#e6007e'],
   ['2021', 'anul debutului', 'Teodora a început rallycross-ul în 2021, încurajată de tatăl ei (Știripesurse, Gândul, 2023).', '#7a3cff'],
   ['3×', 'răsturnări într-o cursă', 'La etapa de rallycross de la Băbana (2023) mașina s-a răsturnat de trei ori, iar ea a terminat cursa.', '#ff7a00'],
   ['&lt;5%', 'femei pe pistă', 'Participarea femeilor pe pistă în motorsport nu a depășit niciodată 5% (Susie Wolff, Autosport, 2025).', '#00a88f'],
 ].map(([n, l, t, c], i) => `
 <div style="display:flex;align-items:center;gap:36px;margin:${i ? 26 : 46}px 60px 0;background:#fff;border-radius:22px;padding:32px 38px;box-shadow:0 6px 18px rgba(0,0,0,.08);border-left:16px solid ${c}">
  <div style="min-width:230px;text-align:center;white-space:nowrap"><div style="font-size:86px;font-weight:900;color:${c};line-height:1">${n}</div><div style="font-size:24px;color:#555;margin-top:6px">${l}</div></div>
  <div style="font-size:29px;line-height:1.4">${t}</div>
 </div>`).join('')}
 <div style="position:absolute;bottom:34px;left:60px;right:60px;font-size:22px;color:#666;display:flex;justify-content:space-between">
  <span>Urmărește episodul complet: <b style="color:#e6007e">${LINK}</b></span><span>Surse: presă citată în bibliografie</span>
 </div>
</body>` },

  meme: { w: 1080, h: 1080, html: `${base}
<body style="width:1080px;height:1080px;background:#1b1b2f;position:relative;overflow:hidden">
 <div style="text-align:center;padding-top:50px;font-size:40px;font-weight:900;letter-spacing:4px;color:#ffd400">MIT vs. REALITATE</div>
 <div style="display:flex;gap:30px;margin:40px 50px 0">
  <div style="flex:1;background:#3a3a55;border-radius:24px;padding:40px 34px;height:620px;position:relative">
   <div style="font-size:30px;color:#ff6b6b;font-weight:bold">MITUL</div>
   <div style="font-size:44px;font-weight:900;margin-top:24px;line-height:1.2">„Motorsportul e doar pentru băieți.”</div>
   <div style="position:absolute;bottom:40px;left:0;right:0;text-align:center;font-size:150px">🚫</div>
  </div>
  <div style="flex:1;background:#e6007e;border-radius:24px;padding:40px 34px;height:620px;position:relative">
   <div style="font-size:30px;color:#ffd400;font-weight:bold">REALITATEA</div>
   <div style="font-size:34px;font-weight:bold;margin-top:24px;line-height:1.35">În raliuri și rallycross, femeile concurează în aceleași clase cu bărbații. Episodul 33 o arată pe Teodora Merlă, pilot de rallycross.</div>
   <div style="position:absolute;bottom:10px;right:10px">${helmet(170, '#1b1b2f', '#ffd400')}</div>
  </div>
 </div>
 <div style="text-align:center;margin-top:44px;font-size:34px;font-weight:bold">Casca nu are gen. Viteza nici atât. 🏁</div>
 <div style="text-align:center;margin-top:16px;font-size:26px;color:#cfc8e8">Vezi interviul: ${LINK}</div>
</body>` },

  story: { w: 1080, h: 1920, html: `${base}
<body style="width:1080px;height:1920px;background:linear-gradient(180deg,#e6007e 0%,#2a0f3d 45%,#14142b 100%);position:relative;overflow:hidden">
 <div class="checker" style="position:absolute;top:0;left:0;right:0;height:80px"></div>
 <div style="position:absolute;top:220px;left:70px;right:70px;text-align:center">
  <div style="font-size:34px;letter-spacing:6px;color:#ffd400;font-weight:bold">EPISOD NOU DE URMĂRIT</div>
  <div style="font-size:100px;font-weight:900;line-height:1.05;margin-top:40px">Ea a trecut<br>prin 3 răsturnări<br>într-o cursă.</div>
  <div style="font-size:52px;margin-top:40px;font-weight:bold;color:#ffd400">Și a terminat-o.</div>
 </div>
 <div style="position:absolute;top:960px;left:0;right:0;display:flex;justify-content:center">${helmet(360)}</div>
 <div style="position:absolute;top:1360px;left:70px;right:70px;text-align:center">
  <div style="font-size:40px;line-height:1.35">Teodora Merlă · pilot de rallycross<br><b>Female Racing Drivers · Ep. 33</b></div>
  <div style="margin:50px auto 0;width:640px;background:#fff;color:#1b1b2f;border-radius:60px;padding:28px;font-size:40px;font-weight:900">Apasă pe link și urmărește ▶</div>
  <div style="font-size:30px;margin-top:30px;color:#ddd">${LINK} · Romania Culture Cars</div>
 </div>
</body>` },
};

(async () => {
  const browser = await chromium.launch();
  for (const [name, p] of Object.entries(pages)) {
    const page = await browser.newPage({ viewport: { width: p.w, height: p.h }, deviceScaleFactor: 1 });
    await page.setContent(p.html, { waitUntil: 'load' });
    await page.screenshot({ path: path.join(OUT, `${name}.png`) });
    await page.close();
    console.log('ok', name);
  }
  await browser.close();
})();
