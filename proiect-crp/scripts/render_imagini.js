// Generează imaginile proiectului (PNG) din HTML cu Playwright.
// Rulare: node scripts/render_imagini.js
// Clip: Onboard: Bianca Benchea, Dacia Logan - West Competition Racing Cup
const { chromium } = require('playwright');
const path = require('path');
const fs = require('fs');

const OUT = path.join(__dirname, '..', 'imagini');
const QR = 'data:image/png;base64,' + fs.readFileSync(path.join(OUT, 'qr_clip.png')).toString('base64');
const LINK = 'youtu.be/-G5cpPLVdk0';

const base = `
<style>
*{box-sizing:border-box;margin:0;padding:0}
body{font-family:'DejaVu Sans','Liberation Sans',Arial,sans-serif;color:#fff}
.checker{background-image:
  linear-gradient(45deg,#fff 25%,transparent 25%),linear-gradient(-45deg,#fff 25%,transparent 25%),
  linear-gradient(45deg,transparent 75%,#fff 75%),linear-gradient(-45deg,transparent 75%,#fff 75%);
  background-size:40px 40px;background-position:0 0,0 20px,20px -20px,-20px 0;background-color:#111}
.speed{background-image:repeating-linear-gradient(100deg,rgba(255,255,255,.07) 0 6px,transparent 6px 60px)}
</style>`;

// Volan sport stilizat (vedere onboard) – desen generic, fără branduri
const wheel = (size, rim = '#c9d4e0', accent = '#ff6b00') => `
<svg width="${size}" height="${size}" viewBox="0 0 200 200">
  <circle cx="100" cy="100" r="88" fill="none" stroke="${rim}" stroke-width="18"/>
  <circle cx="100" cy="100" r="88" fill="none" stroke="#3d5269" stroke-width="3" stroke-dasharray="8 10"/>
  <rect x="94" y="8" width="12" height="20" rx="3" fill="${accent}"/>
  <path d="M18 108 L70 108 L86 132 L114 132 L130 108 L182 108 L182 94 L130 94 C120 80 80 80 70 94 L18 94 Z" fill="${rim}"/>
  <path d="M86 132 L92 186 L108 186 L114 132 Z" fill="${rim}"/>
  <circle cx="100" cy="110" r="18" fill="#2b3e52"/>
  <circle cx="100" cy="110" r="7" fill="${accent}"/>
</svg>`;

// Silueta generică a unui sedan compact (fără logo, fără detalii de marcă)
const sedan = (w, body = '#ff6b00', num = '') => `
<svg width="${w}" height="${Math.round(w * 0.42)}" viewBox="0 0 300 126">
  <path d="M12 86 L20 62 L70 54 L104 26 L190 24 L232 54 L282 62 L290 86 L290 96 L12 96 Z" fill="${body}"/>
  <path d="M112 32 L146 30 L146 54 L84 56 Z" fill="#cfe3f5"/><path d="M154 30 L186 30 L220 54 L154 54 Z" fill="#cfe3f5"/>
  <circle cx="76" cy="98" r="24" fill="#111"/><circle cx="76" cy="98" r="11" fill="#888"/>
  <circle cx="230" cy="98" r="24" fill="#111"/><circle cx="230" cy="98" r="11" fill="#888"/>
  ${num ? `<circle cx="150" cy="74" r="15" fill="#fff"/><text x="150" y="81" font-size="18" font-weight="bold" text-anchor="middle" fill="#111" font-family="DejaVu Sans">${num}</text>` : ''}
</svg>`;

const pages = {
  poster: { w: 1080, h: 1350, html: `${base}
<body class="speed" style="width:1080px;height:1350px;background-color:#0d1b2a;position:relative;overflow:hidden">
 <div style="position:absolute;inset:0;background:linear-gradient(170deg,rgba(13,27,42,0) 40%,rgba(255,107,0,.55) 130%)"></div>
 <div class="checker" style="position:absolute;top:0;left:0;right:0;height:80px"></div>
 <div style="position:absolute;top:120px;left:70px;right:70px">
  <div style="font-size:29px;letter-spacing:5px;color:#ffd400;font-weight:bold">ONBOARD · LOGAN CUP · 2:17</div>
  <div style="font-size:120px;font-weight:900;line-height:1;margin-top:30px">Urcă la bord.</div>
  <div style="font-size:58px;font-weight:900;line-height:1.1;margin-top:20px;color:#ff6b00">2 minute la limită<br>într-un Dacia Logan.</div>
  <div style="font-size:34px;margin-top:36px;line-height:1.4;color:#dbe7f3">Vezi cursa prin ochii pilotei Bianca Benchea<br>(West Competition Racing).</div>
 </div>
 <div style="position:absolute;right:50px;top:610px;transform:rotate(-12deg)">${wheel(330)}</div>
 <div style="position:absolute;left:70px;bottom:130px;display:flex;align-items:center;gap:36px">
  <img src="${QR}" style="width:260px;height:260px;border:10px solid #fff;border-radius:12px">
  <div>
   <div style="font-size:34px;font-weight:bold">Scanează și urmărește</div>
   <div style="font-size:40px;color:#ffd400;font-weight:bold;margin-top:10px">${LINK}</div>
   <div style="font-size:26px;margin-top:14px;color:#ccd">Canal YouTube: Romania Culture Cars</div>
   <div style="font-size:26px;margin-top:6px;color:#ccd">Like · Comentariu · Distribuie</div>
  </div>
 </div>
 <div class="checker" style="position:absolute;bottom:0;left:0;right:0;height:60px"></div>
</body>` },

  infografic: { w: 1080, h: 1350, html: `${base}
<body style="width:1080px;height:1350px;background:#f3f6fa;color:#0d1b2a;position:relative">
 <div class="speed" style="background-color:#0d1b2a;color:#fff;padding:50px 60px 40px">
  <div style="font-size:26px;letter-spacing:5px;color:#ffd400">INFOGRAFIC</div>
  <div style="font-size:54px;font-weight:900;margin-top:12px;line-height:1.1">Logan Cup în 4 repere</div>
  <div style="font-size:25px;margin-top:12px;color:#c5d3e2">Onboard: Bianca Benchea, Dacia Logan · Romania Culture Cars</div>
 </div>
 ${[
   ['2:17', 'minute de onboard', 'Clipul arată cursa din habitaclu, cu camera montată în mașină: privitorul vede ce vede pilota.', '#ff6b00'],
   ['2006', 'conceptul seriei', 'Logan Cup a pornit în Germania (concept ADAC), ca serie de circuit cu buget redus (Turații, 2006).', '#1f6feb'],
   ['90 CP', 'motor 1.6', 'La lansarea seriei, mașina de Cupă avea un motor 1.6 de 90 CP, pregătit pentru circuit (Turații, 2006).', '#7a3cff'],
   ['P2', 'Sprint Series 2026', 'Bianca Benchea a terminat pe locul 2 la Logan Cup în etapa 1, pe Motorpark România (RPM Racing, 2026).', '#00a88f'],
 ].map(([n, l, t, c], i) => `
 <div style="display:flex;align-items:center;gap:36px;margin:${i ? 26 : 46}px 60px 0;background:#fff;border-radius:22px;padding:32px 38px;box-shadow:0 6px 18px rgba(0,0,0,.08);border-left:16px solid ${c}">
  <div style="min-width:230px;text-align:center;white-space:nowrap"><div style="font-size:70px;font-weight:900;color:${c};line-height:1">${n}</div><div style="font-size:24px;color:#555;margin-top:6px">${l}</div></div>
  <div style="font-size:29px;line-height:1.4">${t}</div>
 </div>`).join('')}
 <div style="position:absolute;bottom:34px;left:60px;right:60px;font-size:22px;color:#666;display:flex;justify-content:space-between">
  <span>Urmărește clipul: <b style="color:#ff6b00">${LINK}</b></span><span>Surse: bibliografia proiectului</span>
 </div>
</body>` },

  meme: { w: 1080, h: 1080, html: `${base}
<body style="width:1080px;height:1080px;background:#0d1b2a;position:relative;overflow:hidden">
 <div style="text-align:center;padding-top:46px;font-size:44px;font-weight:900;color:#fff">Același model de mașină.</div>
 <div style="display:flex;gap:30px;margin:36px 50px 0">
  <div style="flex:1;background:#2b3e52;border-radius:24px;padding:36px 30px;height:600px;text-align:center">
   <div style="font-size:30px;color:#9fb3c8;font-weight:bold">CUM ÎL ȘTII TU</div>
   <div style="margin-top:70px">${sedan(400, '#9aa7b4')}</div>
   <div style="font-size:36px;font-weight:bold;margin-top:60px;line-height:1.3">La cumpărături,<br>cu 50 km/h 🛒</div>
  </div>
  <div class="speed" style="flex:1;background-color:#ff6b00;border-radius:24px;padding:36px 30px;height:600px;text-align:center">
   <div style="font-size:30px;color:#0d1b2a;font-weight:bold">CUM ÎL ȘTIE EA</div>
   <div style="margin-top:70px;transform:skewX(-8deg)">${sedan(400, '#0d1b2a', '7')}</div>
   <div style="font-size:36px;font-weight:bold;margin-top:60px;line-height:1.3;color:#0d1b2a">La limită,<br>pe circuit 🏁</div>
  </div>
 </div>
 <div style="text-align:center;margin-top:38px;font-size:30px;font-weight:bold;line-height:1.35">Știai că? În Logan Cup din România poți concura de la 13 ani.</div>
 <div style="text-align:center;margin-top:10px;font-size:22px;color:#9fb3c8">Sursa: auto motor und sport, 2025 · Vezi onboard-ul: ${LINK}</div>
</body>` },

  story: { w: 1080, h: 1920, html: `${base}
<body class="speed" style="width:1080px;height:1920px;background-color:#0d1b2a;position:relative;overflow:hidden">
 <div style="position:absolute;inset:0;background:linear-gradient(180deg,rgba(255,107,0,.85) 0%,rgba(13,27,42,0) 45%)"></div>
 <div class="checker" style="position:absolute;top:0;left:0;right:0;height:80px"></div>
 <div style="position:absolute;top:220px;left:60px;right:60px;text-align:center">
  <div style="font-size:34px;letter-spacing:6px;color:#ffd400;font-weight:bold">ONBOARD · 2:17</div>
  <div style="font-size:96px;font-weight:900;line-height:1.05;margin-top:40px">Ai stat vreodată<br>la volanul unui<br>Logan de curse?</div>
  <div style="font-size:54px;margin-top:40px;font-weight:bold;color:#ffd400">Acum poți. 🏁</div>
 </div>
 <div style="position:absolute;top:930px;left:0;right:0;display:flex;justify-content:center">${wheel(420)}</div>
 <div style="position:absolute;top:1420px;left:70px;right:70px;text-align:center">
  <div style="font-size:40px;line-height:1.35">Bianca Benchea · Dacia Logan<br><b>West Competition Racing Cup</b></div>
  <div style="margin:50px auto 0;width:640px;background:#fff;color:#0d1b2a;border-radius:60px;padding:28px;font-size:40px;font-weight:900">Apasă pe link și urcă la bord ▶</div>
  <div style="font-size:30px;margin-top:30px;color:#ccd">${LINK} · Romania Culture Cars</div>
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
