const OUTLOOK_SVG = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 128 128" width="128" height="128">
  <defs>
    <linearGradient id="envBack" x1="0" y1="0" x2="1" y2="1">
      <stop offset="0%" stop-color="#28A8EA"/>
      <stop offset="100%" stop-color="#0078D4"/>
    </linearGradient>
    <linearGradient id="envFront" x1="0" y1="0" x2="0" y2="1">
      <stop offset="0%" stop-color="#1490DF"/>
      <stop offset="100%" stop-color="#0364B8"/>
    </linearGradient>
  </defs>
  <rect x="34" y="16" width="76" height="60" rx="8" fill="#0364B8"/>
  <rect x="44" y="26" width="22" height="14" rx="2" fill="#28A8EA"/>
  <rect x="72" y="26" width="28" height="14" rx="2" fill="#50D9FF"/>
  <rect x="44" y="46" width="22" height="14" rx="2" fill="#1490DF"/>
  <rect x="72" y="46" width="28" height="14" rx="2" fill="#28A8EA"/>
  <rect x="28" y="48" width="88" height="64" rx="10" fill="url(#envBack)"/>
  <path d="M28 56 L72 86 L116 56 V102 C116 107.5 111.5 112 106 112 H38 C32.5 112 28 107.5 28 102 Z" fill="url(#envFront)"/>
  <path d="M28 56 L72 86 L116 56" fill="none" stroke="#50D9FF" stroke-width="3" stroke-linecap="round" stroke-linejoin="round"/>
  <rect x="10" y="38" width="54" height="54" rx="10" fill="#0078D4"/>
  <rect x="10" y="38" width="54" height="54" rx="10" fill="none" stroke="#FFFFFF" stroke-width="2.5" stroke-opacity="0.25"/>
  <ellipse cx="37" cy="65" rx="14" ry="16" fill="none" stroke="#FFFFFF" stroke-width="6.5"/>
</svg>`;

export default function handler(req, res) {
  res.setHeader("Access-Control-Allow-Origin", "*");
  res.setHeader("Content-Type", "image/svg+xml; charset=utf-8");
  res.setHeader("Cache-Control", "public, max-age=86400");
  res.statusCode = 200;
  res.end(OUTLOOK_SVG);
}
