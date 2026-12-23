// Botão "Imprimir QR codes" (sem onclick inline, para permitir CSP estrita).
const btn = document.getElementById('print-btn');
if (btn) btn.addEventListener('click', () => window.print());
