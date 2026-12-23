// Lógica do formulário (arquivo separado para permitir CSP sem 'unsafe-inline').
const form = document.getElementById('f');
const N = Number(form.dataset.n);          // nº de itens, vindo do HTML
const SUBMIT_URL = form.dataset.submit;     // rota da API, vinda do HTML
const $ = (s, r = document) => r.querySelector(s);

function answers() {
  return [...Array(N).keys()].map(i => (form.querySelector(`input[name=i${i}]:checked`) || {}).value || null);
}
function updateProgress() {
  const done = answers().filter(Boolean).length;
  $('#progress').textContent = `${done}/${N}`;
}
function clearErrors() {
  form.querySelectorAll('.invalid').forEach(e => e.classList.remove('invalid'));
  form.querySelectorAll('.err').forEach(e => e.textContent = '');
  $('#banner').classList.add('hidden');
}
function showErrors(errs) {
  let first = null;
  for (const [k, msg] of Object.entries(errs)) {
    const box = form.querySelector(`[data-f="${k}"]`);
    if (!box) continue;
    box.classList.add('invalid');
    box.querySelector('.err').textContent = msg;
    first = first || box;
  }
  if (errs.respostas) {
    answers().forEach((a, i) => { if (!a) form.querySelector(`.item[data-i="${i}"]`).classList.add('invalid'); });
  }
  if (first) first.scrollIntoView({ behavior: 'smooth', block: 'center' });
}
function clientValidate(p) {
  const e = {};
  if (p.operador.trim().length < 3) e.operador = 'Informe o nome do operador.';
  if (!p.turno) e.turno = 'Selecione o turno.';
  if (p.horimetro_inicio === '') e.horimetro_inicio = 'Informe o horímetro inicial.';
  if (p.horimetro_fim === '') e.horimetro_fim = 'Informe o horímetro final.';
  else if (p.horimetro_inicio !== '' && +p.horimetro_fim < +p.horimetro_inicio)
    e.horimetro_fim = 'O horímetro final não pode ser menor que o inicial.';
  if (p.respostas.some(a => !a)) e.respostas = `Responda os ${N} itens.`;
  if (p.respostas.includes('NC') && !p.observacao.trim()) e.observacao = 'Descreva a não conformidade na observação.';
  return e;
}

form.addEventListener('change', updateProgress);
// limpa o aviso de erro assim que o campo é corrigido
function clearField(ev) {
  const box = ev.target.closest('[data-f], .item');
  if (!box) return;
  box.classList.remove('invalid');
  const e = box.querySelector('.err'); if (e) e.textContent = '';
  if (ev.target.name && ev.target.name.startsWith('i')) {
    const sec = form.querySelector('section[data-f="respostas"]');
    if (!sec.querySelector('.item.invalid')) { sec.classList.remove('invalid'); sec.querySelector(':scope > .err').textContent = ''; }
  }
}
form.addEventListener('input', clearField);
form.addEventListener('change', clearField);
form.addEventListener('submit', async ev => {
  ev.preventDefault();
  clearErrors();
  const payload = {
    operador: form.operador.value, data: form.data.value,
    turno: (form.querySelector('input[name=turno]:checked') || {}).value || '',
    horimetro_inicio: form.horimetro_inicio.value, horimetro_fim: form.horimetro_fim.value,
    respostas: answers(), observacao: form.observacao.value,
  };
  const errs = clientValidate(payload);
  if (Object.keys(errs).length) return showErrors(errs);

  const btn = $('#send'); btn.disabled = true; btn.textContent = 'Enviando…';
  try {
    const r = await fetch(SUBMIT_URL, {
      method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(payload) });
    const j = await r.json();
    if (!r.ok) { showErrors(j.errors || {}); return; }
    form.classList.add('hidden'); $('#done').classList.remove('hidden');
    window.scrollTo(0, 0);
    if (j.nao_conformidades) {
      $('#done').classList.add('warn'); $('#tick').textContent = '!';
      $('#done-title').textContent = 'Enviado com não conformidades';
      $('#done-msg').textContent = `${j.nao_conformidades} item(ns) marcado(s) como N. Avise o responsável pela manutenção.`;
    } else {
      $('#done-msg').textContent = 'Tudo conforme. Registro gravado na planilha.';
    }
  } catch (_) {
    const b = $('#banner'); b.textContent = 'Sem conexão. Tente novamente.'; b.classList.remove('hidden');
  } finally { btn.disabled = false; btn.textContent = 'Enviar check-list'; }
});
