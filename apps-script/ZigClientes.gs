/**
 * Clientes Zig (aniversário) — aba ZigClientes.
 * Robô/exportação grava via submitZigClientes; API lê via getZigClientes.
 */

const ZIGCLIENTES_HEADERS = [
  'telefone',
  'nome',
  'data_nascimento',
  'email',
  'atualizado_em',
  'source',
];

function getZigClientesSheet_() {
  const sh = ensureSheet_('ZigClientes', ZIGCLIENTES_HEADERS);
  // telefone e data como texto puro (evita fórmula/erro do Sheets)
  sh.getRange(2, 1, Math.max(1, sh.getMaxRows() - 1), 1).setNumberFormat('@');
  sh.getRange(2, 3, Math.max(1, sh.getMaxRows() - 1), 1).setNumberFormat('@');
  return sh;
}

function normalizarTelefoneKey_(telefone) {
  return String(telefone || '').replace(/\D/g, '');
}

function getZigClientes_() {
  const rows = sheetToObjects_(getZigClientesSheet_());
  const items = rows
    .map(function (r) {
      return {
        telefone: String(r.telefone || '').trim(),
        nome: String(r.nome || '').trim(),
        data_nascimento: String(r.data_nascimento || '').trim(),
        email: String(r.email || '').trim(),
        atualizado_em: String(r.atualizado_em || '').trim(),
        source: String(r.source || '').trim(),
      };
    })
    .filter(function (r) {
      return normalizarTelefoneKey_(r.telefone).length >= 10;
    });

  return { ok: true, items: items, count: items.length };
}

/**
 * Upsert em lote por telefone.
 * body.items = [{ telefone, nome, data_nascimento, email? }]
 * body.replaceAll = true → limpa a aba e grava só o lote (cuidado).
 */
function submitZigClientes_(body) {
  const items = Array.isArray(body.items) ? body.items : [];
  if (!items.length) return { ok: false, error: 'missing_items' };

  const sh = getZigClientesSheet_();
  if (body.replaceAll === true) {
    const last = sh.getLastRow();
    if (last > 1) sh.getRange(2, 1, last - 1, ZIGCLIENTES_HEADERS.length).clearContent();
  }

  const now = new Date().toISOString();
  const source = String(body.source || 'robo-zigpay').trim();
  let upserted = 0;

  items.forEach(function (item) {
    const digits = normalizarTelefoneKey_(item.telefone || item.phone || '');
    if (digits.length < 10) return;

    const nome = String(item.nome || item.name || '').trim();
    const dataNascimento = String(
      item.data_nascimento || item.birth_date || item.dataNascimento || ''
    ).trim();
    const email = String(item.email || '').trim();

    // telefone só dígitos = chave estável pro upsert
    upsertByKeys_(sh, ZIGCLIENTES_HEADERS, ['telefone'], {
      telefone: digits,
      nome: nome,
      data_nascimento: dataNascimento,
      email: email,
      atualizado_em: now,
      source: source,
    });
    upserted += 1;
  });

  // reforça formato texto na coluna telefone
  const lastRow = sh.getLastRow();
  if (lastRow > 1) {
    sh.getRange(2, 1, lastRow - 1, 1).setNumberFormat('@');
    sh.getRange(2, 3, lastRow - 1, 1).setNumberFormat('@');
  }

  return { ok: true, upserted: upserted };
}
