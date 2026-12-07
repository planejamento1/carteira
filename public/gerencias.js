export function gerenciaPorCt(gerencia, ct) {
  if (String(gerencia ?? '').trim().toUpperCase() !== 'COMPARTILHADOS') return gerencia;

  const centro = String(ct ?? '').trim().toUpperCase();
  if (/(?:TU|VAZA|PURG|DSC)$/.test(centro)) return 'TE/UT';
  if (/(?:HC|COQU)$/.test(centro)) return 'CQ/HI';
  if (/DC$/.test(centro)) return 'DE/CCF';
  return 'COMPARTILHADOS';
}
