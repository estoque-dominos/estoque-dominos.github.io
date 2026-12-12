// v11: semanas passadas no app (arrastar a faixa de dias)
function lerSemana(desloc) {
  desloc = Math.min(0, Math.round(Number(desloc) || 0));
  const tc = s => s.charAt(0) + s.slice(1).toLowerCase();
  const h = inicioSemana_(hojeTZ_()), s = new Date(h.getFullYear(), h.getMonth(), h.getDate() + 7 * desloc);
  const ds = [0, 1, 2, 3, 4, 5, 6].map(j => new Date(s.getFullYear(), s.getMonth(), s.getDate() + j));
  const out = { desloc: desloc, nome: nomeSemana_(s).replace(/^Semana /, ''), dias: ds.map((x, j) => DIAS[j] + ' ' + x.getDate()), mes: ds.map(x => MESES[x.getMonth()]), itens: null };
  const sh = abaSemana_(s);
  if (!sh) return out;
  out.itens = itensSemana_(sh).map(x => ({ item: x.item, un: x.un, setor: tc(x.setor), sem: x.dias }));
  return out;
}
API_FN.lerSemana = function (a) { return lerSemana(a[0]); };
