// v13 (ARRAYFORMULA e dia da loja que vira as 10h): "tem" do Pedido = ultima contagem ate hoje (sem pegar a previsao dos dias que ainda nao chegaram)
// Rodar corrigirTemPedido() uma vez. As semanas novas ja nascem certas porque ligarPedido_ foi trocado aqui.
function ligarPedido_() {
  const ss = SpreadsheetApp.getActive(), p = ss.getSheetByName(PED); if (!p) return;
  const s = inicioSemana_(hojeTZ_()), a = nomeSemana_(s), b = nomeSemana_(new Date(s.getFullYear(), s.getMonth(), s.getDate() - 7));
  const temB = !!ss.getSheetByName(b);
  [[6, 10], [17, 20]].forEach(([x, y]) => { for (let r = x; r <= y; r++) {
    const fm = p.getRange(r, 2).getFormula(), m = /![A-Z]+\$?(\d+)/.exec(fm); if (!m) continue; const fr = m[1];
    const ref = n => "'" + n + "'!C" + fr + ":I" + fr;
    const ate = '(COLUMN(' + ref(a) + ')<=3+MOD(WEEKDAY(NOW()-10/24)+1;7))'; // dia da loja: vira as 10h
    const hoje = 'ARRAYFORMULA(LOOKUP(2;1/(ISNUMBER(' + ref(a) + ')*' + ate + ');' + ref(a) + '))';
    const antes = 'ARRAYFORMULA(LOOKUP(2;1/ISNUMBER(' + ref(b) + ');' + ref(b) + '))';
    p.getRange(r, 2).setFormula('=IFERROR(' + hoje + ';' + (temB ? 'IFERROR(' + antes + ';"")' : '""') + ')');
  } });
}
function corrigirTemPedido() { ligarPedido_(); SpreadsheetApp.getActive().toast('Pedido: "tem" corrigido', 'Estoque'); }
