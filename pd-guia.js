// PD e Guia por conta - botao de favoritos para o SharePoint RP Pag
// Aba 1: acha as PDs a pagar e a Guia de cada uma, le o Domicilio Bancario de Origem dentro da PD e
//        copia o par para RP/<ano>/<mes>/<data>/<pasta da conta>.
// Aba 2: acha PDs que estao na pasta de outra conta e leva PD + Guia para a pasta certa.
// Antes de gravar, abre tudo de novo e confere. Nunca substitui arquivo.
(function () {
  var HOST = 'rioprevidenciarjgovbr.sharepoint.com', SITE = '/sites/RPPag', VERSAO = '2.1.1';
  var RAIZ = SITE + '/Shared Documents/Jurídico/Relatório 821';
  var BASE = RAIZ + '/Controle/Por Processo Judicial', DEST = RAIZ + '/RP';
  if (location.hostname !== HOST) { alert('Abra o SharePoint RP Pag (' + HOST + '), com seu login, e clique no botão de novo.'); return; }
  if (window.__pdg) { window.__pdg.abrir(); return; }

  var raizTela;
  function $(id) { return raizTela.getElementById(id); }
  function todos(sel, f) { Array.prototype.forEach.call(raizTela.querySelectorAll(sel), f); }
  function sleep(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return '&#' + c.charCodeAt(0) + ';'; }); }
  function plural(n, um, varios) { return n + ' ' + (n === 1 ? um : varios); }
  function lerLS(k, d) { try { var v = localStorage.getItem('pdg_' + k); return v ? JSON.parse(v) : d; } catch (e) { return d; } }
  function gravarLS(k, v) { try { localStorage.setItem('pdg_' + k, JSON.stringify(v)); } catch (e) {} }
  // ---------- leitura dos nomes dos arquivos ----------
  function semAcento(s) { return String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase(); }
  function digitos(s) { return String(s || '').replace(/\D/g, ''); }
  var RE_PROC = /(\d{7})\s*[-.]\s*(\d{2})\.(\d{4})[.\-](\d)\.(\d{1,2})\.(\d{4})/;
  // numero da PD com as variacoes que aparecem: 2026PD05362, 2026PD5362, 2026PD005362, 2026 PD 05362, 2026-PD-05362
  var RE_PD = /((?:^|\D)2\d{2}|20\d{2})[\s.\-_]*PD[\s.\-_]*(\d{4,6})(?!\d)/i;
  function numPD(m) { var n = m[2]; while (n.length > 5 && n[0] === '0') n = n.slice(1); while (n.length < 5) n = '0' + n; return anoPD(digitos(m[1])) + 'PD' + n; }
  // ano com um digito a menos ("206PD01686"): completa quando so ha um ano possivel
  function anoPD(a) {
    if (a.length === 4) return a;
    var h = new Date().getFullYear(), c = [h + 1, h, h - 1, h - 2].filter(function (y) { y = String(y); for (var i = 0; i < 4; i++) if (y.slice(0, i) + y.slice(i + 1) === a) return true; return false; });
    return c.length === 1 ? String(c[0]) : '';
  }
  // tira o nome/processo e o que esta entre parenteses: sobra "11 2026 - Vinc 1 - R$ 823,17 - 2026PD13559"
  function cauda(nome) {
    var s = nome.replace(/\.pdf$/i, '').replace(/[\u2013\u2014]/g, '-'), m = RE_PROC.exec(s);
    var t = (m ? s.slice(m.index + m[0].length) : s).replace(/\(?\s*\bRP\s*\)/gi, ' ');
    var marca = function (x) { return RE_PD.test(x) || /\bgu(ia|ai)s?(?![a-z])|compro/i.test(x); };
    // "(06 2025 - R$ 9.000,00)" do processo: o que interessa vem depois dele
    var gr = /^[\s\S]*\([^()]*(?:\d{4}|,\d{2})[^()]*\)/.exec(t), fim = gr ? t.slice(gr[0].length) : ''; if (gr && /20\d{2}/.test(fim) && marca(fim)) t = fim;
    for (var i = 0; i < 3; i++) t = t.replace(/\([^()]*\)/g, ' ');
    // parentese solto: so corta o comeco se a PD/Guia/Comprovante continuar no que sobra
    var c = t.replace(/^.*\)/, ' ');
    if (c !== t && (marca(c) || !marca(t))) t = c;
    var a = t.replace(/\([^()]*$/, ' '); if (marca(a) || !marca(t)) t = a;
    return t.replace(/[()]/g, ' ').replace(/\s+/g, ' ');
  }
  function lerNome(nome) {
    nome = String(nome).normalize('NFC');
    var t = cauda(nome), r = { nome: nome, tipo: '', pd: '', comp: '', valor: '', vinc: '', rp: /\(\s*RP\b|\bRP\s*\)/i.test(nome) };
    if (!/\.pdf$/i.test(nome)) return r;
    var mp = RE_PD.exec(t), an = /anulad|cancelad/i.test(nome);
    if (mp) t = t.replace(mp[0], ' ');
    if (/compro/i.test(t)) r.tipo = 'C';
    else if (/\bgu(ia|ai)s?(?![a-z])/i.test(t)) r.tipo = 'G';
    else if (mp && numPD(mp).length === 11) { r.tipo = 'PD'; r.pd = numPD(mp); }
    else if (!an && (mp || /PD[\s.\-_]*\d{2}/i.test(t))) r.estranho = true; // parece PD, mas o numero nao da para ler
    if (an) r.tipo = '';
    // o vinculo pode estar em qualquer lugar do nome: "Vinc 1", "(Vinc.1)", "Vínculo 2", "1º vínculo"
    var sa = semAcento(nome), vi = /VINC[A-Z]*[^A-Z\d]{0,4}(\d)(?!\d)/.exec(sa) || /(?:^|\D)(\d)\s*[ºª°OA]?\s*VINC/.exec(sa); if (vi) r.vinc = vi[1];
    t = t.replace(/v[ií]nc[a-zí]*[^a-z\d]{0,4}\d(?!\d)/gi, ' ');
    var mc = /(?:^|\D)(0[1-9]|1[0-3])\s*[-\/.]?\s*(20\d{2})(?!\d)/.exec(t);
    if (mc) r.comp = mc[1] + '/' + mc[2];
    var resto = mc ? t.slice(mc.index + mc[0].length) : t, V = '(?<![\\d.,])(\\d{1,3}(?:\\.\\d{3})+|\\d+)(?:,(\\d{1,2})\\d?|\\.(\\d{1,2}))(?![.,]?\\d)';
    var mv = new RegExp('R\\$\\s*' + V).exec(resto) || new RegExp(V).exec(resto);
    if (mv) r.valor = mv[1].replace(/\./g, '').replace(/\B(?=(\d{3})+(?!\d))/g, '.') + ',' + ((mv[2] || mv[3]) + '0').slice(0, 2);
    return r;
  }
  function pessoaDe(nome) {
    var mp = RE_PROC.exec(nome);
    return (mp ? nome.slice(0, mp.index) : nome.split(' - ')[0]).replace(/[\s\-–]+$/, '').trim();
  }
  function chavePD(x) { return digitos((RE_PROC.exec(x.nome) || [])[0] || '') + '|' + x.pd; }
  // nome sem a palavra final: igual na PD, na Guia e no Comprovante
  function raizNome(nome) {
    return semAcento(nome).replace(/\.PDF$/, '').replace(RE_PD, '').replace(/COMPRO\w*( TE)?|GUIA|GUAI/g, '').replace(/\(\d\)\s*$/, '').replace(/[^A-Z0-9]/g, '');
  }
  // acha entre "outros" (Guias ou Comprovantes) os que sao da mesma parcela da PD
  function daParcela(pd, outros) {
    var igual = outros.filter(function (o) { return raizNome(o.nome) === raizNome(pd.nome); });
    if (igual.length) return { achou: igual, certo: igual.length === 1 };
    var c = outros.filter(function (o) { return o.comp && o.comp === pd.comp && !(o.vinc && pd.vinc && o.vinc !== pd.vinc); });
    if (!c.length) return { achou: [], certo: false };
    if (pd.vinc && c.some(function (o) { return o.vinc === pd.vinc; })) c = c.filter(function (o) { return o.vinc === pd.vinc; });
    var v = c.filter(function (o) { return o.valor && pd.valor && o.valor === pd.valor; });
    if (v.length > 1 && v.some(function (o) { return o.rp === pd.rp; })) v = v.filter(function (o) { return o.rp === pd.rp; });
    if (v.length) return { achou: v, certo: v.length === 1 };
    var sem = c.filter(function (o) { return !o.valor || !pd.valor; });
    if (sem.length) return { achou: sem, certo: sem.length === 1, fraco: true };
    return { achou: [], certo: false, outroValor: c };
  }

  // Guias/Comprovantes que podem ser desta PD: tira os que tem o nome igual ao de OUTRA PD (ex.: o outro vinculo)
  function semDono(pd, PDs, outros) {
    var eu = raizNome(pd.nome), dos = {}; PDs.forEach(function (y) { var r = raizNome(y.nome); if (r !== eu) dos[r] = 1; });
    return outros.filter(function (o) { return !dos[raizNome(o.nome)]; });
  }

  // ---------- contas (domicilio bancario de origem) ----------
  // "0000042374" -> "42374"; "0600004645" -> "4645" (operacao 06 da CAIXA)
  function contaCurta(n) {
    n = digitos(n); var m = /^\d{0,2}0{3,}([1-9]\d*)$/.exec(n);
    return m ? m[1] : n.replace(/^0+/, '');
  }
  // contas conhecidas: pasta que o pessoal usa, banco e agencia que tem que aparecer na PD
  var CONTAS = {
    '3123': { p: '312', b: '237', a: '6898', n: 'Bradesco' }, '42374': { p: '4237', b: '237', a: '6898', n: 'Bradesco' },
    '4645': { p: '464', b: '104', a: '0199', n: 'CAIXA', r: '464-5' }, '5752733096': { p: '5752', b: '104', a: '0199', n: 'CAIXA', r: '5752' },
    '2910608': { p: '2910', b: '001', a: '2234', n: 'BB' }, '2920611': { p: '2920', b: '001', a: '2234', n: 'BB' }
  };
  function apelido(conta) { return CONTAS[conta] ? CONTAS[conta].p : conta; }
  function pastaNumerica(n) { return /^\s*[\d.\-\/ ]+\s*$/.test(n) && digitos(n).length >= 3; }
  // a pasta "464-5", "464", "312" ou "3123" e da conta? Conta que nao esta na lista so casa com o numero inteiro.
  function pastaDaConta(nomePasta, conta) {
    if (!conta || !pastaNumerica(nomePasta)) return false;
    var d = digitos(nomePasta), c = CONTAS[conta];
    if (d === conta || contaCurta(d) === conta) return true;
    return !!c && d.indexOf(c.p) === 0 && conta.indexOf(d) === 0;
  }
  // texto da PD -> numero da PD, domicilio de origem e valor
  function lerTextoPD(t) {
    var r = { pd: '', conta: '', banco: '', ag: '', valor: '', modo: 'texto' };
    var mp = /\b(\d{4}PD\d{5})\b/.exec(t); if (mp) r.pd = mp[1];
    var i = t.search(/Origem/), f = t.indexOf('Favorecido', i);
    var q = i >= 0 ? t.slice(i, f > i ? f : i + 300) : '';
    var m = /(?:^|[^\d])(\d{3})\s*-\s*(\d{3,5})(?:-\w)?\s*-[\s|]*(\d[\d.\-]*\d)/.exec(q);
    if (m) { r.banco = m[1]; r.ag = m[2]; r.conta = contaCurta(m[3]); }
    var v = t.indexOf('Valor por Extenso'), mv = v >= 0 && /(?:^|[\s|])((?:\d{1,3}\.)*\d{1,3},\d{2})(?=[\s|]|$)/.exec(t.slice(v));
    if (mv) r.valor = mv[1];
    return r;
  }
  function centavos(v) { return parseInt(digitos(v), 10) || 0; }
  function reais(c) { return String(Math.floor(c / 100)).replace(/\B(?=(\d{3})+(?!\d))/g, '.') + ',' + ('0' + c % 100).slice(-2); }
  // vencimento escrito na linha digitavel / codigo de barras (contagem nova desde 22/02/2025)
  function vencimento(t) {
    t = String(t).replace(/\s+/g, ' ');
    var m = /\b\d{5}\.\d{5} \d{5}\.\d{6} \d{5}\.\d{6} \d (\d{4})\d{10}\b/.exec(t) || /\b\d{33}(\d{4})\d{10}\b/.exec(t), f = m ? +m[1] : 0;
    return f >= 1000 ? new Date(Date.UTC(2025, 1, 22) + (f - 1000) * 864e5).toISOString().slice(0, 10) : '';
  }
  function dataBR(iso) { return iso ? iso.slice(8) + '/' + iso.slice(5, 7) + '/' + iso.slice(0, 4) : ''; }

  // ---------- TODAS as regras de envio ficam aqui ----------
  // x: {pd, guia, guias, avisos, dup, ja, reenviar, completa, conta, manual, rp (PD lida), rg (Guia lida), proc, nomes}
  // data: dia do envio (AAAA-MM-DD). bloq = nao envia de jeito nenhum; avisos = so envia se a pessoa marcar "Conferi"
  function avaliar(x, data) {
    var b = [], a = (x.avisos || []).slice(), rp = x.rp, rg = x.rg, c = x.conta;
    if (!x.guia) b.push(x.guias ? 'escolha qual é a Guia desta PD' : 'a Guia ainda não está na pasta');
    if (x.dup) b.push('esta PD aparece ' + x.dup + ' vezes nas pastas de processo');
    if (x.ja && x.ja.length && !x.completa) (x.reenviar ? a : b).push((x.reenviar ? 'reenvio: ' : '') + 'já está em ' + x.ja.map(function (j) { return j.onde; }).join(' e em '));
    if (rp) {
      if (rp.falha) b.push(rp.falha);
      else if (!c) b.push(rp.modo === 'imagem' ? 'PD escaneada: abra a PD e escolha a conta' : 'não achei o domicílio de origem na PD: abra e escolha a conta');
      else if (x.manual) a.push('conta escolhida à mão, porque a PD não pôde ser lida');
      if (!x.manual && c && CONTAS[c] && (rp.banco !== CONTAS[c].b || rp.ag !== CONTAS[c].a)) b.push('a conta ' + c + ' está com banco/agência ' + rp.banco + ' - ' + rp.ag + ', diferente do normal');
      if (!x.manual && c && !CONTAS[c]) a.push('conta ' + c + ' não está na lista das contas conhecidas');
      if (rp.pd && rp.pd !== x.pd.pd) a.push('o nome diz ' + x.pd.pd + ', dentro do PDF está ' + rp.pd);
      if (rp.valor && x.pd.valor && centavos(rp.valor) !== centavos(x.pd.valor)) a.push('o nome diz R$ ' + x.pd.valor + ', dentro da PD está R$ ' + reais(centavos(rp.valor)));
    }
    if (x.guia && rg) {
      var vp = rp && rp.valor ? rp.valor : x.pd.valor;
      if (rg.falha) b.push(rg.falha);
      else {
        if (rg.venc && data && rg.venc < data) b.push('a Guia venceu em ' + dataBR(rg.venc) + ': emita outra');
        if (rg.valor && vp && centavos(rg.valor) !== centavos(vp)) a.push('a Guia é de R$ ' + rg.valor + ' e a PD é de R$ ' + reais(centavos(vp)));
        if (rg.proc && !procBate(rg, { proc: x.proc, nomes: x.nomes, maeProcs: [] }) && (rg.proc.length === 20 || !nomeBate(x.pessoa, rg.partes))) a.push(rg.proc.length === 20 ? 'a Guia é de OUTRO processo (' + rg.procTxt + ')' : 'a Guia usa outro número de processo (' + rg.procTxt + ')');
        if (!rg.proc && !rg.valor) a.push('não deu para ler a Guia: abra e confira processo, valor e vencimento');
        else if (!rg.venc) a.push('não achei o vencimento da Guia');
      }
    }
    return { bloq: b, avisos: a };
  }
  // ---------- leitura do PDF ----------
  function u8str(u8) { var s = ''; for (var i = 0; i < u8.length; i += 0x8000) s += String.fromCharCode.apply(null, u8.subarray(i, i + 0x8000)); return s; }
  async function inflar(u8) {
    var ds = new DecompressionStream('deflate'), w = ds.writable.getWriter(), r = ds.readable.getReader(), partes = [], tam = 0;
    w.write(u8).catch(function () {}); w.close().catch(function () {});
    function prazo() { return Promise.race([r.read(), sleep(5000).then(function () { throw new Error('prazo'); })]); }
    try { while (true) { var x = await prazo(); if (x.done) break; partes.push(x.value); tam += x.value.length; } } catch (e) { try { r.cancel(); } catch (e2) {} }
    var out = new Uint8Array(tam), p = 0; partes.forEach(function (c) { out.set(c, p); p += c.length; }); return out;
  }
  function a85(s) {
    s = s.replace(/\s/g, '').replace(/^<~/, '').replace(/~>[\s\S]*$/, '');
    var r = [], g = [], n;
    for (var i = 0; i < s.length; i++) {
      if (s[i] === 'z' && !g.length) { r.push(0, 0, 0, 0); continue; }
      g.push(s.charCodeAt(i) - 33);
      if (g.length === 5) { n = (((g[0] * 85 + g[1]) * 85 + g[2]) * 85 + g[3]) * 85 + g[4]; r.push(n >>> 24 & 255, n >>> 16 & 255, n >>> 8 & 255, n & 255); g = []; }
    }
    if (g.length) { var k = g.length; while (g.length < 5) g.push(84); n = (((g[0] * 85 + g[1]) * 85 + g[2]) * 85 + g[3]) * 85 + g[4]; r.push.apply(r, [n >>> 24 & 255, n >>> 16 & 255, n >>> 8 & 255, n & 255].slice(0, k - 1)); }
    return new Uint8Array(r);
  }
  function ocrCriar(TEMPL) {
    var GW = 12, GH = 16;
    // conteudo: textos dos content streams ja descompactados, na ordem
    function glifos(conteudos) {
      var res = [], pilha = [], ctm = [1, 0, 0, 1, 0, 0], nums = [], path = [], cur = null;
      function tr(x, y) { return [ctm[0] * x + ctm[2] * y + ctm[4], ctm[1] * x + ctm[3] * y + ctm[5]]; }
      conteudos.forEach(function (txt) {
        var re = /-?\d*\.?\d+(?:[eE][-+]?\d+)?|[A-Za-z*'"]+|\[|\]|<<|>>|\(|\)|\/[^\s\/\[\]()<>]+/g, m;
        while ((m = re.exec(txt))) {
          var t = m[0];
          if (/^-?\d*\.?\d+/.test(t)) { nums.push(parseFloat(t)); continue; }
          if (t === 'q') pilha.push(ctm.slice());
          else if (t === 'Q') ctm = pilha.pop() || [1, 0, 0, 1, 0, 0];
          else if (t === 'cm' && nums.length >= 6) {
            var n = nums.slice(-6), A = ctm;
            ctm = [n[0] * A[0] + n[1] * A[2], n[0] * A[1] + n[1] * A[3], n[2] * A[0] + n[3] * A[2], n[2] * A[1] + n[3] * A[3], n[4] * A[0] + n[5] * A[2] + A[4], n[4] * A[1] + n[5] * A[3] + A[5]];
          }
          else if (t === 'm' && nums.length >= 2) { cur = [['m', [tr(nums[nums.length - 2], nums[nums.length - 1])]]]; path.push(cur); }
          else if (t === 'l' && cur && nums.length >= 2) cur.push(['l', [tr(nums[nums.length - 2], nums[nums.length - 1])]]);
          else if ((t === 'c' || t === 'v' || t === 'y') && cur) {
            var k = t === 'c' ? 6 : 4, p = nums.slice(-k), ult = cur[cur.length - 1][1]; ult = ult[ult.length - 1];
            if (t === 'c') cur.push(['c', [tr(p[0], p[1]), tr(p[2], p[3]), tr(p[4], p[5])]]);
            else if (t === 'v') cur.push(['c', [ult, tr(p[0], p[1]), tr(p[2], p[3])]]);
            else cur.push(['c', [tr(p[0], p[1]), tr(p[2], p[3]), tr(p[2], p[3])]]);
          }
          else if (t === 're' && nums.length >= 4) {
            var r = nums.slice(-4);
            path.push([['m', [tr(r[0], r[1])]], ['l', [tr(r[0] + r[2], r[1])]], ['l', [tr(r[0] + r[2], r[1] + r[3])]], ['l', [tr(r[0], r[1] + r[3])]]]); cur = null;
          }
          else if (t === 'f' || t === 'F' || t === 'f*' || t === 'B' || t === 'B*' || t === 'b' || t === 'b*') {
            if (path.length) {
              var x0 = 1e9, y0 = 1e9, x1 = -1e9, y1 = -1e9;
              path.forEach(function (sp) { sp.forEach(function (op) { op[1].forEach(function (pt) { if (pt[0] < x0) x0 = pt[0]; if (pt[0] > x1) x1 = pt[0]; if (pt[1] < y0) y0 = pt[1]; if (pt[1] > y1) y1 = pt[1]; }); }); });
              if (x1 - x0 < 14 && y1 - y0 < 14 && x1 - x0 > 0.05 && y1 - y0 > 0.05) res.push({ bb: [x0, y0, x1, y1], path: path });
            }
            path = []; cur = null;
          }
          else if (t === 'n' || t === 'S' || t === 's') { path = []; cur = null; }
          if (!/^-?\d/.test(t)) nums = [];
        }
      });
      return res;
    }
    // rasteriza o glifo numa grade 12x16 (regra nonzero, 4x4 amostras por pixel)
    function rasterizar(g) {
      var x0 = g.bb[0], y0 = g.bb[1], w = Math.max(g.bb[2] - x0, 0.01), h = Math.max(g.bb[3] - y0, 0.01), ed = [];
      g.path.forEach(function (sp) {
        var pts = [];
        sp.forEach(function (op) {
          if (op[0] !== 'c') { pts.push(op[1][0]); return; }
          var a = pts[pts.length - 1] || op[1][0], b = op[1][0], c = op[1][1], d = op[1][2];
          for (var s = 1; s <= 8; s++) {
            var u = s / 8, v = 1 - u;
            pts.push([v * v * v * a[0] + 3 * v * v * u * b[0] + 3 * v * u * u * c[0] + u * u * u * d[0], v * v * v * a[1] + 3 * v * v * u * b[1] + 3 * v * u * u * c[1] + u * u * u * d[1]]);
          }
        });
        for (var i = 0; i < pts.length; i++) {
          var p = pts[i], q = pts[(i + 1) % pts.length];
          // y da grade cresce para baixo (topo do glifo = linha 0)
          ed.push([(p[0] - x0) / w * GW, (y0 + h - p[1]) / h * GH, (q[0] - x0) / w * GW, (y0 + h - q[1]) / h * GH]);
        }
      });
      var bits = new Array(GW * GH);
      for (var py = 0; py < GH; py++) for (var px = 0; px < GW; px++) {
        var cob = 0;
        for (var sy = 0; sy < 4; sy++) for (var sx = 0; sx < 4; sx++) {
          var X = px + (sx + 0.5) / 4, Y = py + (sy + 0.5) / 4, wn = 0;
          for (var e = 0; e < ed.length; e++) {
            var E = ed[e];
            if (E[1] <= Y) { if (E[3] > Y && (E[2] - E[0]) * (Y - E[1]) - (X - E[0]) * (E[3] - E[1]) > 0) wn++; }
            else if (E[3] <= Y && (E[2] - E[0]) * (Y - E[1]) - (X - E[0]) * (E[3] - E[1]) < 0) wn--;
          }
          if (wn !== 0) cob++;
        }
        bits[py * GW + px] = cob >= 7 ? 1 : 0;
      }
      return bits;
    }
    var tpl = null;
    function prepTpl() {
      if (tpl) return tpl;
      tpl = TEMPL.map(function (t) {
        var b = [], h = t[2];
        for (var i = 0; i < h.length; i++) { var v = parseInt(h[i], 16); b.push(v >> 3 & 1, v >> 2 & 1, v >> 1 & 1, v & 1); }
        return { c: t[0], asp: t[1], bits: b.slice(0, GW * GH) };
      });
      return tpl;
    }
    function classificar(g) {
      var bits = rasterizar(g), asp = (g.bb[2] - g.bb[0]) / Math.max(g.bb[3] - g.bb[1], 0.01), melhor = null, md = 1e9;
      prepTpl().forEach(function (t) {
        var d = 0; for (var i = 0; i < bits.length; i++) if (bits[i] !== t.bits[i]) d++;
        d += 40 * Math.abs(Math.log((asp + 0.05) / (t.asp + 0.05)));
        if (d < md) { md = d; melhor = t.c; }
      });
      return { c: melhor, d: md, bits: bits, asp: asp };
    }
    // texto em linhas (de cima para baixo), com espacos pelas distancias
    function texto(conteudos) {
      var gs = glifos(conteudos);
      if (gs.length < 20) return '';
      gs.forEach(function (g) { g.cls = classificar(g); g.h = g.bb[3] - g.bb[1]; });
      var hs = gs.map(function (g) { return g.h; }).sort(function (a, b) { return a - b; }), hMed = hs[Math.floor(hs.length / 2)] || 5;
      gs.sort(function (a, b) { return b.bb[1] - a.bb[1]; });
      var linhas = [];
      gs.forEach(function (g) {
        var base = g.bb[1], L = linhas.filter(function (l) { return Math.abs(l.base - base) < hMed * 0.45; })[0];
        if (L) L.gs.push(g); else linhas.push({ base: base, gs: [g] });
      });
      linhas.sort(function (a, b) { return b.base - a.base; });
      return linhas.map(function (L) {
        L.gs.sort(function (a, b) { return a.bb[0] - b.bb[0]; });
        var s = '', ant = null;
        L.gs.forEach(function (g) {
          if (ant && g.bb[0] - ant.bb[2] > Math.max(hMed, ant.h) * 0.45) s += ' ';
          s += g.cls.c; ant = g;
        });
        // em palavra MAIUSCULA, "l" e "I" (o OCR confunde)
        return s.replace(/[A-Za-z]+/g, function (w) { return /[A-Z].*[A-Z]/.test(w) && !/[a-km-z]/.test(w) ? w.replace(/l/g, 'I') : w; });
      }).join('\n');
    }
    return { glifos: glifos, rasterizar: rasterizar, classificar: classificar, texto: texto };
  }

  var TEMPL_OCR = [["C",0.898,"0f83fe706603c00c00c00c00c00c00c0060360378e3fc0f8"],["C",0.883,"0781fc3fe7cf707700e00e00e00e00e06e0ef1e7fc7f81f0"],["C",0.834,"0f81fe3fe70ff07e00e00e00e00e00e06f0770f7fe3fc0f8"],["C",0.854,"1f83fc70e606c02c00c00c00c00c00c03c0360670e3fc1f0"],["C",0.854,"0f81fc30e607e03c00c00c00c00c00c026036073063fc0f8"],["A",0.965,"0600700f00f009019819810830c3fc3fc606606606c03c03"],["A",0.948,"01c03c03c03e07e06e0ee0c61c61863fe3ff3ff707607e07"],["A",1.022,"0e00f00f01f01f81f819839c39c39c7fc7fe7fe606e07e07"],["A",0.98,"0600700f00f009019819819830c30c3fc7fe606606c03c03"],["A",0.915,"0600e00f00b01b019819831830c3fc3fc60e606406c03c03"],["I",0.138,"ffffffffffffffffffffffffffffffffffffffffffffffff"],["I",0.414,"03f07e07e07e0fc0fc1f81f81f83f03f03e07e07e0fc0fc0"],["I",0.213,"ffffffffffffffffffffffffffffffffffffffffffffffff"],["I",0.414,"03f03f07e07e07c0fc0fc1f81f81f83f03f07e07e07e0fc0"],["X",0.912,"60660630c30c1980f00f00600f00f019819c30c706606c03"],["X",0.935,"60770630c18c1980f00f00600f00f019819830c70e606e07"],["X",0.894,"60770630c18c1980f00f00600700f01d819c30c70e606c03"],["X",0.913,"60770630c38c1980d80f00600f00f019818c30c706606c03"],["E",0.79,"ffffffc00c00c00c00e00ffeffec00c00c00c00c00ffffff"],["E",0.966,"1ff3ff3ff3803803003fe7fe7fc700700600600ffcffcffc"],["E",0.761,"fffffffffe00e00e00ffeffeffee00e00e00e00fffffffff"],["E",0.744,"ffffffe00e00e00e00e00ffeffee00e00e00e00e00ffffff"],["E",0.756,"ffffffc00c00c00c00ffeffeffec00c00c00c00c00ffffff"],["O",0.949,"1f83fc70e606c03c03c03c03c03c03c03c0360670e3fc1f0"],["O",0.95,"0f81fc3fe78f707607e07e07e07e07e06e0ef1c7fc3f81e0"],["O",0.938,"1f03fc7fc70ee0fe07e07e07e07e07e07e0f70e7fe3fc1f0"],["O",0.938,"0f83fc7fe70e707e07e07e07e07e07e07f0770e7fe3fc0f8"],["O",0.933,"0781fc3fe78f707e07e07e07e07c07e07e0ee1e7fc7f83f0"],["N",0.825,"e03e03f03f03d83cc3cc3c63c63c33c33c1bc1fc0fc07c07"],["N",1.017,"3873873c73c73c67e67ee76e76e67e67c63ce3ce3ce1cc1c"],["N",0.805,"f07f07f87f87fc7fc7fe7ef7e77e7fe3fe3fe1fe0fe0fe07"],["N",0.782,"c03e03f03f03f83dc3cc3ce3c73c33c3bc1bc0fc0fc07c03"],["N",0.805,"e07f07f07f87fc7fc7fe7ee7ef7e77e3fe3fe1fe1fe0fe0f"],["M",0.965,"c03e07e07e07f0ff0fd0bd9bd9bd9bc93cf3cf3c63c63c63"],["M",1.172,"38738f38f38f78f79e69e69e6f66f66f6eeececceccccccc"],["M",0.978,"f0ff0ff0ff8ff9ff9ff9ff9bfdbffbef3ef3ef3ef3ef3e63"],["M",0.978,"f0ff0ff0ff1ff9ff9ff9fd9fdbfdffcf7cf7cf7cf7cf7c67"],["M",1,"e03e07e07f07f07f0fd0fd8bd9bc9bcd3cd3c73c73c63c63"],["F",0.72,"ffffffc00c00c00c00c00ffefffffec00c00c00c00c00c00"],["F",0.703,"ffffffe00e00e00e00e00ffeffce00e00e00e00e00e00e00"],["F",0.686,"ffffffe00e00e00e00e00e00ffffffe00e00e00e00e00e00"],["F",0.666,"ffffffc00c00c00c00e00ffeffec00c00c00c00c00c00c00"],["F",0.686,"ffffffc00c00c00c00c00c00ffffffc00c00c00c00c00c00"],["D",0.877,"ff0ffcc0ec06c07c03c03c03c03c03c03c06c0ec1cff8ff0"],["D",0.967,"1fc3fe3fe38738730730770770770770660e61effcff8ff0"],["D",0.848,"ff8ffcffee0ee0fe07e07e07e07e07e07e07e0effeffcff8"],["D",0.877,"ff0ff8c1cc0ec06c03c03c03c03c03c03c03c06c0effcff8"],["D",0.948,"3f83fc3fe38e38730770770770770760760ee1effcff8ff0"],["R",0.877,"ff8ffcc06c07c07c06c06ffeffcc38c18c1cc0cc0ec06c07"],["R",0.983,"1fe3ff3ff38738730730f7fe7fc7f8738618e1ce1ce0ee0e"],["R",0.913,"ff8ffcffee0ee0ee0ee1effcff8ff0e38e3ce1ce1ee0ee0f"],["R",0.854,"ff8ffcc0ec06c06c06c06c0effcff0c18c18c0cc0ec06c03"],["R",0.881,"ff8ffcc0cc06c06c06c0cff8ff0c70c38c18c0cc0ec06c07"],["L",0.632,"c00c00c00c00c00c00c00c00c00c00c00c00c00c00ffffff"],["L",0.759,"1e01c01c03c03c03c0380380780780780700700ffffffffe"],["L",0.696,"f00f00f00f00f00f00f00f00f00f00f00f00f00fffffffff"],["L",0.652,"e00e00e00e00e00e00e00e00e00e00e00e00e00e00ffffff"],["L",0.696,"e00e00e00e00e00e00e00e00e00e00e00e00e00fffffffff"],["1",0.62,"0e03e0760c60060060060060060060060060060060ffffff"],["1",0.38,"00f01f0ff7fffdfe1f01f01f01f01f01f01f01f01f01f01f"],["1",0.552,"00f01f07e3fe7fefbcc7c07c07c0780f80f80f00f01f01e0"],["1",0.45,"01f03f0ff3ffffffbfc3f03f03f03f03f03f03f03f03f03f"],["1",0.359,"00700f07f1fffcfc0f00f00f00f00f00f00f00f00f00f00f"],["0",0.67,"1f83fc70ee06e07c07c03c03c03c03c07e0760670e3fc1f8"],["0",0.712,"0780fe1fe3cf78f70f70ff0ff0ff0ef0ef1ef1c7f87f03e0"],["0",0.634,"1f03fc7fe71ef0ff0ff0ff0ff0ff0ff0ff0f70e7fe3fc1f8"],["0",0.637,"0f83fc70e606e07e07e07e07e07e07e07e07e0670e79c1f8"],["0",0.639,"1f83fc70e607e03e03e03e03e03e03e03e0360770e3fc0f8"],["4",0.729,"01c03c03c06c0ec0cc18c30c70c60ce1cfff01c00c00c00c"],["4",0.742,"00700f01f03e07e07e0ee1de39c79cffffffffe038038038"],["4",0.715,"01c03c07c07c0fc1fc1dc39c71cf1cfffffffff01c01c01c"],["4",0.697,"0180180380780f80d8198318618618ffffff01c018018018"],["4",0.703,"00c01c03c07c0fc0dc19c31c71ce1cffffff01c01c01c01c"],["-",3,"ffffffffffffffffffffffffffffffffffffffffffffffff"],["-",2.278,"7ff7ff7ff7ff7ff7ff7ff7fe7feffeffeffeffeffeffeffe"],["-",2.429,"ffffffffffffffffffffffffffffffffffffffffffffffff"],["-",2.182,"7ff7ff7ff7ff7ff7ffffffffffffffffeffeffeffeffeffe"],["e",0.822,"1f83fc78e706e07e03e03ffffffe00e00e0260778e3fe1f8"],["e",1.097,"07006006006046276effffff1f80f01f01f819839c38c108"],["e",0.909,"0f81fe3fe7cf787f07f07ffffffffee00f0ef1e7fc3f81f0"],["e",0.875,"0f01f83fc70ee06c07fffffffffc00c00e0760e79e3fc1f8"],["e",0.854,"1f83fc70e606c07c03ffffffc00c00c00e0060670e3fc1f8"],["d",0.594,"0030030030033f37ff607e07c03c03c03c07e0760f7ff3f3"],["d",0.848,"00700700700e1ee3fe7fe71ee1ce1ce1ce1ce3cf787f83f8"],["d",0.637,"0070070070071f73ff70f607e07e07e07e07e077073df1ff"],["d",0.605,"0070070070071f771f60fe07e07c07c07c07e07e0f7fb3e3"],["d",0.618,"0030030030031f33ff70f607e03c03c03e036077073ff0f9"],["/",0.351,"00700e00e01c01c0380780700f00e01e01c03c0780780f00"],["/",0.617,"00700e00e01c0180380700700e00e01c0180380700700e00"],["/",0.375,"00f00e01e01c0380380700700e01e01c0380380700700e00"],["/",0.388,"00f00e01e01c03c0380780f00f01e01c03c0380780700f00"],["/",0.376,"00700e00e01c01c0380780700e00e01c01c0380780700f00"],["B",0.794,"ff8ffcc0ec06c06c0effcff8ffec07c03c03c03c07ffeffc"],["B",0.948,"1fc3fe3ff38738738739e7fc7fe7fe70760760effeffcff8"],["B",0.848,"ff8ffcffee0ee0ee0effcffcffee0fe07e07e0fffeffeffc"],["B",0.745,"ff0ffcc0ec06c06c06c1cffcffec07c07c07c07c06ffeff8"],["B",0.931,"3fe3fe3ff3873873077fe7fc7fe70e707607e0effeffcff8"],["n",0.776,"c7cdfefcff07e07e07c07c07c07c07c07c07c07c07c07c07"],["n",1.046,"39e3be3ff3ef3c738778770f70e70e70e70ef0ef1ee1ce1c"],["n",0.778,"c7ccfed07e07e03e03e03e03e03e03e03e03e03e03e03e03"],["n",0.776,"efeffef07e07e07e07e07e07e07e07e07e07e07e07e07e07"],["n",0.778,"cfcdfef0ff07e03e03c03c03c03c03c03c03c03c03c03c03"],["i",0.36,"07f0ff1f01f0ffffff1f01f01f01f01f01f01f01f01f01f0"],["i",0.106,"fffffffff000ffffffffffffffffffffffffffffffffffff"],["i",0.414,"03f03f07e00007c0fc0fc1f81f83f83f03f07e07e07e0fc0"],["i",0.143,"ffffff000000ffffffffffffffffffffffffffffffffffff"],["i",0.36,"07f0fd0f00f0ffffff0f00f00f00f00f00f00f00f00f00f0"],["c",0.751,"0f83fe78e707e03e00c00c00c00e00e00e0370778e3fc0f8"],["c",0.932,"0781fe3fe7cf78f707f00f00f00f00f0ef1ef3c7fc7f81f0"],["c",0.83,"0f83fc79ef0ee07c00c00c00c00c00c07e0760770e3fc1f8"],["c",0.815,"1f83fc70e606e06e00e00e00e00e00e00e0760670e3fc1f8"],["c",0.909,"0fc1fe3fe7cf787f00f00f00e00e00e0ef1efbe7fc3f81e0"],["r",0.443,"f0ff3ff7dfe0fc0f80f80f80f80f80f80f80f80f80f80f80"],["r",0.837,"1ef1df3fe3fe3f03e03c03c0780780780780780f00f00f00"],["r",0.528,"e3eeffffefc0f00f00f00e00e00e00e00e00e00e00e00e00"],["r",0.474,"f1ff3ffff7e0780780700700700700700700700700700700"],["r",0.444,"f3ff7fffcf80f80f80f00f00f00f00f00f00f00f00f00f00"],["o",0.857,"1f83fc78e706e07e07e07e07e07e07e07e0770678e3fc1f8"],["o",1,"0f81fc3fe78f70ff07f07e07e0fe0fe0ef1efbc7fc3f81f0"],["o",0.875,"0f01fc3fe70ee07e03c03c03c03c03e03e0770778e3fc1f0"],["o",0.854,"1f83fc70ee06e07c03c03c03c03c03c03e07e0670e7fc1f8"],["o",0.916,"1f03f879c70ee06e07c03c03c03c03e07e0770e70e3fc1f8"],["g",0.604,"1e33ff60fe07e07e07e07e07e0770f3f70070077073fe1f8"],["g",0.594,"3f379f60fe07c03c03c03c03e0760f7fb1e300360779e3fc"],["g",0.628,"1f33ff707607c03c03c03e07e0770f3ff0e3007e067fe3fc"],["g",0.58,"3f37ff60fe07c07c03c03c07e07f0f7fb0030076067fe1f8"],["g",0.614,"1f33ff707607e03e03e03e0360779f3ff0034036073fe1f8"],["a",0.893,"1f03f871c60c00c00c1fc7fc70ce0cc0cc0cc1ce3e7ef3c3"],["a",0.887,"07c1fe3ff3cf38700707f3ff7fff8ff0ef1ef1effe7fe3ce"],["a",0.844,"1f83fe70ee07e0700701f3ff7f7f07c07c07e0ff3f7f73e3"],["a",0.877,"1f83fc7fe60ee0600601e1fe7f6f06e06c0ec0ee1e7f63e3"],["a",0.875,"1f83fc3fe70660700701f1ff7fff07e07e07e0fe1f7ff3e3"],["t",0.393,"0f00f00f0fff3f01f01f01f01f01f01f01f01f01f01ff07f"],["t",0.438,"00c03c0f81f8fffffeffe3e03e07e07e07c0fc0fe0ff87f8"],["t",0.357,"0201e01e01e0ffeffe1e01e01e01e01e01e01e01f01fe07f"],["t",0.395,"0c01c01c0ffeffe1c01c01c01c01c01c01c01c01e01ff0ff"],["t",0.394,"0e01e01e0ffeffe3e03e03e03e03e03e03e03e03e01ff0ff"],["P",0.794,"ff8ffec07c07c03c03c07c0effeff8c00c00c00c00c00c00"],["P",0.931,"3fe3fe3ff38738738770f7fe7fc7f8700700e00e00e00e00"],["P",0.738,"ff8ffec07c07c03c03c07ffeffcff0c00c00c00c00c00c00"],["P",0.761,"ffcffec07c03c03c03c07c1effcfc0c00c00c00c00c00c00"],["P",0.742,"ff8ffec06c03c03c03c03c07ffeff8c00c00c00c00c00c00"],["J",0.601,"03f03f007007007007007007007007007207e0778e7fc1f8"],["J",0.78,"00700f00f00e00e00e00e01e01c01c01ce3ce38ff8ff07e0"],["J",0.531,"007007007007007007007007007007007e07e07e0f7fe3f8"],["J",0.572,"07f03f007007007007007007007007007007e077077fe1fc"],["J",0.536,"007007007007007007007007007007007e07e0ff1e7fc3f0"],["u",0.776,"c03c03c03c03c03c03c03c03c03c03c07c07e07f0f7fb3f3"],["u",1.046,"38738f78f70f70e70e70e70ef1ef1ee1ce3cf7cffc7dc79c"],["u",0.817,"e07e07e07e07e07e07e07e07e07e07e07e07e0f73f7f71e3"],["u",0.776,"c07c07c07c07c07c07c07c07c07c07c07e07e0ffff7f33e3"],["u",0.778,"e03e03e03e03e03e03e03e03e03e03e07e07e0f7ff7fb3e3"],["m",1.293,"9cebdfcf3c63c63c63863863863863863863863863863863"],["m",1.581,"2e67ef7ff773773673663667667667e66e66e66c66ce6ce6"],["m",1.296,"9cefdfeffc73c63c61c61c61c61c61c61c61c61c61c61c61"],["m",1.325,"98cfdefffc63c63c63c63c63c63c63c63c63c63c63c63c63"],["m",1.323,"98efdfeffc63c63c61c61861861861861861861861861861"],["s",0.815,"1fc3fe706606e007003e01fc0fe00f007003c036073fe1f8"],["s",0.979,"07c1fe3ff38f3843c03f83fc1fe07e01ef0ef1e7fe3f81f0"],["s",0.802,"1f87fc71ee0ee06e007e03f81fe01e007c07e0770e7fe1f8"],["s",0.78,"1f83fe70ee07e00f007803f80fe01f007007c07f0f7fe3fc"],["s",0.778,"3fc7fe607e03e00f007e03fc0fe00f007403e03f077fe1f8"],["V",0.943,"c03c0360660660630c30c30c1181981980b00f00f0060060"],["V",0.949,"e07e06e0ee0e61c61c7387387307707607e03e03c03c0380"],["V",0.913,"c03e0360660660630430c30c1881981980900d00f0060060"],["V",0.941,"c03c0340260660620430c30c1081981980900f00f0060060"],["l",0.14,"ffffffffffffffffffffffffffffffffffffffffffffffff"],["l",0.397,"03f03e07e07e0fc0fc0fc1f81f83f03f03f07e07e07c0fc0"],["(",0.296,"01e0781f03c0780780f80f80f80f807807803c00f007801e"],["(",0.284,"01e0f81e03c0780f00f00f00f00f00f007803c01f007801e"],["(",0.279,"01e0781f03c0780780f00f00f00f00f807803c01e007801e"],["(",0.278,"01e0781f03e07c0780f80f80f80f807807c03e00f007801e"],["T",0.8,"ffffff060060060060060060060060060060060060060060"],["T",0.828,"ffffffffe0e00e00e01e01c01c01c01c03c03c0380380380"],["T",0.783,"fffffffff0f00f00f00f00f00f00f00f00f00f00f00f00f0"],["p",0.604,"cfcffee07e07e07c03c03e07e07f0edfecf8c00c00c00c00"],["p",0.831,"19c1fe3ff3c738738738778778e7de7fc778700e00e00e00"],["p",0.638,"cf8ffcf0ee06c07c07c07c07e07e0effcef8e00e00e00e00"],["p",0.611,"efcf9ee07e07e07e07e07e07e07e06ffcef8e00e00e00e00"],["p",0.618,"df8fbcf0ee07c07c07c07c07e07e0effcdf8c00c00c00c00"],[":",0.161,"fffffffff000000000000000000000000000000fffffffff"],[":",0.475,"07f07f07e0fe0000000000000000000000007f07f07f0fe0"],[":",0.185,"fffffffff000000000000000000000000000ffffffffffff"],[":",0.185,"ffffffffffff000000000000000000000000000fffffffff"],[":",0.202,"fffffffff000000000000000000000000000000fffffffff"],[")",0.277,"7801e00f803c01e01f00f00f00f00f01f01e03c0f81e0780"],[")",0.304,"7c01e007803c01e01e00f00f00f00f01e01e03c0781f07c0"],[")",0.278,"7801e00f007c03e01e00f00f00f00f01e03e07c0f81e0780"],["b",0.622,"e00e00e00e00e78ffef06e07e07e07e07e07e07f06f9eef8"],["b",0.78,"1c01c01c03c03fc3fe3cf38778770770770f78effeefce70"],["b",0.595,"c00c00c00c00cfcffee07e07c03c03c03c03e07f0effec7c"],["b",0.618,"c00c00c00c00df8ffcf0ee07c07c03c03c07e07e0effc9f8"],["b",0.616,"e00e00e00e00ef8ffcf0ee07e03e03e03e03e07e0effccf8"],["S",0.806,"1f83fe6066026007007c01f807e007003003e037077fe1f8"],["S",0.835,"0fc1fe3fe3873873c03e01f80fc03ec0ee0ee1effc7f81f0"],["S",0.771,"1f87fc7fef0fe0ff807f03fc1ff01f607e07f077ff7fe1f8"],["S",0.75,"0f03fc70ee07e036007c03f807e00f803c03e037063fc1f8"],["S",0.771,"1f83fc70e6064066007c03f807e00e007c03c036077fe1fc"],["v",0.964,"e07e0760660670e30c30c39c39c1981981f80f00f00f0060"],["v",0.914,"e07e0760660e70e30c31c39c1981b81f80f00f00f00f0060"],["v",0.915,"c03e0760660670e30c30c30c39c1981981980f00f00f00f0"],["v",0.912,"e07e0760670670e30c38c39c1981d81d80f00f00f00f0060"],["U",0.827,"c03c03c03c03c03c03c03c03c03c03c03c03e0760e3fc1f8"],["U",0.933,"30770770770670e70e60ee0ee0ee0ce1ce1ce3cff87f03e0"],["U",0.766,"c03c03c03c03c03c03c03c03c03c03c03c03e07f067fe1f8"],["U",0.915,"30770770770770670ee0ee0ee0ee0ee0ce1ce1cff87f83e0"],["8",0.66,"1f87de606e07e0760639e1f870ee07c03c03e07e077fe1f8"],["8",0.695,"0fc1fe3ff38738738f1fe3fc7fcf0ef0ee0ef1effc7fc3f0"],["8",0.648,"1f87fc79ef0ef0e71e3fc3fc7fef0ff0ff0ff0f7fe7fe1f8"],["8",0.652,"1f83fc70e60660670e3fc3fc70ee07e03e03e0770e3fc1f8"],["8",0.637,"1f83fc70ee06e0660e3fc3f879ee07c07c07e07e077de1f8"],["7",0.654,"ffffff00600e01c0180380300700600e00e00c01c01c01c0"],["7",0.702,"ffffffffe01c0380780f00e01e01c03c0380780700700f00"],["7",0.677,"fffffffff01e03c0380780700f00e01e01e01c03c03c03c0"],["7",0.653,"ffffff00e01c0180380700600e00c01c01c0180180380380"],["7",0.668,"ffffff00e00c01c0380380700600e00c01c01c01c0180180"],["2",0.652,"1f87fee06e0700700700e00c0380701e0380700e00ffffff"],["2",0.724,"0fc1fe3ff3c738700f00e01e03c0780f01e03c07fe7feffc"],["2",0.668,"1f83fc70e60760300300700e01c0380f01c03807007fffff"],["2",0.681,"1fc3fe7ff70f70700f00f01e03c0f81f03e07c07ffffffff"],["2",0.647,"1fc7fe707e0760300700600e01c0700e01c0780e00ffffff"],["6",0.659,"1f83dc706600e00e70dfcf0ee07c07c03e0760770e3fe0f8"],["6",0.678,"07c1fe3ff3877807f0ffcfdef0ef0ee0ee1ef1e7fc7f83f0"],["6",0.662,"0f83fc7fe78ef00f00ffcffef8ff0ff07f0778f7fe3fc1f8"],["6",0.64,"0f83fe70e607e00c00cfcf9ef07e03e03e036077063fe1f8"],["6",0.653,"0f83fc30e607600e20dfcffee06e07e07e0760770e3fc0f8"],[",",0.44,"fffffffffffffffffffff07f07e07e0fc0fc1fc3f83f07e0"],[",",0.436,"3ff3ff3ff3ff3ff3ff01f03f03f03f07f0fe3fc7f83e0180"],[",",0.374,"ffffffffffffffffff03f03f03f07f07f0fe3f8ff07e0300"],[",",0.374,"fffffffffffffffffffff03f03f07f07f0ff0fe1fc3f87f0"],[",",0.436,"fffffffffffffffffffff01f03f03f07f0fe3fc7f83e0180"],["9",0.645,"1f83fc60ee06e07c07e07e0771f3f300700640e61c7f81f0"],["9",0.695,"0f81fc3fe78f70770770f70f7ff3ff0fe01ef1cffc7f83e0"],["9",0.648,"1f87fc7fef1ef0ff0ff0ff1f7ff3ff00f00ff1e7fe3fc1f0"],["9",0.639,"1f87dc706e07e07e07e07e077ff3fb0e300760760e7fc1f0"],["9",0.667,"1f839c706e07c07c07e0760779f3f3007007e0660e3fc1f0"],["5",0.682,"7fe7fe6006006006007fc7fe607007003003e0770e7fc1f8"],["5",0.724,"1ff1ff1fe3c03803f83fc79e00e00e00ee0ef1cffc7f83f0"],["5",0.657,"3fe3fe7fe7807007f87fefbe60f00f00fe0ff0f7fe3fc1f8"],["5",0.643,"3fe3fe3007006006f87fee0e007003003c03e0770e3fc1f8"],["5",0.666,"3fe3fe3007006006707fc70e607007007407e07e0e7fc1f8"],["Z",0.802,"7ff7ff00600c01c0180300700e00c0180380700600ffffff"],["Z",0.897,"3ff3ff3ff01e01c03c0780f00e01e03c0380780ffeffeffe"],["Z",0.8,"7fe7fe00c00c0180300700600c01c0180300600600ffffff"],[".",0.875,"ffffffffffffffffffffffffffffffffffffffffffffffff"],[".",1.266,"3ff3ff3ff3ff3fe3fe7fe7fe7fe7fe7fc7fcffcffcffcffc"],[".",1.175,"3ff3ff7ff7ff7ff7fe7fe7fe7fe7fe7feffeffeffeffcffc"],[".",1.273,"3ff3ff3ff3ff3ff3ff7fe7fe7fe7fe7fe7feffeffeffeffc"],[".",1.273,"3ff7ff7ff7ff7fe7fe7fe7fe7fe7feffcffcffcffcffcffc"],["3",0.659,"1f87fe606e0700700601c0f80fc00e007003e07f077fe1f8"],["3",0.662,"1f83fc7fef1e01e01e07c0fc01e00f00ff0ff0f7fe3fc1f0"],["3",0.654,"1f03fc70e60e40e00e01c07c01e007007407e0760e3fc1f8"],["3",0.646,"1f87bc60ee0600600e03c0fc00e007007c03e07e067fc3f8"],["3",0.668,"1f83fc60ee0600600600e0f80fc006007007e076063fc1f8"],["h",0.583,"e00e00e00e00efcfdee07e07e07e07e07e07e07e07e07e07"],["G",0.938,"0f83fc70e603c00c00c00c00c3fc1fc03c036037073fe0f8"],["G",0.95,"0781fc3fe387707600e00e3ee3ee3ee0ee0ee0e7fe7fc3f0"],["G",0.933,"0fc1fe3fe707707e00e00e3ee3fc3ee06e0ee0e7fe3fc1f0"],["G",0.896,"0f81fc30e603603c00c00c00c1fc1fc03e036037073fe0fc"],["G",0.896,"0f83fc706606603c00c00c00c3fc1fc03c036033071fe0f8"],["H",0.805,"c03c03c03c03c03c03c07ffffffc03c03c03c03c03c03c03"],["H",0.783,"c03c03c03c03c03c03ffffffc03c03c03c03c03c03c03c03"],["w",1.501,"c67c67ce6ce6ce6ceedecdecfbc7bc738738738738730630"],["w",1.423,"c63c63c634624726f66f66f669629439c39c39c39c39c198"],["w",1.393,"c63c63c63c624724f26f66f669669429439c39c39c39c308"]];
  var ocrPdf = null;
  function ocr() { return ocrPdf || (ocrPdf = ocrCriar(TEMPL_OCR)); }

  async function textoPdf(u8) {
    var bin = u8str(u8), out = [], pos = 0, conteudos = [];
    while (true) {
      var s = bin.indexOf('stream', pos); if (s < 0) break;
      if (bin.slice(s - 3, s) === 'end') { pos = s + 6; continue; }
      var ini = s + 6; if (bin[ini] === '\r') ini++; if (bin[ini] === '\n') ini++;
      var fim = bin.indexOf('endstream', ini); if (fim < 0) break;
      var dic = bin.slice(Math.max(0, bin.lastIndexOf('obj', s)), s);
      pos = fim + 9;
      if (/\/Subtype\s*\/Image|\/FontFile|\/Length1/.test(dic)) continue;
      // tira a quebra de linha antes do "endstream": o Chrome descarta o fim do texto se sobrar lixo depois dos dados
      var fimD = fim, lenD = /\/Length\s+(\d+)(?!\s+\d+\s+R)/.exec(dic);
      if (lenD && ini + (+lenD[1]) <= fim) fimD = ini + (+lenD[1]);
      else while (fimD > ini && /[\r\n ]/.test(bin[fimD - 1])) fimD--;
      var dados = u8.subarray(ini, fimD), txt;
      if (/ASCII85Decode/.test(dic)) dados = a85(bin.slice(ini, fimD));
      txt = /FlateDecode/.test(dic) ? u8str(await inflar(dados)) : u8str(dados);
      conteudos.push(txt);
      var re = /\((?:\\[\s\S]|[^\\)])*\)/g, m, linha = [];
      while ((m = re.exec(txt))) {
        linha.push(m[0].slice(1, -1).replace(/\\([0-7]{1,3}|[\s\S])/g, function (x, c) {
          if (/^[0-7]/.test(c)) return String.fromCharCode(parseInt(c, 8));
          return { n: '\n', r: '\r', t: '\t', b: '\b', f: '\f' }[c] || c;
        }));
      }
      out.push(linha.join(' '));
    }
    var texto = out.join('\n');
    // sem texto de verdade: tenta ler os contornos das letras
    if (texto.replace(/[^A-Za-z0-9]/g, '').length < 40 && conteudos.length) {
      try { var o = ocr().texto(conteudos); if (o) return o; } catch (e) {}
    }
    return texto;
  }
  function valorDeCentavos(s) {
    var n = parseInt(s, 10); if (!(n > 0)) return '';
    var r = String(n); while (r.length < 3) r = '0' + r;
    return r.slice(0, -2).replace(/\B(?=(\d{3})+(?!\d))/g, '.') + ',' + r.slice(-2);
  }
  // le processo, valor, ID e nomes escritos na guia (BB ou CAIXA)
  function infoGuia(txt) {
    var g = { banco: '', proc: '', procTxt: '', valor: '', id: '', conta: '', partes: '', legivel: false };
    var t = String(txt || '').replace(/\s+/g, ' ');
    var mb = /Processo:\s*(.+?)\s+-\s+ID\s*(\d{15,19})/i.exec(t);
    if (mb) {
      g.banco = 'BB'; g.procTxt = mb[1].trim(); g.id = mb[2];
      var pt = /^(.*?)\bProcesso:/i.exec(t); g.partes = pt ? pt[1].slice(-250) : '';
    } else if (/txtProcesso|txtConta/.test(t)) {
      g.banco = 'CAIXA';
      var mc = /txtProcesso\s+([\d.\-]+)/.exec(t); g.procTxt = mc ? mc[1] : '';
      var ct = /txtConta\s+(\S+)/.exec(t); g.conta = ct ? ct[1] : '';
      var ti = /txtTedJudicialId\s+(\d+)/.exec(t); g.id = ti ? ti[1] : '';
    } else if (/CAIXA\s*ECON|\b104.?0\b/.test(t) && /PROCESSO\s*:/.test(t)) {
      // guia da CAIXA lida por OCR (PDF impresso)
      g.banco = 'CAIXA';
      var mo = /PROCESSO\s*:\s*([\d.\-]+)/.exec(t); g.procTxt = mo ? mo[1] : '';
      var co = /CONTA\s*:\s*([\d.\-]+)/.exec(t); g.conta = co ? co[1] : '';
      var io = /\b[lI1]D\s*:\s*(\d{15,20})/.exec(t); g.id = io ? io[1] : '';
    }
    g.proc = digitos(g.procTxt);
    // valor: fim da linha digitavel (BB) ou do codigo de barras de 47 digitos (CAIXA)
    var ld = /\b\d{5}\.\d{5} \d{5}\.\d{6} \d{5}\.\d{6} \d (\d{14})\b/.exec(t), cb = /\b(\d{47})\b/.exec(t);
    if (ld) g.valor = valorDeCentavos(ld[1].slice(4)); else if (cb) g.valor = valorDeCentavos(cb[1].slice(37));
    if (!g.valor) { var vr = /R\$\s+([\d.]+,\d{2})\s+GUIA/i.exec(t); if (vr) g.valor = vr[1]; }
    g.legivel = !!(g.proc && g.valor);
    return g;
  }
  var PREP = { DE: 1, DA: 1, DO: 1, DOS: 1, DAS: 1, VINC: 1 };
  // o nome da pessoa aparece na guia (Reclamante/Reclamado/Autor)? null = nao da para saber
  function nomeBate(pessoa, partes) {
    var p = semAcento(partes), tk = semAcento(pessoa).split(/[^A-Z]+/).filter(function (w) { return w.length >= 3 && !PREP[w]; });
    if (!tk.length || !p) return null;
    return tk.filter(function (w) { return p.indexOf(w) >= 0; }).length >= Math.min(2, tk.length);
  }
  // o processo da guia e o da pasta? (aceita o numero antigo do TJ se ele estiver no nome da pasta/PD ou na guia mae)
  function procBate(g, ctx) {
    if (!g.proc) return null;
    if (g.proc.length === 20 && g.proc === digitos(ctx.proc)) return true;
    var onde = (ctx.nomes || []).map(digitos).join(' ') + ' ' + (ctx.maeProcs || []).join(' ');
    return g.proc.length >= 10 && onde.indexOf(g.proc) >= 0;
  }
  // textos dos conteudos do PDF, na ordem
  async function conteudos(u8) {
    var b = u8str(u8), res = [], pos = 0;
    while (true) {
      var s = b.indexOf('stream', pos); if (s < 0) break;
      if (b.slice(s - 3, s) === 'end') { pos = s + 6; continue; }
      var i = s + 6; if (b[i] === '\r') i++; if (b[i] === '\n') i++;
      var f = b.indexOf('endstream', i); if (f < 0) break;
      var d = b.slice(Math.max(0, b.lastIndexOf('obj', s)), s); pos = f + 9;
      if (/\/Subtype\s*\/Image|\/FontFile|\/Length1/.test(d)) continue;
      // tamanho exato (direto ou em outro objeto "7 0 R"): sobra no fim faz o Chrome descartar o final
      var e = 0, L = /\/Length\s+(\d+)(?!\s+\d+\s+R)(?!\d)/.exec(d), R = /\/Length\s+(\d+)\s+0\s+R/.exec(d);
      if (L) e = i + (+L[1]); else if (R) { var m = new RegExp('[\\r\\n ]' + R[1] + ' 0 obj\\s+(\\d+)').exec(b); if (m) e = i + (+m[1]); }
      if (e <= i || e > f) { e = f; while (e > i && /[\r\n ]/.test(b[e - 1])) e--; }
      res.push(/FlateDecode/.test(d) ? u8str(await inflar(u8.subarray(i, e))) : b.slice(i, e));
    }
    return res;
  }
  function textos(c) {
    return c.map(function (t) {
      return (t.match(/\((?:\\[\s\S]|[^\\)])*\)/g) || []).map(function (x) { return x.slice(1, -1).replace(/\\([0-7]{1,3}|[\s\S])/g, function (a, y) { return /^[0-7]/.test(y) ? String.fromCharCode(parseInt(y, 8)) : y; }); }).join(' | ');
    }).join('\n');
  }
  // PD salva pelo "Imprimir em PDF": as letras viram desenho. Le so os quadros Documento e Domicilio de Origem.
  function quadro(gl, x0, x1, y0, y1) {
    var L = [];
    gl.forEach(function (g) {
      var b = g.bb; if (b[0] <= x0 || b[2] >= x1 || b[1] <= y0 || b[3] >= y1) return;
      var c = ocr().classificar(g), l = L.filter(function (l) { return Math.abs(l.y - b[3]) < 3.2; })[0];
      if (!l) L.push(l = { y: b[3], g: [] });
      l.g.push([b[0], b[2], c.c]);
    });
    L.sort(function (a, b) { return b.y - a.y; });
    return L.map(function (l) { l.g.sort(function (a, b) { return a[0] - b[0]; }); var s = '', p = null; l.g.forEach(function (g) { if (p !== null && g[0] - p > 3) s += ' '; s += g[2]; p = g[1]; }); return s; });
  }
  function lerDesenho(c) {
    var gl = ocr().glifos(c), r = { pd: '', conta: '', banco: '', ag: '', valor: '', modo: 'desenho' }; if (gl.length < 200) { r.modo = 'imagem'; return r; }
    var m = /(\d{4}PD\d{5})/.exec(quadro(gl, 360, 460, 715, 760).join(' ')); if (m) r.pd = m[1];
    // a conta tem que ser uma das conhecidas: um digito mal lido nao pode mandar a PD para a pasta errada
    var t = quadro(gl, 460, 582, 670, 745).join(' '), n = /\b(\d{3}) (\d{4}) ([\d ]+)/.exec(t.replace(/-/g, ' ').replace(/\s+/g, ' '));
    if (n) { var k = contaCurta(n[3]); if (CONTAS[k]) { r.banco = n[1]; r.ag = n[2]; r.conta = k; } }
    var v = /va[lI1]or([^A-Za-z]*)$/i.exec(quadro(gl, 455, 582, 612, 680).join(' ')); v = v ? digitos(v[1]) : '';
    if (v.length >= 3) r.valor = v;
    return r;
  }
  async function lerPD(u8) {
    var c = await conteudos(u8), r = lerTextoPD(textos(c));
    return r.conta ? r : lerDesenho(c);
  }
  async function lerGuia(u8) {
    var t = await textoPdf(u8), g = infoGuia(t);
    return { proc: g.proc, procTxt: g.procTxt, valor: g.valor, partes: g.partes, banco: g.banco, venc: vencimento(t) };
  }
  // PD escaneada: recorta o quadro "Domicilio Bancario Origem" da imagem para a pessoa ver
  async function recorte(u8) {
    var b = u8str(u8), pos = 0;
    while (true) {
      var s = b.indexOf('stream', pos); if (s < 0) return '';
      if (b.slice(s - 3, s) === 'end') { pos = s + 6; continue; }
      var i = s + 6; if (b[i] === '\r') i++; if (b[i] === '\n') i++;
      var f = b.indexOf('endstream', i), d = b.slice(Math.max(0, b.lastIndexOf('obj', s)), s); if (f < 0) return ''; pos = f + 9;
      if (!/Subtype\s*\/Image/.test(d) || !/DCTDecode/.test(d)) continue;
      try {
        var m = await createImageBitmap(new Blob([u8.subarray(i, f)], { type: 'image/jpeg' })), k = m.height / m.width;
        if (k < 1.3 || k > 1.5 || m.width < 600) continue;
        var c = document.createElement('canvas'); c.width = 440; c.height = 150;
        c.getContext('2d').drawImage(m, 455 / 595 * m.width, 109 / 842 * m.height, 130 / 595 * m.width, 130 / 595 * m.width * 150 / 440, 0, 0, 440, 150);
        return c.toDataURL('image/jpeg', 0.8);
      } catch (e) {}
    }
  }

  // ---------- SharePoint (usa o login que ja esta aberto) ----------
  var H = { Accept: 'application/json;odata=nometadata' };
  function q(s) { return encodeURIComponent(String(s).replace(/'/g, "''")); }
  async function req(url, opt) {
    opt = opt || {}; opt.credentials = 'include'; opt.headers = Object.assign({}, H, opt.headers || {});
    for (var t = 0; ; t++) {
      var r;
      try { r = await fetch(SITE + '/_api/' + url, opt); }
      catch (e) {
        // gravacao nao e repetida as cegas: o arquivo pode ter chegado
        if (!opt.method && t < 3) { await sleep(1500 * (t + 1)); continue; }
        throw new Error('sem conexão com o SharePoint');
      }
      if ([406, 429, 503].indexOf(r.status) >= 0 && t < 7) {
        var ra = parseInt(r.headers.get('Retry-After') || '0', 10);
        await sleep((ra > 0 ? Math.min(ra, 60) : Math.min(2 * (t + 1), 15)) * 1000 + Math.random() * 800);
        continue;
      }
      return r;
    }
  }
  function erro(r, oque) {
    var e = new Error(oque + ': ' + ({ 401: 'o login expirou, recarregue a página (F5)', 403: 'sem permissão, ou o login expirou (recarregue com F5)', 404: 'não encontrado', 409: 'já existe', 423: 'arquivo aberto ou bloqueado por alguém' }[r.status] || 'o SharePoint respondeu ' + r.status));
    e.status = r.status; return e;
  }
  async function getJ(url, oque) { var r = await req(url); if (!r.ok) throw erro(r, oque || 'erro ao ler a pasta'); return r.json(); }
  function campos(p) { return ['Name', 'UniqueId', 'ServerRelativeUrl'].map(function (c) { return p + c; }).join(','); }
  function camposArq(p) { return campos(p) + ',' + p + 'Length,' + p + 'TimeLastModified'; }
  var SEL = '$expand=Folders,Files&$select=' + campos('Folders/') + ',' + camposArq('Files/');
  // a pasta, as subpastas com os arquivos delas, e as pastas de dentro: 2 niveis por pedido
  var SEL2 = '$expand=Files,Folders,Folders/Files,Folders/Folders&$select=' + [camposArq('Files/'), campos('Folders/'), camposArq('Folders/Files/'), campos('Folders/Folders/')].join(',');
  function porCaminho(p, sel) { return getJ("web/GetFolderByServerRelativePath(decodedurl=@p)?@p='" + q(p) + "'&" + (sel || SEL)); }
  function porId(id, sel) { return getJ("web/GetFolderById('" + id + "')?" + (sel || SEL)); }
  async function baixar(id, oque) {
    var r = await req("web/GetFileById('" + id + "')/$value", { headers: { Accept: '*' + '/*' } });
    if (!r.ok) throw erro(r, 'não consegui abrir ' + oque);
    var u8 = new Uint8Array(await r.arrayBuffer());
    if (u8str(u8.subarray(0, 1024)).indexOf('%PDF') < 0) throw new Error(oque + ' não é um PDF válido');
    return u8;
  }
  var digest = { v: '', t: 0 };
  async function autorizacao(novo) {
    if (novo || Date.now() - digest.t > 15 * 60000) {
      var r = await req('contextinfo', { method: 'POST' });
      if (!r.ok) throw erro(r, 'não consegui autorização para gravar');
      digest = { v: (await r.json()).FormDigestValue, t: Date.now() };
    }
    return digest.v;
  }
  async function gravar(url, corpo, oque) {
    for (var t = 0; ; t++) {
      var r = await req(url, { method: 'POST', headers: { 'X-RequestDigest': await autorizacao(t > 0) }, body: corpo });
      if (r.ok) return r.json().catch(function () { return {}; });
      if (r.status === 403 && !t) continue;
      throw erro(r, oque);
    }
  }
  async function infoArq(p) {
    var r = await req("web/GetFileByServerRelativePath(decodedurl=@p)?@p='" + q(p) + "'&$select=Length,UniqueId");
    if (r.status === 404) return null;
    if (!r.ok) throw erro(r, 'não consegui conferir o arquivo no destino');
    return r.json();
  }
  // grava (sem substituir) e confere no destino. Devolve false se o mesmo arquivo ja estava la.
  async function porNoDestino(nome, u8, pasta, oque) {
    var alvo = pasta + '/' + nome, ja = await infoArq(alvo);
    if (ja) {
      if (+ja.Length === u8.length) return false;
      throw new Error('já existe na pasta um arquivo com o nome d' + oque + ', mas com outro conteúdo. Abra e confira');
    }
    await gravar("web/GetFolderByServerRelativePath(decodedurl=@p)/Files/AddUsingPath(decodedurl=@n,overwrite=false)?@p='" + q(pasta) + "'&@n='" + q(nome) + "'", u8, 'não consegui gravar ' + oque);
    var j = await infoArq(alvo);
    if (!j || +j.Length !== u8.length) throw new Error(oque + ' não ficou igual no destino: abra e confira');
    return true;
  }
  async function novaPasta(onde, nome) {
    await gravar("web/GetFolderByServerRelativePath(decodedurl=@p)/Folders/AddUsingPath(decodedurl=@n)?@p='" + q(onde) + "'&@n='" + q(nome) + "'", null, 'não consegui criar a pasta ' + nome);
  }
  async function emParalelo(fila, n, tarefa) {
    var ativos = 0, parou = null;
    async function braco() {
      while (!parou) {
        var x = fila.shift();
        if (x === undefined) { if (!ativos) return; await sleep(50); continue; }
        ativos++; try { await tarefa(x); } catch (e) { parou = e; } finally { ativos--; }
      }
    }
    var b = []; for (var i = 0; i < n; i++) b.push(braco());
    await Promise.all(b); if (parou) throw parou;
  }
  function link(p, pasta) {
    function e(s) { return encodeURIComponent(s).replace(/[()'!*]/g, function (c) { return '%' + c.charCodeAt(0).toString(16).toUpperCase(); }); }
    return pasta ? location.origin + SITE + '/Shared%20Documents/Forms/AllItems.aspx?id=' + e(p) : location.origin + p.split('/').map(e).join('/') + '?web=1';
  }
  function a(url, txt, pasta) { return '<a target="_blank" rel="noopener" href="' + esc(link(url, pasta)) + '">' + esc(txt) + '</a>'; }

  // ---------- datas ----------
  var NM = ['janeiro', 'fevereiro', 'março', 'abril', 'maio', 'junho', 'julho', 'agosto', 'setembro', 'outubro', 'novembro', 'dezembro'], DS = ['domingo', 'segunda', 'terça', 'quarta', 'quinta', 'sexta', 'sábado'];
  function dois(n) { return ('0' + n).slice(-2); }
  function iso(d) { return d.getFullYear() + '-' + dois(d.getMonth() + 1) + '-' + dois(d.getDate()); }
  function hoje() { return iso(new Date()); }
  function porExtenso(i) { var d = new Date(i + 'T12:00'); return DS[d.getDay()] + ', ' + d.getDate() + ' de ' + NM[d.getMonth()] + ' de ' + d.getFullYear() + (i === hoje() ? ' (hoje)' : ''); }
  // "29 10 - CBMERJ" em "10 2026" -> {iso:'2026-10-29', resto:'CBMERJ'}; pasta que nao e data do mes -> null
  function lerDia(nome, mes) {
    var m = /^\s*(\d{2})[ .\-_](\d{2})(?!\d)\s*[-–]?\s*(.*)$/.exec(nome); if (!m || +m[2] !== mes.m) return null;
    var d = new Date(mes.a, mes.m - 1, +m[1], 12); if (d.getDate() !== +m[1]) return null;
    return { iso: iso(d), resto: m[3] };
  }

  // ---------- destino: RP / ano / mes / data ----------
  var anos = {}, meses = [], ano = 0, mes = null, dias = [], foraDoPadrao = [], dia = null, arvore = null;
  async function carregarMeses() {
    var h = new Date(), min = h.getFullYear() - 1; anos = {}; meses = [];
    var fs = (await porCaminho(DEST)).Folders.filter(function (f) { return /^\d{4}$/.test(f.Name) && +f.Name >= min; });
    for (var i = 0; i < fs.length; i++) {
      anos[fs[i].Name] = fs[i].ServerRelativeUrl;
      (await porId(fs[i].UniqueId)).Folders.forEach(function (f) {
        var m = /^(\d{2})\s+(\d{4})$/.exec(f.Name.trim());
        if (m && m[2] === fs[i].Name && +m[1] >= 1 && +m[1] <= 12) meses.push({ a: +m[2], m: +m[1], nome: f.Name, id: f.UniqueId, url: f.ServerRelativeUrl, n: +(m[2] + m[1]) });
      });
    }
  }
  function acharMes(a, m) { return meses.filter(function (x) { return x.a === a && x.m === m; })[0] || null; }
  async function escolherMes(m, diaIso) {
    mes = m; ano = m.a; dia = null; arvore = null; dias = []; foraDoPadrao = []; avaliarTodas(); desenhar();
    info('Lendo as datas de ' + NM[m.m - 1] + '…');
    var r = (await porId(m.id)).Folders; if (mes !== m) return;
    r.forEach(function (f) { var d = lerDia(f.Name, m); if (d) dias.push({ nome: f.Name, id: f.UniqueId, url: f.ServerRelativeUrl, iso: d.iso, resto: d.resto }); else foraDoPadrao.push(f.Name); });
    dias.sort(function (x, y) { return (x.iso + x.nome).localeCompare(y.iso + y.nome); });
    var d = diaIso && dias.filter(function (x) { return x.iso === diaIso; })[0];
    if (d) await escolherDia(d); else { desenhar(); }
  }
  async function escolherDia(d) {
    dia = d; arvore = null; especial = ''; desenhar(); info('Lendo a pasta ' + d.nome + '…');
    var t = await lerArvore(d); if (dia !== d) return;
    arvore = t; avaliarTodas(); desenhar();
    if (!ocupado && faltaMetade().length) { travar(true); await lerPares(faltaMetade()); travar(false); avaliarTodas(); desenhar(); }
  }
  // PD que ja esta nesta data sem a Guia: le o par para poder completar
  function faltaMetade() { return linhas.filter(function (l) { return arvore && !l.rp && l.guia && l.ja.length === 1 && !l.ja[0].guia && l.ja[0].url.indexOf(arvore.url) === 0; }); }
  function arq(f) { var x = lerNome(f.Name); x.id = f.UniqueId; x.url = f.ServerRelativeUrl; x.tam = +f.Length; x.mod = f.TimeLastModified || ''; return x; }
  // pastas da data: {url,nome,nivel,arqs,sub}
  async function lerArvore(d) {
    var j = await porId(d.id, SEL2), t = { nome: d.nome, url: d.url, iso: d.iso, arqs: j.Files.map(arq), pastas: [] };
    for (var i = 0; i < j.Folders.length; i++) {
      var f = j.Folders[i], p = { nome: f.Name, url: f.ServerRelativeUrl, arqs: (f.Files || []).map(arq), sub: [] };
      if ((f.Folders || []).length) (await porId(f.UniqueId, SEL2)).Folders.forEach(function (s) { p.sub.push({ nome: s.Name, url: s.ServerRelativeUrl, arqs: (s.Files || []).map(arq), sub: [] }); });
      t.pastas.push(p);
    }
    t.pastas.sort(function (x, y) { return x.nome.localeCompare(y.nome); });
    return t;
  }
  function todasPastas(t) { var r = []; t.pastas.forEach(function (p) { r.push(p); p.sub.forEach(function (s) { r.push({ nome: p.nome + ' / ' + s.nome, folha: s.nome, mae: p.nome, url: s.url, arqs: s.arqs }); }); }); return r; }
  function mesmaSec(pasta, sec) { var x = semAcento(pasta).replace(/[^A-Z]/g, ''), y = semAcento(sec).replace(/[^A-Z]/g, ''); return !!x && (x === y || 'RP' + x === y); }
  // pasta da conta dentro da data -> {url,nome} | {falta,criarEm,novo} | {erro}
  function pastaCerta(t, conta, sec, primeiroSec) {
    if (!t || !conta) return null;
    var s = t.pastas.filter(function (p) { return !pastaNumerica(p.nome) && mesmaSec(p.nome, sec); })[0];
    function em(lista, mae) {
      var c = lista.filter(function (p) { return pastaDaConta(p.nome, conta); });
      if (c.length > 1) { var ex = c.filter(function (p) { return p.nome.trim() === apelido(conta); }); if (ex.length === 1) c = ex; }
      if (c.length > 1) return { erro: 'há mais de uma pasta da conta ' + apelido(conta) };
      return c.length ? { url: c[0].url, nome: (mae ? mae + ' / ' : '') + c[0].nome, folha: c[0].nome } : null;
    }
    var noDia = em(t.pastas, ''), naSec = s ? em(s.sub, s.nome) : null;
    var r = primeiroSec ? naSec || (s ? null : noDia) : noDia || naSec; if (r) return r;
    return s ? { falta: s.nome + ' / ' + apelido(conta), criarEm: s.url, novo: apelido(conta) } : { falta: apelido(conta), criarEm: t.url, novo: apelido(conta) };
  }
  var especial = '';
  function destinoDe(l) {
    if (!arvore || !l.conta) return null;
    if (especial) { var p = todasPastas(arvore).filter(function (x) { return x.url === especial; })[0]; return p ? { url: p.url, nome: p.nome, folha: p.folha || p.nome, especial: true } : null; }
    return pastaCerta(arvore, l.conta, l.sec);
  }

  // ---------- o que ja foi enviado, em todos os meses desde o ano passado ----------
  var enviadas = {};
  // guarda o mes em pouco espaco: lista de pastas + numero da pasta em cada PD
  function fecharMes(v) { var ps = [], ix = {}, k = {}; Object.keys(v).forEach(function (c) { k[c] = v[c].map(function (j) { if (ix[j.url] === undefined) { ix[j.url] = ps.length; ps.push([j.onde, j.url]); } return [ix[j.url], j.guia ? 1 : 0]; }); }); return { p: ps, k: k }; }
  function abrirMes(g) { var v = {}; Object.keys(g.k).forEach(function (c) { v[c] = g.k[c].map(function (j) { return { onde: g.p[j[0]][0], url: g.p[j[0]][1], guia: !!j[1] }; }); }); return v; }
  async function lerEnviadas(soRecentes) {
    var h = new Date(), lim = new Date(h.getFullYear(), h.getMonth() - 1, 1), nLim = lim.getFullYear() * 100 + lim.getMonth() + 1;
    var guardado = lerLS('meses3', {}), novo = {}, fila = [], lidas = 0;
    if (soRecentes) await carregarMeses();
    var res = {};
    meses.forEach(function (m) {
      var g = guardado[m.id];
      // meses fechados mudam pouco: guarda por 12 horas
      if (m.n < nLim && g && Date.now() - g.t < 12 * 3600e3) { novo[m.id] = g; res[m.id] = abrirMes(g.v); return; }
      res[m.id] = {}; fila.push({ id: m.id, m: m.id, rot: '', nivel: 0, mes: m });
    });
    await emParalelo(fila, 4, async function (f) {
      var j = await porId(f.id, SEL2);
      function nota(arqs, rot, url) {
        var G = [], P = [];
        arqs.forEach(function (x) { var n = lerNome(x.Name); if (n.tipo === 'PD') P.push(n); else if (n.tipo === 'G') G.push(n); });
        P.forEach(function (p) { var k = chavePD(p), v = res[f.m]; (v[k] = v[k] || []).push({ onde: rot, guia: daParcela(p, G).achou.length > 0, url: url }); });
      }
      var r0 = f.rot || f.mes.nome; nota(j.Files, r0, f.url || f.mes.url);
      j.Folders.forEach(function (s) {
        var r = (f.rot ? f.rot + ' / ' : lerDia(s.Name, f.mes) ? '' : f.mes.nome + ' / ') + s.Name + (f.rot || !lerDia(s.Name, f.mes) ? '' : ' ' + f.mes.a);
        nota(s.Files || [], r, s.ServerRelativeUrl);
        if (f.nivel < 3) (s.Folders || []).forEach(function (n) { fila.push({ id: n.UniqueId, m: f.m, mes: f.mes, rot: r + ' / ' + n.Name, url: n.ServerRelativeUrl, nivel: f.nivel + 2 }); });
      });
      info('Vendo o que já foi enviado em outras datas… ' + (++lidas) + ' lidas, ' + fila.length + ' na fila');
    });
    meses.forEach(function (m) { if (m.n < nLim && !novo[m.id]) novo[m.id] = { t: Date.now(), v: fecharMes(res[m.id]) }; });
    gravarLS('meses3', novo);
    var e = {}; Object.keys(res).forEach(function (m) { Object.keys(res[m]).forEach(function (k) { e[k] = (e[k] || []).concat(res[m][k]); }); });
    enviadas = e;
  }

  // ---------- aba 1: busca das PDs ----------
  var linhas = [], ocupado = false, avisoFalhas = '', estranhos = [];
  function pastaAberta() { var u = new URLSearchParams(location.search); return (u.get('id') || u.get('RootFolder') || '').replace(/\/+$/, '').replace(/\/\d{4}$/, ''); }
  async function buscar(pasta) {
    if (ocupado) return;
    var anoMin = new Date().getFullYear() - 1, casos = [], falhas = 0, lidas = 0, pronto = false;
    if (!pasta) { var s = $('sec').value; gravarLS('sec', s); pasta = BASE + (s ? '/' + s : ''); }
    travar(true); linhas = []; avisoFalhas = ''; estranhos = []; desenhar();
    try {
      var fila = [{ p: pasta }];
      await emParalelo(fila, 6, async function (f) {
        var c; try { c = f.id ? await porId(f.id, SEL2) : await porCaminho(f.p, SEL2); } catch (e) { if (f.p === pasta) throw e; falhas++; return; }
        lidas++; var caso = f.caso || null;
        function poe(arqs, solto) {
          arqs.forEach(function (x) {
            var n = arq(x); if (solto && n.tipo === 'PD' && +n.pd.slice(0, 4) < anoMin) return;
            if (!caso) casos.push(caso = { arqs: [], caminho: f.p }); caso.arqs.push(n);
          });
        }
        // arquivo fora da pasta do ano tambem conta
        poe(c.Files, !f.caso);
        c.Folders.forEach(function (d) {
          if (/devolu|anulad|cancelad/i.test(d.Name)) return;
          if (f.caso) { fila.push({ id: d.UniqueId, p: d.ServerRelativeUrl, caso: f.caso }); return; }
          if (!/^\s*\d{4}\s*$/.test(d.Name)) { fila.push({ id: d.UniqueId, p: d.ServerRelativeUrl }); return; }
          if (+d.Name < anoMin) return;
          poe(d.Files || [], false);
          if (!caso) casos.push(caso = { arqs: [], caminho: f.p });
          (d.Folders || []).forEach(function (s) { if (!/devolu|anulad|cancelad/i.test(s.Name)) fila.push({ id: s.UniqueId, p: s.ServerRelativeUrl, caso: caso }); });
        });
        info('Lendo as pastas dos processos… ' + lidas + ' lidas, ' + fila.length + ' na fila');
      });
      await carregarMeses(); await lerEnviadas();
      casos.forEach(montar);
      var n = {}; linhas.forEach(function (l) { var k = chavePD(l.pd); n[k] = (n[k] || 0) + 1; }); linhas.forEach(function (l) { var k = n[chavePD(l.pd)]; l.dup = k > 1 ? k : 0; });
      var uso = {}; linhas.forEach(function (l) { if (l.guia) (uso[l.guia.id] = uso[l.guia.id] || []).push(l); });
      Object.keys(uso).forEach(function (id) { if (uso[id].length > 1) uso[id].forEach(function (l) { l.avisos.push('a mesma Guia está ligada a ' + uso[id].length + ' PDs'); }); });
      linhas.sort(function (x, y) { return x.sec.localeCompare(y.sec) || x.pessoa.localeCompare(y.pessoa) || (x.pd.comp.slice(3) + x.pd.comp).localeCompare(y.pd.comp.slice(3) + y.pd.comp); });
      if (falhas) avisoFalhas = plural(falhas, 'pasta não respondeu e ficou', 'pastas não responderam e ficaram') + ' de fora. Busque de novo.';
      filtrosBusca(); avaliarTodas(); desenhar();
      await lerPares(linhas.filter(function (l) { return (l.guia || l.guias) && !(l.ja && l.ja.length); }).concat(faltaMetade()));
      pronto = true;
      if (!casos.length) avisoFalhas = 'Não achei pastas de ' + anoMin + ' ou ' + (anoMin + 1) + ' aqui. Abra a pasta de um processo ou de uma secretaria, dentro de "Por Processo Judicial".';
    } catch (e) { avisoFalhas = 'A busca parou: ' + e.message + '. Busque de novo.'; if (!pronto) linhas = []; }
    travar(false); avaliarTodas(); desenhar();
  }
  // PDs a pagar = sem Comprovante na pasta do processo
  function montar(c) {
    var G = c.arqs.filter(function (x) { return x.tipo === 'G'; }), C = c.arqs.filter(function (x) { return x.tipo === 'C'; }), P = c.arqs.filter(function (x) { return x.tipo === 'PD'; });
    c.arqs.forEach(function (x) { if (x.estranho) estranhos.push(x); });
    var sec = (c.caminho.indexOf(BASE + '/') === 0 ? c.caminho.slice(BASE.length + 1) : c.caminho.split('/').pop()).split('/')[0], caso = c.caminho.split('/').pop();
    c.arqs.forEach(function (p) {
      if (p.tipo !== 'PD') return;
      var pg = daParcela(p, semDono(p, P, C)); if (pg.achou.length && !pg.fraco) return;
      var g = daParcela(p, semDono(p, P, G)), l = { k: p.id, pd: p, guia: null, guias: null, sec: sec, pessoa: pessoaDe(p.nome), proc: (RE_PROC.exec(p.nome) || RE_PROC.exec(caso) || [])[0] || '', nomes: [p.nome, caso], pasta: p.url.replace(/\/[^\/]+$/, ''), avisos: [], conta: '', manual: false, sel: false, st: '', stc: '' };
      if (pg.fraco) l.avisos.push('há um Comprovante deste mês sem valor no nome: veja se já foi paga');
      if (g.certo) l.guia = g.achou[0];
      else if (g.achou.length) { l.guias = g.achou; l.motivoG = 'há ' + g.achou.length + ' Guias'; }
      else if (g.outroValor) { l.guias = g.outroValor; l.motivoG = 'a Guia do mês tem outro valor no nome'; }
      l.ja = enviadas[chavePD(p)] || [];
      linhas.push(l);
    });
  }
  // abre a PD e a Guia (guarda o que leu; se o arquivo mudar no SharePoint, le de novo)
  var lidos = lerLS('lidos2', {});
  async function lerArquivo(x, tipo, oque) {
    var k = x.id + '|' + x.mod, v = lidos[k];
    if (!v) {
      try {
        var u8 = await baixar(x.id, oque); v = tipo === 'PD' ? await lerPD(u8) : await lerGuia(u8);
        if (tipo === 'PD' && v.modo === 'imagem') x.recorte = await recorte(u8); else lidos[k] = v;
      } catch (e) { v = { falha: e.message }; }
    }
    return v;
  }
  function guardarLidos() { var k = Object.keys(lidos); if (k.length > 6000) k.slice(0, k.length - 5000).forEach(function (x) { delete lidos[x]; }); gravarLS('lidos2', lidos); }
  async function lerPares(ls) {
    var n = 0, tot = ls.length;
    await emParalelo(ls.slice(), 4, async function (l) {
      if (!l.rp) { l.rp = await lerArquivo(l.pd, 'PD', 'a PD'); if (!l.manual) l.conta = l.rp.conta || ''; }
      if (l.guia && !l.rg) l.rg = await lerArquivo(l.guia, 'G', 'a Guia');
      n++; info('Abrindo as PDs e as Guias… ' + n + ' de ' + tot); progresso(n / tot);
      if (n % 20 === 0) { avaliarTodas(); desenhar(); }
    });
    guardarLidos(); progresso(0);
  }
  // dia em que a Guia sera paga: nunca antes de hoje
  function dataPag() { return dia && dia.iso > hoje() ? dia.iso : hoje(); }
  function avaliarLinha(l) {
    var d = destinoDe(l);
    l.completa = !!(d && d.url && l.ja && l.ja.length === 1 && !l.ja[0].guia && l.ja[0].url === d.url);
    l.av = avaliar(l, dataPag()); l.dest = d;
  }
  function avaliarTodas() { linhas.forEach(avaliarLinha); }
  function sit(l) {
    if (l.stc === 'ok') return 'ok';
    if (l.ja && l.ja.length && !l.completa && !l.reenviar) return 'ja';
    if (!l.guia && !l.guias) return 'semguia';
    if (!l.rp || (l.guia && !l.rg)) return 'lendo';
    if (l.av.bloq.length) return 'problema';
    if (l.stc === 'er') return 'erro';
    return l.av.avisos.length ? 'conferir' : 'pronta';
  }
  function podeEnviar(l) { var s = sit(l); return (s === 'pronta' || s === 'conferir' || s === 'erro') && !!(l.dest && l.dest.url); }

  // ---------- aba 2: PDs na pasta de outra conta ----------
  var trocas = [], resumoTroca = '', arvoresTroca = {};
  async function procurarErradas(ds) {
    if (ocupado || !ds.length) return;
    travar(true); trocas = []; estranhos = []; resumoTroca = ''; arvoresTroca = {}; desenhar();
    try {
      for (var i = 0; i < ds.length; i++) {
        info('Lendo a pasta ' + ds[i].nome + '…');
        var t = await lerArvore(ds[i]); arvoresTroca[t.url] = t;
        [{ nome: '(solta na data)', url: t.url, arqs: t.arqs, solta: true }].concat(todasPastas(t)).forEach(function (p) {
          var folha = p.folha || p.nome;
          if (!p.solta && !pastaNumerica(folha)) return; // JULIANE, cheque, CC: separacao feita por pessoa, nao julga
          var P = p.arqs.filter(function (x) { return x.tipo === 'PD'; }), G = p.arqs.filter(function (x) { return x.tipo === 'G'; });
          p.arqs.forEach(function (x) { if (x.estranho) estranhos.push(x); });
          P.forEach(function (x) {
            if (x.estranho) return; var g = daParcela(x, semDono(x, P, G)), o = { k: x.id, pd: x, guia: g.certo ? g.achou[0] : null, muitas: g.achou.length > 1, arv: t.url, data: ds[i], solta: !!p.solta, folha: folha, de: p.solta ? ds[i].nome : p.nome, deUrl: p.url, sec: p.mae || '', pessoa: pessoaDe(x.nome), proc: (RE_PROC.exec(x.nome) || [])[0] || '', conta: '', sel: false, st: '', stc: '' };
            if (o.guia) o.dividida = P.filter(function (y) { return y !== x && daParcela(y, G).achou.indexOf(o.guia) >= 0; }).length > 0;
            trocas.push(o);
          });
        });
      }
      var n = 0, tot = trocas.length;
      await emParalelo(trocas.slice(), 4, async function (o) {
        o.rp = await lerArquivo(o.pd, 'PD', 'a PD'); o.conta = o.rp.conta || '';
        n++; info('Abrindo as PDs e lendo o domicílio… ' + n + ' de ' + tot); progresso(n / tot);
        if (n % 25 === 0) desenhar();
      });
      guardarLidos();
      resumoTroca = ds.length === 1 ? ds[0].nome : NM[mes.m - 1] + ' inteiro';
    } catch (e) { resumoTroca = ''; trocas = []; avisoFalhas = 'A procura parou: ' + e.message + '. Procure de novo.'; }
    progresso(0); travar(false); desenhar();
  }
  function destTroca(o) { var t = arvoresTroca[o.arv]; return o.conta && t ? pastaCerta(t, o.conta, o.sec, !!o.sec) : null; }
  // errada, ilegivel, solta, certa, ok
  function sitT(o) {
    if (o.stc === 'ok') return 'ok';
    if (!o.rp) return 'lendo';
    if (!o.conta) return 'ilegivel';
    if (o.solta) return 'solta';
    return pastaDaConta(o.folha, o.conta) ? 'certa' : 'errada';
  }
  function podeTrocar(o) { var s = sitT(o); if (s !== 'errada' && s !== 'solta') return false; var d = destTroca(o); return !!(d && d.url); }

  // ---------- tela ----------
  var css = ':host{all:initial}*{box-sizing:border-box;margin:0}[hidden]{display:none!important}' +
    '#fundo{position:fixed;inset:0;z-index:2147483000;background:rgba(18,38,44,.5);display:flex;align-items:center;justify-content:center;font:14px/1.4 "Segoe UI",system-ui,Arial,sans-serif;color:#1c2f36}' +
    '#janela{position:relative;width:1360px;max-width:97vw;height:94vh;background:#fff;border-radius:6px;display:flex;flex-direction:column;overflow:hidden;box-shadow:0 18px 60px rgba(10,30,36,.45)}' +
    'button,select,input{font:inherit;color:inherit}button{cursor:pointer}button:disabled{cursor:default}:focus-visible{outline:3px solid #e0a526;outline-offset:1px}' +
    'header{background:#0f4450;color:#fff;display:flex;align-items:stretch;gap:28px;padding:0 10px 0 20px;min-height:50px}h1{font-size:17px;font-weight:600;align-self:center}nav{display:flex;flex:1}' +
    '.aba{background:none;border:0;border-bottom:4px solid transparent;border-top:4px solid transparent;color:#c5dade;padding:0 16px}.aba:hover{color:#fff}.aba[aria-current=page]{color:#fff;border-bottom-color:#f0b93a;font-weight:600}' +
    '.jan{align-self:center;display:flex;gap:4px}.jan button{width:34px;height:32px;background:none;border:0;color:#fff;font-size:19px;border-radius:4px}.jan button:hover{background:rgba(255,255,255,.16)}' +
    '#meio{flex:1;display:flex;min-height:0}#lado{width:268px;flex:none;background:#e4eef0;padding:14px 16px;overflow:auto}main{flex:1;min-width:0;display:flex;flex-direction:column}' +
    '.ano{display:flex;align-items:center;justify-content:space-between;margin-bottom:8px}.ano strong{font-size:17px}.ano button{width:32px;height:30px;border:0;background:none;font-size:22px;line-height:1;border-radius:4px}.ano button:hover:not(:disabled){background:#cfe0e3}.ano button:disabled{opacity:.25}' +
    '.meses{display:grid;grid-template-columns:repeat(4,1fr);gap:4px}.meses button{border:0;background:none;padding:6px 0;border-radius:4px}.meses button:hover:not(:disabled):not(.on){background:#cfe0e3}.meses button:disabled{color:#93a7ac}.meses .on{background:#0f4450;color:#fff;font-weight:600}' +
    '#lado h2{font-size:14px;font-weight:600;margin:16px 0 8px}' +
    // folhinha: cada data e uma folha de calendario
    '.dias{display:grid;grid-template-columns:repeat(4,1fr);gap:7px}.dias button{border:1px solid #b4c9cd;border-top:6px solid #0f4450;background:#fff;border-radius:3px;padding:3px 0 5px;display:flex;flex-direction:column;align-items:center;line-height:1.15;min-width:0}.dias b{font-size:21px;font-weight:600;font-variant-numeric:tabular-nums}.dias span{font-size:12px;color:#4b646b}.dias em{font-size:10px;font-style:normal;max-width:100%;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}' +
    '.dias button:hover{border-color:#0f4450}.dias .passou{border-top-color:#a9bcc0;background:#f1f5f6;color:#6b8087}.dias .on{background:#f0b93a;border-color:#b98512;border-top-color:#b98512;color:#1c2f36}.dias .on span{color:#3c3210}' +
    '.nota{font-size:12px;color:#4b646b;margin-top:8px}.nova{display:flex;flex-direction:column;gap:6px;margin-top:10px}.nova input{width:100%;padding:5px 7px;border:1px solid #9fb6bb;border-radius:4px;background:#fff}' +
    '.alvo{margin-top:16px;padding-top:12px;border-top:1px solid #b4c9cd;display:flex;flex-direction:column;gap:2px}.alvo strong{font-size:16px;line-height:1.25}.alvo em{font-style:normal;color:#9c2b24;font-weight:600}.alvo a{font-size:12px}' +
    '.campo{display:flex;flex-direction:column;font-size:12px;color:#4b646b;gap:3px;margin-top:12px}.campo select{font-size:14px;color:#1c2f36}select,input[type=search]{padding:6px 8px;border:1px solid #9fb6bb;border-radius:4px;background:#fff;max-width:100%}' +
    '#barra{padding:14px 18px 10px;display:flex;flex-direction:column;gap:10px;border-bottom:1px solid #d3e0e3}.linha{display:flex;flex-wrap:wrap;gap:8px;align-items:flex-end}.linha .campo{margin:0}.linha input[type=search]{flex:1;min-width:160px;max-width:300px}' +
    '.pri{background:#0f4450;color:#fff;border:1px solid #0f4450;border-radius:4px;padding:7px 18px;font-weight:600}.pri:hover:not(:disabled){background:#17606f}.pri:disabled{background:#a9bcc0;border-color:#a9bcc0}.sec{background:#fff;border:1px solid #0f4450;color:#0f4450;border-radius:4px;padding:6px 14px}.sec:hover:not(:disabled){background:#e4eef0}.sec:disabled{opacity:.5}.txt{background:none;border:0;color:#0c5d70;text-decoration:underline;padding:7px 0;text-align:left}' +
    '.sits{display:flex;flex-wrap:wrap;gap:2px 18px}.sit{background:none;border:0;border-bottom:3px solid transparent;padding:3px 0;color:#4b646b}.sit b{font-variant-numeric:tabular-nums;color:#1c2f36}.sit[aria-pressed=true]{border-color:#0f4450;color:#1c2f36;font-weight:600}.sit.pronta b,.sit.ok b,.sit.certa b{color:#1c6b3c}.sit.conferir b,.sit.ilegivel b{color:#8a5a00}.sit.problema b,.sit.semguia b,.sit.erro b,.sit.errada b{color:#a52a22}' +
    '.contas{display:flex;flex-wrap:wrap;gap:8px}.contas button{background:#fff;border:1px solid #c3d4d7;border-radius:4px;padding:5px 10px;text-align:left;display:flex;flex-direction:column}.contas button:hover{border-color:#0f4450}.contas button[aria-pressed=true]{border-color:#0f4450;box-shadow:inset 0 0 0 1px #0f4450}.contas small{color:#4b646b;font-size:12px}' +
    // cor do banco, para bater o olho
    '.conta{white-space:nowrap;border-left:5px solid #7b8d92;padding-left:7px}.conta b{font-variant-numeric:tabular-nums}.b237{border-color:#b5123e}.b104{border-color:#1a66b3}.b001{border-color:#e2b100}' +
    '.alerta{background:#fdf1d0;border-left:5px solid #e0a526;padding:8px 12px;font-size:14px}.alerta .sec{margin:2px 0 2px 4px;padding:3px 10px}' +
    '#corpo{flex:1;overflow:auto}.vazio{max-width:560px;padding:44px 24px;color:#4b646b}.vazio p:first-child{font-size:18px;color:#1c2f36;margin-bottom:8px}' +
    'table{width:100%;border-collapse:collapse;font-size:13.5px}th{position:sticky;top:0;background:#fff;box-shadow:0 1px 0 #d3e0e3;text-align:left;padding:8px;font-weight:600;font-size:12.5px;color:#4b646b;z-index:1}td{padding:8px;border-bottom:1px solid #e3ecee;vertical-align:top}th:first-child,td:first-child{padding-left:18px}.n{text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap}tbody tr:hover{background:#f5f9fa}small{font-size:12px;color:#4b646b}td p{margin:0 0 2px}input[type=checkbox]{width:16px;height:16px;accent-color:#0f4450;vertical-align:-3px}' +
    '.pasta{background:#e4eef0;border-radius:3px;padding:1px 8px;white-space:nowrap}.bom{color:#1c6b3c}.med{color:#8a5a00}.rui{color:#a52a22}a{color:#0c5d70}.lk a{margin-right:8px}.rec{display:block;width:210px;border:1px solid #9fb6bb;margin-bottom:4px}td select{font-size:13px;padding:4px 6px;max-width:260px}' +
    '#fio{height:4px;background:#e4eef0}#fio i{display:block;height:100%;width:0;background:#f0b93a;transition:width .2s}footer{display:flex;align-items:center;gap:10px;padding:11px 18px}#frase{flex:1;font-size:15px}.ocupado main,.ocupado #lado{cursor:progress}' +
    '#revisao{position:absolute;inset:50px 0 0;background:#fff;z-index:5;display:flex;flex-direction:column}.rolo{flex:1;overflow:auto;padding:26px 32px}#revisao h2{font-size:25px;font-weight:600;line-height:1.2}.cam{color:#4b646b;margin:6px 0 18px;max-width:80ch}.grupo{margin:0 0 22px}.grupo h3{display:flex;flex-wrap:wrap;align-items:center;gap:12px;font-size:16px;font-weight:600;border-bottom:2px solid #0f4450;padding-bottom:6px}.grupo.ruim h3{border-color:#a52a22;color:#a52a22}.grupo h3 small{font-weight:400;font-size:14px}' +
    '.grupo ul{list-style:none;padding:0}.grupo li{padding:7px 0;border-bottom:1px solid #e3ecee;display:grid;grid-template-columns:minmax(0,1fr) 300px;gap:0 18px}.grupo li>p,.grupo li>label,.grupo li>.lk{grid-column:1}.grupo li .dom{grid-column:2;grid-row:1/span 4;font-variant-numeric:tabular-nums}.ok1{display:inline-block;font-weight:600;cursor:pointer}.alerta.ok1{display:block;margin-bottom:18px}.acoes{display:flex;justify-content:flex-end;gap:10px;padding:13px 32px;background:#e4eef0}' +
    '#fundo.min{background:none;pointer-events:none;align-items:flex-end;justify-content:flex-end}#fundo.min #janela{pointer-events:auto;width:440px;height:auto;margin:16px}#fundo.min #meio,#fundo.min nav,#fundo.min footer button,#fundo.min #revisao{display:none}#fundo.min h1{flex:1}' +
    '@media(max-width:900px){#meio{flex-direction:column;overflow:auto}#lado{width:100%}main{flex:none}.grupo li{grid-template-columns:1fr}.grupo li .dom{grid-column:1;grid-row:auto}h1{display:none}}@media(prefers-reduced-motion:reduce){*{transition:none!important}}';
  var host = document.createElement('div'); host.id = 'pdg_host'; raizTela = host.attachShadow({ mode: 'open' });
  ['keydown', 'keyup', 'keypress'].forEach(function (e) { host.addEventListener(e, function (ev) { ev.stopPropagation(); }); }); // atalhos do SharePoint
  raizTela.innerHTML = '<style>' + css + '</style><div id="fundo"><div id="janela" role="dialog" aria-label="PD e Guia por conta">' +
    '<header><h1>PD e Guia por conta</h1><nav><button class="aba" data-aba="enviar">Enviar PDs</button><button class="aba" data-aba="trocas">Achar PDs na pasta errada</button></nav><span class="jan"><button id="min" title="Minimizar" aria-label="Minimizar">–</button><button id="fechar" title="Fechar. Os dados continuam." aria-label="Fechar">×</button></span></header>' +
    '<div id="meio"><aside id="lado"></aside><main><div id="barra"></div><div id="corpo"></div></main></div>' +
    '<div id="fio"><i></i></div><footer><div id="frase"></div><button id="copiar" class="sec" hidden>Copiar resumo</button><button id="agir" class="pri" disabled></button></footer>' +
    '<section id="revisao" hidden></section></div></div>';
  document.body.appendChild(host);
  var aba = 'enviar', secs = [], fConta = '', fSit = 'pronta', fComp = '', fSec = '', fTxt = '', fT = 'errada', mostrarNova = false, msg = '';
  function info(t) { msg = t; if (ocupado || !dia) $('frase').textContent = t; }
  function progresso(v) { $('fio').firstChild.style.width = Math.round(v * 100) + '%'; }
  function travar(v) { ocupado = v; $('janela').classList.toggle('ocupado', v); }
  function ctl(c) {
    var k = CONTAS[c]; if (!c) return '';
    return '<span class="conta ' + (k ? 'b' + k.b : '') + '"><b>' + esc(k && k.r ? k.r : c) + '</b> ' + esc(k ? k.n : 'conta nova') + '</span>';
  }
  function filtrosBusca() { fConta = fComp = fSec = fTxt = ''; fSit = 'pronta'; }
  function desenhar() { desenharLado(); if (aba === 'enviar') { barraEnviar(); corpoEnviar(); } else { barraTrocas(); corpoTrocas(); } rodape(); todos('.aba', function (b) { b.setAttribute('aria-current', b.dataset.aba === aba ? 'page' : 'false'); }); }
  function desenharLado() {
    var h = '<div class="ano"><button data-ano="-1" aria-label="Ano anterior"' + (anos[ano - 1] ? '' : ' disabled') + '>‹</button><strong>' + (ano || '') + '</strong><button data-ano="1" aria-label="Próximo ano"' + (ano <= new Date().getFullYear() ? '' : ' disabled') + '>›</button></div><div class="meses">';
    for (var m = 1; m <= 12; m++) { var x = acharMes(ano, m); h += '<button data-mes="' + m + '" class="' + (mes && x && x.n === mes.n ? 'on' : '') + '"' + (x ? '' : ' disabled title="Este mês ainda não tem pasta. Use Criar data."') + '>' + NM[m - 1].slice(0, 3) + '</button>'; }
    h += '</div>';
    if (mes) {
      h += '<h2>Data em ' + NM[mes.m - 1] + '</h2><div class="dias">' + dias.map(function (d, i) {
        var w = new Date(d.iso + 'T12:00');
        return '<button data-dia="' + i + '" class="' + (dia === d ? 'on ' : '') + (d.iso < hoje() ? 'passou' : '') + '" title="' + esc(porExtenso(d.iso) + (d.resto ? ' – ' + d.resto : '')) + '"><b>' + dois(w.getDate()) + '</b><span>' + (d.iso === hoje() ? 'hoje' : DS[w.getDay()].slice(0, 3)) + '</span>' + (d.resto ? '<em>' + esc(d.resto) + '</em>' : '') + '</button>';
      }).join('') + '</div>' + (dias.length ? '' : '<p class="nota">Nenhuma data neste mês.</p>');
      if (foraDoPadrao.length) h += '<p class="nota">Pastas que não são data deste mês e não recebem envio: ' + esc(foraDoPadrao.join(', ')) + '.</p>';
    }
    h += mostrarNova ? '<div class="nova"><label>Nova data <input type="date" id="novaData" min="' + hoje() + '"></label><button class="sec" id="criarData">Criar data</button></div>' : '<button class="txt" id="abrirNova">Criar data</button>';
    if (dia) {
      h += '<div class="alvo' + (dia.iso < hoje() ? ' passou' : '') + '"><span>' + (aba === 'enviar' ? 'Vai para' : 'Data escolhida') + '</span><strong>' + esc(porExtenso(dia.iso)) + '</strong>' + (dia.iso < hoje() ? '<em>Esta data já passou.</em>' : '') + a(dia.url, 'RP / ' + dia.url.slice(DEST.length + 1).split('/').join(' / '), true) + '</div>';
      if (aba === 'enviar' && arvore) {
        var esp = todasPastas(arvore).filter(function (p) { var pai = arvore.pastas.filter(function (x) { return x.url === p.url; })[0]; return !pastaNumerica(p.folha || p.nome) && !(pai && pai.sub.some(function (s) { return pastaNumerica(s.nome); })); });
        if (esp.length) h += '<label class="campo">Pasta<select id="especial"><option value="">A da conta de cada PD</option>' + esp.map(function (p) { return '<option value="' + esc(p.url) + '"' + (especial === p.url ? ' selected' : '') + '>Todas em ' + esc(p.nome) + '</option>'; }).join('') + '</select></label>';
      }
    }
    $('lado').innerHTML = h;
    todos('[data-ano]', function (b) { b.onclick = function () { if (ocupado) return; ano += +b.dataset.ano; mes = null; dia = null; arvore = null; especial = ''; avaliarTodas(); desenhar(); }; });
    todos('[data-mes]', function (b) { b.onclick = function () { if (ocupado) return; especial = ''; tentar(escolherMes(acharMes(ano, +b.dataset.mes))); }; });
    todos('[data-dia]', function (b) { b.onclick = function () { if (!ocupado) tentar(escolherDia(dias[+b.dataset.dia])); }; });
    if ($('abrirNova')) $('abrirNova').onclick = function () { mostrarNova = true; desenhar(); $('novaData').focus(); };
    if ($('criarData')) $('criarData').onclick = function () { tentar(criarData($('novaData').value)); };
    if ($('especial')) $('especial').onchange = function () { especial = this.value; avaliarTodas(); desenhar(); };
  }
  function tentar(p) { p.catch(function (e) { alert(e.message); desenhar(); }); }
  // cria ano / mes / data que faltarem, depois de confirmar
  async function criarData(i) {
    if (ocupado) return;
    if (!/^20\d\d-\d\d-\d\d$/.test(i)) { alert('Escolha a data.'); return; }
    var d = new Date(i + 'T12:00'), an = d.getFullYear(), m = d.getMonth() + 1;
    if (i < hoje()) { alert('Essa data já passou.'); return; }
    if (an > new Date().getFullYear() + 1) { alert('Confira o ano da data.'); return; }
    await carregarMeses(); var M = acharMes(an, m);
    if (M) { await escolherMes(M, i); if (dia) { mostrarNova = false; desenhar(); info('Essa data já existia e foi escolhida.'); return; } }
    if (!confirm('Criar a data "' + dois(d.getDate()) + ' ' + dois(m) + '" em ' + NM[m - 1] + ' de ' + an + '?\n\n' + porExtenso(i) + (d.getDay() % 6 ? '' : '\n\nAtenção: é fim de semana.'))) return;
    if (!anos[an]) { await novaPasta(DEST, String(an)); anos[an] = DEST + '/' + an; }
    var nm = dois(m) + ' ' + an, um = M ? M.url : anos[an] + '/' + nm;
    if (!M) await novaPasta(anos[an], nm);
    await novaPasta(um, dois(d.getDate()) + ' ' + dois(m));
    await carregarMeses(); mostrarNova = false; await escolherMes(acharMes(an, m), i);
  }

  // ---- aba 1
  var SITS = [['pronta', 'Prontas'], ['conferir', 'Conferir'], ['problema', 'Com problema'], ['semguia', 'Sem Guia'], ['ja', 'Já enviadas'], ['lendo', 'Lendo'], ['ok', 'Enviadas agora'], ['erro', 'Não gravadas']];
  function opcoes(rot, f, atual, ord) {
    var c = {}; linhas.forEach(function (l) { var v = f(l); c[v] = (c[v] || 0) + 1; });
    return '<option value="">' + rot + '</option>' + Object.keys(c).sort(ord).map(function (v) { return '<option value="' + esc(v) + '"' + (v === atual ? ' selected' : '') + '>' + esc(v || 'sem mês') + ' (' + c[v] + ')</option>'; }).join('');
  }
  function base() { var t = semAcento(fTxt.trim()); return linhas.filter(function (l) { return (!fComp || l.pd.comp === fComp) && (!fSec || l.sec === fSec) && (!t || semAcento(l.pd.nome).indexOf(t) >= 0); }); }
  function visiveis() { return base().filter(function (l) { return (!fConta || l.conta === fConta) && (!fSit || sit(l) === fSit || l.fica === fSit); }); }
  function marcadas() { return linhas.filter(function (l) { return l.sel && podeEnviar(l); }); }
  function barraEnviar() {
    var u = $('sec') ? $('sec').value : lerLS('sec', 'RP PENSÃO'), foco = raizTela.activeElement && raizTela.activeElement.id === 'txt';
    var h = '<div class="linha"><label class="campo">Secretaria<select id="sec"><option value="">Todas (leva alguns minutos)</option>' + secs.map(function (s) { return '<option' + (s === u ? ' selected' : '') + '>' + esc(s) + '</option>'; }).join('') + '</select></label><button class="' + (linhas.length ? 'sec' : 'pri') + '" id="buscar">Buscar PDs</button><button class="txt" id="aqui">Buscar só na pasta aberta no SharePoint</button></div>';
    if (linhas.length) {
      var cs = {}, ct = {}; base().forEach(function (l) { var s = sit(l); cs[s] = (cs[s] || 0) + 1; if ((!fSit || s === fSit) && l.conta) { var o = ct[l.conta] = ct[l.conta] || { n: 0, v: 0 }; o.n++; o.v += centavos(l.pd.valor); } });
      h += '<div class="sits">' + SITS.filter(function (s) { return cs[s[0]] || s[0] === 'pronta'; }).map(function (s) { return '<button class="sit ' + s[0] + '" data-sit="' + s[0] + '" aria-pressed="' + (fSit === s[0]) + '">' + s[1] + ' <b>' + (cs[s[0]] || 0) + '</b></button>'; }).join('') + '<button class="sit" data-sit="" aria-pressed="' + !fSit + '">Todas <b>' + base().length + '</b></button></div>';
      h += '<div class="linha"><select id="comp" aria-label="Mês da PD">' + opcoes('Mês da PD: todos', function (l) { return l.pd.comp; }, fComp, function (x, y) { return (y.slice(3) + y).localeCompare(x.slice(3) + x); }) + '</select><select id="fsec" aria-label="Secretaria">' + opcoes('Secretaria: todas', function (l) { return l.sec; }, fSec) + '</select><input type="search" id="txt" placeholder="Nome, processo ou PD" value="' + esc(fTxt) + '"></div>';
      var ks = Object.keys(ct).sort(); if (ks.length) h += '<div class="contas">' + ks.map(function (c) { return '<button data-conta="' + esc(c) + '" aria-pressed="' + (fConta === c) + '">' + ctl(c) + '<small>' + plural(ct[c].n, 'PD', 'PDs') + ', R$ ' + reais(ct[c].v) + '</small></button>'; }).join('') + '</div>';
      h += htmlFalta(linhas.filter(function (l) { var s = sit(l); return s === 'pronta' || s === 'conferir'; }), function (l) { return l.dest; }, dia);
    }
    h += htmlEstranhos(); if (avisoFalhas) h += '<p class="alerta">' + esc(avisoFalhas) + '</p>';
    $('barra').innerHTML = h;
    $('buscar').onclick = function () { buscar(); };
    $('aqui').onclick = function () { var p = pastaAberta(); if (p.indexOf(BASE + '/') !== 0) { alert('Abra no SharePoint a pasta de um processo ou de uma secretaria, dentro de "Por Processo Judicial", e clique de novo.'); return; } buscar(p); };
    todos('[data-sit]', function (b) { b.onclick = function () { soltar(); fSit = b.dataset.sit; fConta = ''; desenhar(); }; });
    todos('[data-conta]', function (b) { b.onclick = function () { soltar(); fConta = fConta === b.dataset.conta ? '' : b.dataset.conta; desenhar(); }; });
    if ($('comp')) { $('comp').onchange = function () { fComp = this.value; desenhar(); }; $('fsec').onchange = function () { fSec = this.value; desenhar(); }; $('txt').oninput = function () { fTxt = this.value; desenhar(); }; if (foco) { var t = $('txt'); t.focus(); t.setSelectionRange(t.value.length, t.value.length); } }
    ligarFalta(function () { return escolherDia(dia); });
  }
  // arquivo que parece PD mas tem o numero ilegivel no nome: avisa em vez de esconder
  function htmlEstranhos() { return !estranhos.length ? '' : '<div class="alerta">Não entendi o número da PD no nome de ' + plural(estranhos.length, 'arquivo', 'arquivos') + '. Corrija o nome e busque de novo: ' + estranhos.slice(0, 5).map(function (x) { return a(x.url, '…' + x.nome.slice(-45)); }).join(', ') + (estranhos.length > 5 ? ' e mais ' + (estranhos.length - 5) : '') + '</div>'; }
  function soltar() { linhas.forEach(function (l) { l.fica = ''; }); }
  // pastas de conta que faltam na data: so cria se a pessoa clicar
  var faltas = {};
  function htmlFalta(ls, f, d) {
    faltas = {}; if (ocupado || !d) return '';
    ls.forEach(function (l) { var x = f(l); if (x && x.falta) { var k = x.criarEm + '|' + x.novo; (faltas[k] = faltas[k] || { d: x, n: 0 }).n++; } });
    var ks = Object.keys(faltas); if (!ks.length) return '';
    return '<div class="alerta">Falta a pasta da conta: ' + ks.map(function (k) { var x = faltas[k].d; return '<button class="sec" data-falta="' + esc(k) + '">Criar ' + esc(x.criarEm.split('/').slice(aba === 'trocas' || x.falta.indexOf('/') > 0 ? -2 : -1).join(' / ') + ' / ' + x.novo) + ' (' + plural(faltas[k].n, 'PD', 'PDs') + ')</button>'; }).join(' ') + '</div>';
  }
  function ligarFalta(depois) {
    todos('[data-falta]', function (b) { b.onclick = async function () { var x = faltas[b.dataset.falta].d; if (ocupado || !confirm('Criar a pasta "' + x.novo + '" em ' + x.criarEm.slice(DEST.length + 1).split('/').join(' / ') + '?')) return; b.disabled = true; try { await novaPasta(x.criarEm, x.novo); await depois(x); } catch (e) { alert(e.message); desenhar(); } }; });
  }
  function selConta(l) {
    if (!l.rp) return '<small>lendo…</small>';
    // conta lida na PD nao se troca a mao: e ela que manda
    if (!l.manual && l.rp.conta) return ctl(l.conta);
    if (l.rp.falha) return '—';
    return (l.pd.recorte ? '<img class="rec" alt="Domicílio bancário de origem na PD escaneada" src="' + l.pd.recorte + '">' : '') + '<select class="c" aria-label="Conta de origem"><option value="">Escolha a conta</option>' + Object.keys(CONTAS).map(function (c) { return '<option value="' + c + '"' + (l.conta === c ? ' selected' : '') + '>' + c + ' ' + CONTAS[c].n + '</option>'; }).join('') + '</select>';
  }
  function corpoEnviar() {
    var C = $('corpo'), rol = C.scrollTop, V = visiveis();
    if (!linhas.length) { C.innerHTML = '<div class="vazio"><p>' + (ocupado ? 'Lendo o SharePoint…' : 'Escolha a secretaria e busque as PDs.') + '</p><p>Aparecem as PDs sem Comprovante, com a Guia de cada uma. A ferramenta abre a PD e lê o domicílio bancário de origem para saber a pasta certa.</p></div>'; return; }
    if (!V.length) { C.innerHTML = '<div class="vazio"><p>Nenhuma PD aqui com esses filtros.</p></div>'; return; }
    var env = V.filter(podeEnviar);
    C.innerHTML = '<table><thead><tr><th><input type="checkbox" id="todos" aria-label="Marcar todas da tela"' + (env.length && env.every(function (l) { return l.sel; }) ? ' checked' : '') + (env.length && !ocupado ? '' : ' disabled') + '></th><th>Nome e processo</th><th>Mês</th><th class="n">Valor (R$)</th><th>Conta de origem</th><th>Vai para</th><th>Situação</th></tr></thead><tbody>' + V.map(function (l) {
      var s = sit(l), d = l.dest, p = podeEnviar(l);
      return '<tr class="' + s + '" data-k="' + l.k + '"><td><input type="checkbox" class="m" aria-label="Marcar"' + (l.sel && p ? ' checked' : '') + (p && !ocupado ? '' : ' disabled') + '></td><td><b>' + esc(l.pessoa) + '</b><br><small>' + esc(l.proc) + ', ' + a(l.pasta, l.sec, true) + '</small></td><td>' + esc(l.pd.comp) + '</td><td class="n">' + esc(l.pd.valor) + '</td><td>' + (s === 'ja' || s === 'semguia' ? '' : selConta(l)) + '</td>' +
        '<td>' + (s === 'ja' || s === 'semguia' || s === 'ok' ? '' : !dia ? '<small>escolha a data</small>' : !d ? '' : d.url ? '<b class="pasta">' + esc(d.nome) + '</b>' : '<span class="rui">' + esc(d.erro || 'falta a pasta ' + d.falta) + '</span>') + '</td>' +
        '<td>' + htmlSit(l, s) + '<small class="lk">' + a(l.pd.url, 'abrir ' + l.pd.pd) + (l.guia ? ' ' + a(l.guia.url, 'abrir Guia') + (l.rg && l.rg.venc ? ' vence ' + dataBR(l.rg.venc) : '') : '') + '</small></td></tr>';
    }).join('') + '</tbody></table>';
    C.scrollTop = rol;
    $('todos').onchange = function () { var v = this.checked; env.forEach(function (l) { l.sel = v; }); desenhar(); };
    todos('#corpo tr[data-k]', function (tr) {
      var l = linhas.filter(function (x) { return x.k === tr.dataset.k; })[0], c = tr.querySelector('.c'), g = tr.querySelector('.g'), r = tr.querySelector('.re');
      tr.querySelector('.m').onchange = function () { l.sel = this.checked; rodape(); };
      if (c) c.onchange = function () { l.conta = c.value; l.manual = !!c.value; l.fica = fSit; avaliarLinha(l); desenhar(); };
      if (g) g.onchange = async function () { l.guia = l.guias.filter(function (x) { return x.id === g.value; })[0] || null; l.rg = null; l.fica = fSit; avaliarLinha(l); desenhar(); if (l.guia) { l.rg = await lerArquivo(l.guia, 'G', 'a Guia'); avaliarLinha(l); desenhar(); } };
      if (r) r.onclick = async function () {
        if (ocupado || !confirm(l.pd.pd + ' já está em:\n' + l.ja.map(function (j) { return '  ' + j.onde; }).join('\n') + '\n\nEnviar de novo pode gerar pagamento repetido. Liberar esta PD mesmo assim?')) return;
        l.reenviar = true; l.fica = fSit; desenhar(); await lerPares([l]); avaliarLinha(l); desenhar();
      };
    });
  }
  function htmlSit(l, s) {
    if (l.st) return '<p class="' + (l.stc === 'er' ? 'rui' : 'bom') + '">' + esc(l.st) + '</p>';
    if (s === 'ja') return '<p>Já está em ' + l.ja.map(function (j) { return a(j.url, j.onde, true); }).join(' e em ') + (l.ja.some(function (j) { return j.guia; }) ? '' : ', sem a Guia') + '</p><button class="txt re">Enviar de novo</button>';
    if (s === 'lendo') return '<small>abrindo…</small>';
    var h = l.av.bloq.map(function (t) { return '<p class="rui">' + esc(t) + '</p>'; }).join('') + l.av.avisos.map(function (t) { return '<p class="med">' + esc(t) + '</p>'; }).join('');
    if (l.guias) h += '<select class="g" aria-label="Guia"><option value="">Escolha a Guia (' + esc(l.motivoG) + ')</option>' + l.guias.map(function (g) { return '<option value="' + g.id + '"' + (l.guia === g ? ' selected' : '') + '>' + esc(g.nome.slice(-38)) + '</option>'; }).join('') + '</select>';
    return h || '<p class="bom">' + (l.completa ? 'Falta só a Guia nesta data' : 'Pronta') + '</p>';
  }

  // ---- aba 2
  var SITT = [['errada', 'Na pasta errada'], ['ilegivel', 'Não lidas'], ['solta', 'Soltas na data'], ['certa', 'Na pasta certa'], ['ok', 'Corrigidas agora']];
  function marcadasT() { return trocas.filter(function (o) { return o.sel && podeTrocar(o); }); }
  function barraTrocas() {
    var h = '<div class="linha"><button class="' + (trocas.length ? 'sec' : 'pri') + '" id="pDia"' + (dia ? '' : ' disabled') + '>Procurar em ' + (dia ? esc(dia.nome) : 'uma data') + '</button><button class="sec" id="pMes"' + (dias.length ? '' : ' disabled') + '>Procurar em ' + (mes ? NM[mes.m - 1] + ' inteiro' : 'um mês') + '</button></div>';
    if (trocas.length) {
      var c = {}; trocas.forEach(function (o) { var s = sitT(o); c[s] = (c[s] || 0) + 1; });
      h += '<div class="sits">' + SITT.filter(function (s) { return c[s[0]] || s[0] === 'errada'; }).map(function (s) { return '<button class="sit ' + s[0] + '" data-st="' + s[0] + '" aria-pressed="' + (fT === s[0]) + '">' + s[1] + ' <b>' + (c[s[0]] || 0) + '</b></button>'; }).join('') + '</div>';
      h += htmlFalta(trocas.filter(function (o) { return sitT(o) === 'errada' || (fT === 'solta' && sitT(o) === 'solta'); }), destTroca, true);
    }
    h += htmlEstranhos(); if (avisoFalhas) h += '<p class="alerta">' + esc(avisoFalhas) + '</p>';
    $('barra').innerHTML = h;
    $('pDia').onclick = function () { avisoFalhas = ''; procurarErradas([dia]); }; $('pMes').onclick = function () { avisoFalhas = ''; procurarErradas(dias.slice()); };
    todos('[data-st]', function (b) { b.onclick = function () { fT = b.dataset.st; trocas.forEach(function (o) { o.fica = ''; }); desenhar(); }; });
    ligarFalta(async function (x) { var ks = Object.keys(arvoresTroca); for (var i = 0; i < ks.length; i++) if (x.criarEm.indexOf(ks[i]) === 0) { var o = trocas.filter(function (y) { return y.arv === ks[i]; })[0]; arvoresTroca[ks[i]] = await lerArvore(o.data); } desenhar(); });
  }
  function corpoTrocas() {
    var C = $('corpo'), rol = C.scrollTop;
    if (!trocas.length) { C.innerHTML = '<div class="vazio"><p>' + (ocupado ? 'Lendo a pasta…' : resumoTroca ? 'Nenhuma PD em ' + esc(resumoTroca) + '.' : 'Escolha a data ao lado e procure.') + '</p><p>A ferramenta abre cada PD que já está nas pastas de conta, lê o domicílio bancário de origem e mostra as que estão na pasta de outra conta. Depois leva a PD e a Guia para a pasta certa.</p></div>'; return; }
    var V = trocas.filter(function (o) { return sitT(o) === fT || o.fica === fT; }), env = V.filter(podeTrocar);
    if (!V.length) { C.innerHTML = '<div class="vazio"><p>' + (fT === 'errada' ? (ocupado ? 'Nenhuma na pasta errada até agora.' : 'Nenhuma PD na pasta errada em ' + esc(resumoTroca) + '.') : 'Nenhuma PD aqui.') + '</p></div>'; return; }
    C.innerHTML = '<table><thead><tr><th><input type="checkbox" id="todos" aria-label="Marcar todas da tela"' + (env.length && env.every(function (o) { return o.sel; }) ? ' checked' : '') + (env.length && !ocupado ? '' : ' disabled') + '></th><th>Nome e processo</th><th class="n">Valor (R$)</th><th>Conta na PD</th><th>Está em</th><th>Pasta certa</th><th>Situação</th></tr></thead><tbody>' + V.map(function (o) {
      var s = sitT(o), d = destTroca(o), p = podeTrocar(o);
      return '<tr class="' + s + '" data-k="' + o.k + '"><td><input type="checkbox" class="m" aria-label="Marcar"' + (o.sel && p ? ' checked' : '') + (p && !ocupado ? '' : ' disabled') + '></td><td><b>' + esc(o.pessoa) + '</b><br><small>' + esc(o.proc) + ', ' + esc(o.pd.comp) + '</small></td><td class="n">' + esc(o.pd.valor) + '</td><td>' + selConta(o) + '</td><td>' + a(o.deUrl, (Object.keys(arvoresTroca).length > 1 && !o.solta ? o.data.nome + ' / ' : '') + o.de, true) + '</td><td>' + (s === 'errada' || s === 'solta' ? (d && d.url ? '<b class="pasta">' + esc(d.nome) + '</b>' : '<span class="rui">' + esc(d ? d.erro || 'falta a pasta ' + d.falta : '') + '</span>') : '') + '</td>' +
        '<td>' + (o.st ? '<p class="' + (o.stc === 'er' ? 'rui' : 'bom') + '">' + esc(o.st) + '</p>' : s === 'errada' ? '<p class="rui">Na pasta errada</p>' : s === 'certa' ? '<p class="bom">Certa</p>' : s === 'ilegivel' ? '<p class="med">' + esc(o.rp.falha || 'PD escaneada: escolha a conta') + '</p>' : '') + (o.muitas ? '<p class="med">há mais de uma Guia: ela não vai junto</p>' : !o.guia ? '<p class="med">sem Guia na mesma pasta</p>' : '') + '<small class="lk">' + a(o.pd.url, 'abrir ' + o.pd.pd) + (o.guia ? ' ' + a(o.guia.url, 'abrir Guia') : '') + '</small></td></tr>';
    }).join('') + '</tbody></table>';
    C.scrollTop = rol;
    $('todos').onchange = function () { var v = this.checked; env.forEach(function (o) { o.sel = v; }); desenhar(); };
    todos('#corpo tr[data-k]', function (tr) {
      var o = trocas.filter(function (x) { return x.k === tr.dataset.k; })[0], c = tr.querySelector('.c');
      tr.querySelector('.m').onchange = function () { o.sel = this.checked; rodape(); };
      if (c) c.onchange = function () { o.conta = c.value; o.manual = !!c.value; o.fica = fT; desenhar(); };
    });
  }
  function soma(ls) { return reais(ls.reduce(function (t, l) { return t + centavos(l.pd.valor); }, 0)); }
  function rodape() {
    var M = aba === 'enviar' ? marcadas() : marcadasT(), b = $('agir'), f = $('frase'); b.disabled = ocupado || !M.length;
    b.textContent = aba === 'enviar' ? 'Conferir e enviar' : 'Conferir e levar para a pasta certa';
    if (ocupado) f.textContent = msg;
    else if (M.length) f.innerHTML = '<b>' + plural(M.length, 'PD', 'PDs') + '</b>, R$ ' + soma(M) + (aba === 'enviar' ? ', para <b>' + esc(porExtenso(dia.iso)) + '</b>' : ', para a pasta da conta certa');
    else f.textContent = aba === 'enviar' ? (!linhas.length ? 'Busque as PDs e escolha a data do envio.' : !dia ? 'Escolha a data do envio ao lado.' : 'Marque as PDs que vão para ' + porExtenso(dia.iso) + '.') : trocas.length ? 'Marque as PDs que vão para a pasta certa.' : 'Escolha a data e procure.';
    $('copiar').hidden = ocupado || !(aba === 'enviar' ? linhas.some(function (l) { return l.stc; }) : trocas.some(function (o) { var s = sitT(o); return s === 'errada' || s === 'ok'; }));
  }
  function copiarResumo() {
    var g = {}; function poe(k, t) { (g[k] = g[k] || []).push(t); }
    function lin(l) { return '- ' + l.pessoa + ' – ' + l.proc + ' – ' + l.pd.comp + ' – R$ ' + l.pd.valor + ' – ' + l.pd.pd; }
    if (aba === 'enviar') linhas.forEach(function (l) { if (l.stc) poe(l.stc === 'ok' ? 'Enviadas para ' + l.foi : 'NÃO ENVIADAS', lin(l) + (l.stc === 'er' ? ' – ' + l.st : '')); });
    else trocas.forEach(function (o) { var s = sitT(o), d = destTroca(o); if (s === 'ok') poe('Corrigidas', lin(o) + ' – ' + o.st); else if (s === 'errada') poe('Na pasta errada', lin(o) + ' – conta ' + o.conta + ', está em ' + o.data.nome + ' / ' + o.de + (d ? ', certa: ' + (d.nome || d.falta || '') : '')); });
    var t = Object.keys(g).sort().map(function (k) { return k + ' (' + g[k].length + ')\n' + g[k].join('\n'); }).join('\n\n');
    navigator.clipboard.writeText(t).then(function () { $('copiar').textContent = 'Resumo copiado'; setTimeout(function () { $('copiar').textContent = 'Copiar resumo'; }, 2500); }, function () { prompt('Copie:', t); });
  }

  // ---------- conferencia final: abre tudo de novo, na hora, antes de gravar ----------
  var rev = null;
  async function revisarEnvio() {
    var M = marcadas(); if (!M.length || ocupado) return;
    travar(true); desenhar(); var itens = [], n = 0;
    try {
      info('Vendo se alguém já enviou alguma destas PDs…'); await lerEnviadas(true);
      var t = await lerArvore(dia); arvore = t;
      await emParalelo(M.slice(), 3, async function (l) {
        var it = { l: l, u: {} }, x = Object.assign({}, l); itens.push(it);
        try {
          // a pasta do processo agora: a PD e a Guia ainda estao la? ja tem Comprovante?
          var j = await porCaminho(l.pasta, SEL), F = j.Files.map(arq), C = F.filter(function (f) { return f.tipo === 'C'; }), pg = daParcela(l.pd, semDono(l.pd, F.filter(function (f) { return f.tipo === 'PD'; }), C));
          x.ja = enviadas[chavePD(l.pd)] || []; x.avisos = l.avisos.slice();
          it.u.pd = await baixar(l.pd.id, 'a PD'); it.u.guia = await baixar(l.guia.id, 'a Guia');
          x.rp = await lerPD(it.u.pd); x.rg = await lerGuia(it.u.guia);
          if (!l.manual) x.conta = x.rp.conta || ''; else if (x.rp.conta) { x.conta = x.rp.conta; x.manual = false; }
          x.dest = destinoDe(x); x.completa = !!(x.dest && x.dest.url && x.ja.length === 1 && !x.ja[0].guia && x.ja[0].url === x.dest.url);
          it.av = avaliar(x, dataPag());
          if (!F.some(function (f) { return f.id === l.pd.id; })) it.av.bloq.push('a PD saiu da pasta do processo');
          if (pg.achou.length && !pg.fraco) it.av.bloq.push('já tem Comprovante na pasta do processo');
          if (!x.dest || !x.dest.url) it.av.bloq.push(x.dest ? x.dest.erro || 'falta a pasta ' + x.dest.falta : 'sem pasta de destino');
          else if (x.dest.especial) it.av.avisos.push('vai para ' + x.dest.nome + ', não para a pasta da conta');
          else if (!pastaDaConta(x.dest.folha, x.conta)) it.av.bloq.push('a pasta ' + x.dest.nome + ' não é da conta ' + x.conta);
        } catch (e) { it.av = { bloq: [e.message], avisos: [] }; }
        it.x = x; info('Conferindo de novo o domicílio bancário… ' + (++n) + ' de ' + M.length); progresso(n / M.length);
      });
      rev = { tipo: 'enviar', itens: itens, dia: dia, t: Date.now(), passou: dia.iso < hoje() };
    } catch (e) { travar(false); progresso(0); desenhar(); alert('Nada foi enviado. ' + e.message); return; }
    travar(false); progresso(0); avaliarTodas(); desenhar(); telaRevisao();
  }
  async function revisarTrocas() {
    var M = marcadasT(); if (!M.length || ocupado) return;
    travar(true); desenhar(); var itens = [], n = 0;
    try {
      await emParalelo(M.slice(), 3, async function (o) {
        var it = { l: o, u: {}, x: Object.assign({}, o), av: { bloq: [], avisos: [] } }; itens.push(it);
        try {
          it.u.pd = await baixar(o.pd.id, 'a PD'); if (o.guia) it.u.guia = await baixar(o.guia.id, 'a Guia');
          it.x.rp = await lerPD(it.u.pd); if (it.x.rp.conta) { it.x.conta = it.x.rp.conta; it.x.manual = false; }
          it.x.dest = destTroca(it.x); var k = CONTAS[it.x.conta];
          if (!it.x.dest || !it.x.dest.url) it.av.bloq.push('não achei a pasta da conta ' + it.x.conta);
          else if (!pastaDaConta(it.x.dest.folha, it.x.conta) || it.x.dest.url === o.deUrl) it.av.bloq.push('a pasta de destino não confere com a conta ' + it.x.conta);
          if (k && !it.x.manual && (it.x.rp.banco !== k.b || it.x.rp.ag !== k.a)) it.av.bloq.push('banco/agência diferentes do normal para a conta ' + it.x.conta);
          if (it.x.rp.pd && it.x.rp.pd !== o.pd.pd) it.av.avisos.push('o nome diz ' + o.pd.pd + ', dentro do PDF está ' + it.x.rp.pd);
          if (it.x.manual) it.av.avisos.push('conta escolhida à mão, porque a PD não pôde ser lida');
          if (!o.guia) it.av.avisos.push(o.muitas ? 'há mais de uma Guia: só a PD vai' : 'sem Guia na mesma pasta: só a PD vai');
          if (o.dividida) it.av.avisos.push('a Guia também é de outra PD da pasta: vai uma cópia e a original fica');
          if (o.data.iso < hoje()) it.av.avisos.push('a data ' + o.data.nome + ' já passou');
        } catch (e) { it.av.bloq.push(e.message); }
        info('Conferindo de novo o domicílio bancário… ' + (++n) + ' de ' + M.length); progresso(n / M.length);
      });
      rev = { tipo: 'trocar', itens: itens, t: Date.now() };
    } catch (e) { travar(false); progresso(0); desenhar(); alert('Nada foi alterado. ' + e.message); return; }
    travar(false); progresso(0); desenhar(); telaRevisao();
  }
  function aprovados() { return rev.itens.filter(function (it) { return !it.av.bloq.length && (!it.av.avisos.length || it.ok); }); }
  function telaRevisao() {
    var R = $('revisao'), env = rev.tipo === 'enviar', bons = rev.itens.filter(function (it) { return !it.av.bloq.length; }), ruins = rev.itens.filter(function (it) { return it.av.bloq.length; }), g = {};
    bons.forEach(function (it) { var k = (env ? '' : it.l.data.nome + ' / ') + it.x.dest.nome; (g[k] = g[k] || []).push(it); });
    function lin(it) {
      var i = rev.itens.indexOf(it), x = it.x, r = x.rp || {};
      return '<li><div><b>' + esc(x.pessoa) + '</b> <small>' + esc(x.pd.pd) + ', R$ ' + esc(x.pd.valor) + (env ? '' : ', está em ' + esc(x.de)) + '</small></div><div class="dom">' + (x.manual ? (x.pd.recorte ? '<img class="rec" alt="Domicílio na PD" src="' + x.pd.recorte + '">' : 'escolhida à mão: ' + esc(x.conta)) : r.conta ? 'Origem na PD: <b>' + esc(r.banco + ' - ' + r.ag + ' - ' + r.conta) + '</b>' : '') + '</div>' +
        it.av.bloq.map(function (t) { return '<p class="rui">' + esc(t) + '</p>'; }).join('') + it.av.avisos.map(function (t) { return '<p class="med">' + esc(t) + '</p>'; }).join('') +
        (!it.av.bloq.length && it.av.avisos.length ? '<label class="ok1"><input type="checkbox" data-ok="' + i + '"' + (it.ok ? ' checked' : '') + '> Conferi, pode ' + (env ? 'enviar' : 'levar') + '</label> <small class="lk">' + a(x.pd.url, 'abrir PD') + (x.guia ? ' ' + a(x.guia.url, 'abrir Guia') : '') + '</small>' : '') + '</li>';
    }
    var n = aprovados().length;
    R.innerHTML = '<div class="rolo"><h2>' + (env ? 'Enviar para ' + esc(porExtenso(rev.dia.iso)) : 'Levar para a pasta certa') + '</h2><p class="cam">' + (env ? 'RP / ' + esc(rev.dia.url.slice(DEST.length + 1).split('/').join(' / ')) + '. ' : 'A PD e a Guia são gravadas na pasta certa, conferidas, e só então saem da errada (vão para a Lixeira do SharePoint). Se a PD já estiver na planilha de agendamento, corrija a planilha também. ') + 'Acabei de abrir as PDs de novo para ler o domicílio.</p>' +
      (rev.passou ? '<label class="alerta ok1"><input type="checkbox" id="okData"' + (rev.okData ? ' checked' : '') + '> Esta data já passou. Quero enviar para ela mesmo assim.</label>' : '') +
      (ruins.length ? '<div class="grupo ruim"><h3>' + plural(ruins.length, 'PD não vai', 'PDs não vão') + '</h3><ul>' + ruins.map(lin).join('') + '</ul></div>' : '') +
      Object.keys(g).sort().map(function (k) { var ls = g[k].slice().sort(function (p, q) { return q.av.avisos.length - p.av.avisos.length || p.x.pessoa.localeCompare(q.x.pessoa); }); return '<div class="grupo"><h3><b class="pasta">' + esc(k) + '</b> ' + ctl(ls[0].x.dest.especial ? '' : ls[0].x.conta) + '<small>' + plural(ls.length, 'PD', 'PDs') + ', R$ ' + soma(ls.map(function (it) { return it.x; })) + '</small></h3><ul>' + ls.map(lin).join('') + '</ul></div>'; }).join('') + '</div>' +
      '<div class="acoes"><button class="sec" id="voltar">Voltar sem ' + (env ? 'enviar' : 'alterar') + '</button><button class="pri" id="confirmar"' + (n && (!rev.passou || rev.okData) ? '' : ' disabled') + '>' + (env ? 'Enviar ' + plural(n, 'PD', 'PDs') + ' para ' + esc(dataBR(rev.dia.iso)) : 'Levar ' + plural(n, 'PD', 'PDs') + ' para a pasta certa') + '</button></div>';
    R.hidden = false;
    function refaz() { var s = R.firstChild.scrollTop; telaRevisao(); R.firstChild.scrollTop = s; }
    todos('[data-ok]', function (c) { c.onchange = function () { rev.itens[+c.dataset.ok].ok = c.checked; refaz(); }; });
    if ($('okData')) $('okData').onchange = function () { rev.okData = this.checked; refaz(); };
    $('voltar').onclick = fecharRevisao; $('confirmar').onclick = executar;
  }
  function fecharRevisao() { $('revisao').hidden = true; $('revisao').innerHTML = ''; rev = null; }
  async function executar() {
    if (!rev || ocupado) return;
    if (Date.now() - rev.t > 10 * 60000) { var tp = rev.tipo; fecharRevisao(); alert('A conferência tem mais de 10 minutos. Vou conferir de novo antes de gravar.'); return tp === 'enviar' ? revisarEnvio() : revisarTrocas(); }
    var R = rev, L = aprovados(), env = R.tipo === 'enviar', bom = 0, mau = 0; fecharRevisao(); if (!L.length) return;
    travar(true); L.forEach(function (it) { it.l.st = 'na fila…'; it.l.stc = ''; }); desenhar();
    await emParalelo(L.slice(), 2, async function (it) {
      var l = it.l, d = it.x.dest, novos = 0;
      try {
        // ultima trava: pasta numerica tem que ser da conta lida na PD
        if (!d.especial && !pastaDaConta(d.folha, it.x.conta)) throw new Error('a pasta não é da conta da PD');
        if (it.u.guia && await porNoDestino(l.guia.nome, it.u.guia, d.url, 'a Guia')) novos++;
        if (await porNoDestino(l.pd.nome, it.u.pd, d.url, 'a PD')) novos++;
        if (env) { l.foi = R.dia.nome + ' ' + R.dia.iso.slice(0, 4) + ' / ' + d.nome; l.st = novos === 2 ? 'PD e Guia em ' + l.foi : novos ? 'Par completado em ' + l.foi : 'Já estava em ' + l.foi; }
        else {
          try {
            await gravar("web/GetFileById('" + l.pd.id + "')/recycle", null, 'não consegui tirar a PD da pasta errada');
            if (l.guia && !l.dividida) await gravar("web/GetFileById('" + l.guia.id + "')/recycle", null, 'não consegui tirar a Guia da pasta errada');
          } catch (e) { throw new Error('já está na pasta certa, mas ' + e.message + '. Tire à mão de ' + l.de); }
          l.st = 'Foi de ' + l.de + ' para ' + d.nome;
        }
        l.stc = 'ok'; l.sel = false; bom++;
      } catch (e) { l.st = e.message.charAt(0).toUpperCase() + e.message.slice(1) + (env && novos ? '. Só a Guia foi gravada: envie de novo para completar' : ''); l.stc = 'er'; mau++; }
      it.u = {}; info('Gravando… ' + (bom + mau) + ' de ' + L.length); progresso((bom + mau) / L.length); desenhar();
    });
    progresso(0); travar(false);
    try { if (env) { await carregarMeses(); arvore = await lerArvore(R.dia); } } catch (e) {}
    soltar(); fConta = ''; if (env) fSit = mau ? 'erro' : 'ok'; else fT = mau ? 'errada' : 'ok'; avaliarTodas(); desenhar();
    $('frase').innerHTML = '<b>' + plural(bom, 'PD', 'PDs') + (env ? (bom === 1 ? ' enviada' : ' enviadas') : ' na pasta certa') + '</b>' + (mau ? ', ' + plural(mau, 'não foi gravada', 'não foram gravadas') + '. Veja o motivo na lista.' : '.');
  }

  // ---------- ligacoes ----------
  todos('.aba', function (b) { b.onclick = function () { if (ocupado) return; aba = b.dataset.aba; avisoFalhas = ''; estranhos = []; desenhar(); }; });
  $('agir').onclick = function () { (aba === 'enviar' ? revisarEnvio : revisarTrocas)(); }; $('copiar').onclick = copiarResumo;
  $('fechar').onclick = function () { if (!ocupado || confirm('A ferramenta ainda está trabalhando. Esconder a janela? O trabalho continua.')) host.style.display = 'none'; };
  $('min').onclick = function () { var m = $('fundo').classList.toggle('min'); this.textContent = m ? '▴' : '–'; this.title = m ? 'Abrir de novo' : 'Minimizar'; };
  window.__pdg = { abrir: function () { host.style.display = ''; if ($('fundo').classList.contains('min')) $('min').onclick(); } };
  window.addEventListener('beforeunload', function (e) { if (ocupado) e.preventDefault(); });
  (async function () {
    ano = new Date().getFullYear(); desenhar(); travar(true); info('Lendo as secretarias e as datas…');
    try {
      secs = (await porCaminho(BASE)).Folders.map(function (f) { return f.Name; }).sort(function (x, y) { return x.localeCompare(y); });
      await carregarMeses(); var h = new Date(), m = acharMes(h.getFullYear(), h.getMonth() + 1);
      travar(false); if (m) await escolherMes(m); else desenhar();
    } catch (e) { travar(false); avisoFalhas = 'Não consegui ler o SharePoint: ' + e.message + '. Recarregue a página (F5) e tente de novo.'; desenhar(); }
  })();
})();
