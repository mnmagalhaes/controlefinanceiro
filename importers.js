/* Browser-only statement and spreadsheet import. Files are parsed locally. */
(() => {
  const SHEETJS_URL = 'https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js';
  const PDFJS_URL = 'https://cdn.jsdelivr.net/npm/pdfjs-dist@6.5.438/build/pdf.min.mjs';
  const PDFJS_WORKER_URL = 'https://cdn.jsdelivr.net/npm/pdfjs-dist@6.5.438/build/pdf.worker.min.mjs';
  let pendingRows = [];
  let pendingFiles = [];
  const IMPORTED_FILES_KEY = 'raiz-financas-imported-files-v1';
  let sheetLoad;
  let pdfLoad;

  const text = value => String(value ?? '').trim();
  const norm = value => text(value).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
  const html = value => text(value).replace(/[&<>"']/g, ch => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[ch]));
  const first = (...values) => values.find(value => text(value) !== '') ?? '';

  function loadSheetJs() {
    if (window.XLSX) return Promise.resolve(window.XLSX);
    if (sheetLoad) return sheetLoad;
    sheetLoad = new Promise((resolve, reject) => {
      const script = document.createElement('script');
      script.src = SHEETJS_URL;
      script.async = true;
      script.onload = () => window.XLSX ? resolve(window.XLSX) : reject(new Error('A biblioteca de planilhas não inicializou.'));
      script.onerror = () => reject(new Error('Não foi possível carregar o leitor de planilhas. Verifique a conexão e tente novamente.'));
      document.head.append(script);
    });
    return sheetLoad;
  }

  function loadPdfJs() {
    if (!pdfLoad) pdfLoad = import(PDFJS_URL).then(pdfjs => {
      pdfjs.GlobalWorkerOptions.workerSrc = PDFJS_WORKER_URL;
      return pdfjs;
    });
    return pdfLoad;
  }

  function columnMap(headers) {
    const names = headers.map(norm);
    const find = patterns => names.findIndex(name => patterns.some(pattern => pattern.test(name)));
    return {
      date: find([/^data$/, /data.*compra/, /date/]),
      launch: find([/^lancamentos?$/, /lancamento/, /^estabelecimento$/, /^merchant$/, /^categoria$/]),
      description: find([/^descricao$/, /detalhe/, /historico/, /description/, /produto/]),
      amount: find([/^valor(?: r)?$/, /^valor$/, /valor rs/, /^amount$/, /^total$/]),
      installment: find([/^parcela$/, /^parcelas$/, /installment/]),
      kind: find([/^tipo$/, /origem/]),
      status: find([/^status$/, /pagamento/])
    };
  }

  function scoreMap(map) {
    return (map.date >= 0 ? 1 : 0) + (map.launch >= 0 ? 1 : 0) + (map.description >= 0 ? 1 : 0) + (map.amount >= 0 ? 2 : 0) + (map.installment >= 0 ? 1 : 0);
  }

  function spreadsheetRows(sheetRows, fileName) {
    const headerLimit = Math.min(sheetRows.length, 30);
    let headerIndex = -1, map = null, topScore = -1;
    for (let i = 0; i < headerLimit; i++) {
      const candidate = columnMap(sheetRows[i]);
      const score = scoreMap(candidate);
      if (candidate.amount >= 0 && score > topScore) {
        headerIndex = i;
        map = candidate;
        topScore = score;
      }
    }
    if (headerIndex < 0) {
      headerIndex = 0;
      map = { date: -1, launch: -1, description: 0, amount: 2, installment: 1, kind: -1, status: -1 };
    }
    const rows = [];
    for (const source of sheetRows.slice(headerIndex + 1)) {
      if (!source.some(value => text(value) !== '')) continue;
      const get = key => map[key] >= 0 ? source[map[key]] : '';
      const amount = parseAmount(get('amount'));
      if (!Number.isFinite(amount) || amount <= 0) continue;
      rows.push(normalizeRecord({
        date: get('date'), launch: get('launch'), description: get('description'), amount,
        installment: get('installment'), kind: get('kind'), status: get('status')
      }, fileName));
    }
    return rows;
  }

  function parseAmount(value) {
    if (typeof value === 'number') return Math.abs(value);
    let clean = text(value).replace(/R\$|BRL/gi, '').replace(/\s/g, '').replace(/[()]/g, '');
    if (!clean) return NaN;
    clean = clean.replace(/[^\d,.-]/g, '');
    if (clean.includes(',') && clean.includes('.')) {
      clean = clean.lastIndexOf(',') > clean.lastIndexOf('.') ? clean.replace(/\./g, '').replace(',', '.') : clean.replace(/,/g, '');
    } else if (clean.includes(',')) clean = clean.replace(',', '.');
    else if (/^-?\d{1,3}(\.\d{3})+$/.test(clean)) clean = clean.replace(/\./g, '');
    const amount = Number(clean);
    return Number.isFinite(amount) ? Math.abs(amount) : NaN;
  }

  function parseDate(value) {
    if (value instanceof Date && !Number.isNaN(value.getTime())) return `${value.getFullYear()}-${String(value.getMonth()+1).padStart(2,'0')}-${String(value.getDate()).padStart(2,'0')}`;
    if (typeof value === 'number' && value > 20000 && value < 100000) {
      const date = new Date(Date.UTC(1899, 11, 30) + value * 86400000);
      return `${date.getUTCFullYear()}-${String(date.getUTCMonth()+1).padStart(2,'0')}-${String(date.getUTCDate()).padStart(2,'0')}`;
    }
    const source = text(value).replace(/\s+/g,'');
    let match = source.match(/\b(\d{4})-(\d{1,2})-(\d{1,2})\b/);
    if (match) return `${match[1]}-${String(match[2]).padStart(2,'0')}-${String(match[3]).padStart(2,'0')}`;
    match = source.match(/\b(\d{1,2})[./-](\d{1,2})(?:[./-](\d{2,4}))?\b/);
    if (match) {
      const year = match[3] ? (match[3].length === 2 ? `20${match[3]}` : match[3]) : String(state.month || '2027-01').slice(0,4);
      return `${year}-${String(match[2]).padStart(2,'0')}-${String(match[1]).padStart(2,'0')}`;
    }
    return `${state.month || '2027-01'}-01`;
  }

  function normalizeRecord(source, fileName) {
    const description = first(source.description, source.launch, 'Despesa importada');
    const file = norm(fileName);
    const bank = /itau/.test(file) ? 'Itaú' : /santander/.test(file) ? 'Santander' : /bradesco/.test(file) ? 'Bradesco' : /caixa|cef/.test(file) ? 'Caixa' : /banco do brasil/.test(file) ? 'Banco do Brasil' : '';
    const category = first(bank, 'Cartão');
    const kindText = norm(source.kind);
    const benefit = /beneficio|alelo|vr va|vale refeicao|vale alimentacao/.test(kindText) || /\b(alelo|vr|va)\b/i.test(`${category} ${description}`);
    // Some bank PDFs place transaction values under a neighboring text run
    // when extracting the table. Repair the common swapped/empty case by
    // recognizing money and installment formats before rendering the preview.
    let amount = parseAmount(source.amount);
    let installment = text(source.installment);
    const installmentPattern = /^(?:\d{1,2}\s*(?:\/|de)\s*\d{1,2}|mensal|fixo|a vista|avista|—|-)$/i;
    const installmentLooksLikeMoney = /^\d+(?:[,.]\d{1,2})$/.test(installment.replace(/\s/g, ''));
    const amountLooksLikeInstallment = installmentPattern.test(text(source.amount));
    if ((!Number.isFinite(amount) || amount <= 0) && installmentLooksLikeMoney) {
      amount = parseAmount(installment);
      installment = '—';
    } else if (amountLooksLikeInstallment && installmentLooksLikeMoney) {
      const oldAmount = text(source.amount);
      amount = parseAmount(installment);
      installment = oldAmount;
    }
    return {
      date: parseDate(source.date), category: text(category), description: text(description),
      installment: installment || '—', amount,
      kind: benefit ? 'benefício' : 'dinheiro', status: text(source.status) || 'Pendente'
    };
  }

  async function readSpreadsheet(file) {
    const XLSX = await loadSheetJs();
    const book = XLSX.read(await file.arrayBuffer(), { type: 'array', cellDates: true });
    return book.SheetNames.flatMap(name => spreadsheetRows(XLSX.utils.sheet_to_json(book.Sheets[name], { header: 1, raw: true, defval: '', blankrows: false }), file.name));
  }

  function groupPdfRows(items) {
    const groups = [];
    const sorted = items.filter(item => item.str?.trim()).map(item => ({
      text:item.str.trim(), x:item.transform?.[4] ?? 0, y:item.transform?.[5] ?? 0, width:item.width || 0
    })).sort((a,b) => b.y-a.y || a.x-b.x);
    for (const item of sorted) {
      let row = groups.at(-1);
      if (!row || Math.abs(row.y-item.y) >= 2.6) { row={y:item.y,items:[]}; groups.push(row); }
      row.items.push({text:item.text,x:item.x,width:item.width});
    }
    return groups.map(row => row.items);
  }

  function joinPdfItems(items) {
    let result = '';
    for (let index = 0; index < items.length; index++) {
      const item = items[index];
      if (index) {
        const previous = items[index-1];
        const gap = item.x - previous.x - previous.width;
        if (gap > Math.max(1.4, Math.min(4, previous.width * 0.2))) result += ' ';
      }
      result += item.text;
    }
    return result.replace(/\s+/g,' ').trim();
  }

  function pdfTextRuns(items) {
    const runs = [];
    for (const item of items) {
      const previous = runs.at(-1);
      const gap = previous ? item.x - previous.x - previous.width : Infinity;
      if (previous && gap <= Math.max(1.4, Math.min(4, previous.width * 0.2))) {
        previous.text += item.text;
        previous.width = item.x + item.width - previous.x;
      } else runs.push({text:item.text,x:item.x,width:item.width});
    }
    return runs;
  }

  function headerAnchors(row) {
    const fields = [];
    const runs = pdfTextRuns(row);
    const aliases = [
      ['date',['data','date']],
      ['description',['descricao','estabelecimento','merchant','historico','lancamento','lancamentos','produto','produtosservicos']],
      ['amount',['valor','valoremr','valoremreais','amount','total','r']],
      ['otherAmount',['us','usd','eur']],
      ['installment',['parcela','parcelas','installment']]
    ];
    for (let start=0; start<runs.length; start++) {
      let joined='';
      for (let end=start; end<Math.min(runs.length,start+14); end++) {
        joined += norm(runs[end].text).replace(/\s/g,'');
        const match = aliases.find(([,words])=>words.includes(joined));
        if (match) {
          fields.push({field:match[0],x:(runs[start].x+runs[end].x+runs[end].width)/2});
          start=end;
          break;
        }
        if (!aliases.some(([,words])=>words.some(word=>word.startsWith(joined)))) break;
      }
    }
    return fields.length >= 2 && fields.some(f=>f.field==='date') && fields.some(f=>f.field==='amount') ? fields.sort((a,b)=>a.x-b.x) : null;
  }

  function parsePdfTable(rows, fileName) {
    const output = [];
    let tables = [], hasHeader = false;
    for (const row of rows) {
      const header = headerAnchors(row);
      if (header) {
        hasHeader = true;
        const dates = header.filter(item=>item.field==='date');
        const amounts = header.filter(item=>item.field==='amount');
        tables = [];
        let previousAmount = null;
        for (let index=0; index<dates.length; index++) {
          const dateAnchor = dates[index], nextDate = dates[index+1]?.x ?? Infinity;
          const amountAnchor = amounts.find(item=>item.x>dateAnchor.x && item.x<nextDate);
          if (!amountAnchor) continue;
          const start = previousAmount ? (previousAmount.x+dateAnchor.x)/2 : -Infinity;
          const foreign = header.find(item=>item.field==='otherAmount' && item.x>amountAnchor.x && item.x<nextDate);
          const rightBoundary = Math.min(nextDate,foreign?.x??Infinity);
          const end = Number.isFinite(rightBoundary) ? (amountAnchor.x+rightBoundary)/2 : Infinity;
          const columns = header.filter(item=>item.field!=='otherAmount' && item.x>=dateAnchor.x && item.x<rightBoundary);
          tables.push({start,end,columns});
          previousAmount = amountAnchor;
        }
        continue;
      }
      const line = joinPdfItems(row);
      if (/opcoes de pagamento|resumo da fatura|pagamento e demais creditos|resumo de faturas/i.test(norm(line))) { tables=[]; continue; }
      for (const table of tables) {
        const rowItems = row.filter(item=>item.x+item.width/2>=table.start && item.x+item.width/2<=table.end);
        if (!rowItems.length) continue;
        const cells = Object.fromEntries(['date','description','installment','amount'].map(field=>[field,[]]));
        for (const item of rowItems) {
          const x=item.x+item.width/2;
          const anchor=table.columns.reduce((best,candidate)=>Math.abs(candidate.x-x)<Math.abs(best.x-x)?candidate:best,table.columns[0]);
          cells[anchor.field]?.push(item);
        }
        const date=joinPdfItems(cells.date), description=joinPdfItems(cells.description), installment=joinPdfItems(cells.installment), amount=parseAmount(joinPdfItems(cells.amount));
        const dateMatch=date.match(/\d{1,2}[./-]\d{1,2}(?:[./-]\d{2,4})?/);
        if (!dateMatch || !description || !Number.isFinite(amount) || amount<=0) continue;
        if (/pagamento|total|juros|encargo|desconto|saldo|limite|vencimento|\bfatura\b/i.test(description)) continue;
        output.push(normalizeRecord({date:dateMatch[0],description,amount,installment},fileName));
      }
    }
    return {rows:output,hasHeader};
  }

  function parsePdfLines(rows, fileName) {
    const output = [], skip = /subtotal|total da fatura|valor total|pagamento|juros|encargos|desconto|limite disponivel|melhor data|vencimento|saldo anterior|total de despesas|total de compras|resumo da fatura|credito rotativo|\bfatura\b|saldo devedor/i;
    // PDF text extraction may split date and currency tokens with spaces,
    // e.g. "14 / 07 / 26" or "R $ 1 . 234 , 50".
    const amountRx = /(?:R\s*\$\s*)?-?\d{1,3}(?:\s*\.\s*\d{3})*\s*,\s*\d{2}|(?:R\s*\$\s*)?-?\d+\s*,\s*\d{2}|(?:R\s*\$\s*)?-?\d{1,3}(?:,\d{3})*\.\d{2}/g;
    const dateRx = /\b\d{1,2}\s*[./-]\s*\d{1,2}(?:\s*[./-]\s*\d{2,4})?\b/g;
    for (const row of rows) {
      const line = joinPdfItems(row);
      if (!line || skip.test(line)) continue;
      const dates = [...line.matchAll(dateRx)], amounts = [...line.matchAll(amountRx)];
      if (!dates.length || dates.length > 2 || !amounts.length) continue;
      const installmentDate = dates.length===2 && !/[./-]\s*\d{4}\b/.test(dates[1][0]) ? dates[1] : null;
      if (dates.length===2 && !installmentDate) continue;
      const dateText = dates[0][0], date = dateText.replace(/\s+/g,'');
      const usdStart = line.search(/US\s*\$/i);
      const localAmounts = usdStart>=0 ? amounts.filter(match=>match.index<usdStart) : amounts;
      if (localAmounts.length !== 1) continue;
      const amountText = localAmounts[0][0], amount = parseAmount(amountText);
      if (!Number.isFinite(amount) || amount <= 0) continue;
      const installmentMatch = line.match(/\bparc(?:ela)?\s*[:#-]?\s*(\d{1,2}\s*(?:\/|de)\s*\d{1,2})\b/i);
      const installment = installmentMatch ? installmentMatch[1].replace(/\s+/g,'').replace(/de/i,'/') : installmentDate ? installmentDate[0].replace(/\s+/g,'') : '';
      let description = line.replace(dateText,' ').replace(installmentDate?.[0]||'',' ').replace(amountText,' ').replace(installmentMatch?.[0]||'',' ').replace(/R\s*\$|US\s*\$/gi,' ').replace(/\s+/g,' ').trim();
      if (/^(r\$|valor|data|lan[cç]amentos?|descri[cç][aã]o|parcela)/i.test(description)) continue;
      if (!/[A-Za-zÀ-ÿ]/.test(description)) continue;
      if (/^(fatura|total|resumo|pagamento|juros|encargos|saldo|limite|desconto)\b/i.test(description)) continue;
      output.push(normalizeRecord({date,description,amount,installment},fileName));
    }
    return output;
  }

  function pdfDueMonth(rows, fileName) {
    const lines = rows.map(joinPdfItems);
    const dueIndex = lines.findIndex(line => /vencimento/i.test(line));
    if (dueIndex < 0) return '';
    const context = lines.slice(Math.max(0,dueIndex-1),Math.min(lines.length,dueIndex+4)).join(' ');
    const afterLabel = context.slice(Math.max(0,context.toLowerCase().indexOf('vencimento')));
    let match = afterLabel.match(/\b(\d{1,2})\s*[./-]\s*(\d{1,2})(?:\s*[./-]\s*(\d{2,4}))?\b/);
    if (!match) {
      const monthNames = {janeiro:1,fevereiro:2,marco:3,abril:4,maio:5,junho:6,julho:7,agosto:8,setembro:9,outubro:10,novembro:11,dezembro:12};
      const written = afterLabel.normalize('NFD').replace(/[\u0300-\u036f]/g,'').match(/\b(\d{1,2})\s+de\s+(janeiro|fevereiro|marco|abril|maio|junho|julho|agosto|setembro|outubro|novembro|dezembro)(?:\s+de\s+(\d{4}))?/i);
      if (written) match = [written[0],written[1],String(monthNames[written[2].toLowerCase()]),written[3]||''];
    }
    if (!match) return '';
    let year = match[3] ? (match[3].length===2 ? `20${match[3]}` : match[3]) : '';
    if (!year) {
      year = context.match(/\b(20\d{2})\b/)?.[1] || fileName.match(/[_-](\d{2})(?:\.[^.]+)?$/)?.[1] || fileName.match(/\b(20\d{2})\b/)?.[1];
      if (year && year.length===2) year = `20${year}`;
    }
    if (!year) year = String(state.month||'2027-01').slice(0,4);
    const month = Number(match[2]);
    if (month<1 || month>12) return '';
    return `${year}-${String(month).padStart(2,'0')}`;
  }

  async function readPdf(file) {
    const pdfjs = await loadPdfJs();
    const loadingTask = pdfjs.getDocument({ data: new Uint8Array(await file.arrayBuffer()) });
    const pdf = await loadingTask.promise;
    const output = [];
    try {
      const pageLimit = Math.min(pdf.numPages, 50);
      const allRows = [];
      for (let pageNo = 1; pageNo <= pageLimit; pageNo++) {
        setMessage(`Lendo ${file.name}: página ${pageNo} de ${pageLimit}…`);
        const page = await pdf.getPage(pageNo);
        const content = await page.getTextContent();
        if (content.items.length > 50000) throw new Error(`A página ${pageNo} contém texto demais para processar com segurança.`);
        const rows = groupPdfRows(content.items);
        allRows.push(...rows);
        const structured = parsePdfTable(rows, file.name);
        output.push(...structured.rows, ...parsePdfLines(rows, file.name));
        page.cleanup();
        await new Promise(resolve => setTimeout(resolve, 0));
      }
      if (pdf.numPages > pageLimit) setMessage(`${file.name}: analisadas as primeiras ${pageLimit} de ${pdf.numPages} páginas para manter o navegador responsivo.`);
      return {rows:output,dueMonth:pdfDueMonth(allRows,file.name)};
    } finally {
      // PDF.js owns worker teardown on the loading task. The document proxy
      // does not expose destroy() in all supported builds.
      await loadingTask.destroy();
    }
  }

  function uniqueRows(rows) {
    const seen = new Set();
    return rows.filter(row => {
      const key = [row.paymentMonth||String(row.date||'').slice(0,7),row.date, norm(row.category), norm(row.description), row.amount, norm(row.installment)].join('|');
      if (seen.has(key)) return false;
      seen.add(key);
      return true;
    });
  }

  function previewMarkup() {
    const selected = pendingRows.filter(row => row.selected).length;
    return `<div class="import-preview-head"><strong>${pendingRows.length} lançamentos encontrados</strong><div><button class="btn primary" type="button" data-import-commit>Adicionar ${selected} lançamentos</button> <button class="btn" type="button" data-import-cancel>Cancelar</button></div></div><p class="muted">Confira apenas Data, Descrição/estabelecimento, Valor (R$) e Parcela. Totais, pagamentos e juros são ignorados.</p><div class="table-wrap"><table><thead><tr><th></th><th>DATA</th><th>DESCRIÇÃO / ESTABELECIMENTO</th><th>VALOR (R$)</th><th>PARCELA</th></tr></thead><tbody>${pendingRows.map((row,index)=>`<tr><td><input type="checkbox" data-import-index="${index}" data-import-field="selected" ${row.selected?'checked':''} aria-label="Importar lançamento ${index+1}"></td><td><input class="input" type="date" data-import-index="${index}" data-import-field="date" value="${html(row.date)}"></td><td><input class="input" data-import-index="${index}" data-import-field="description" value="${html(row.description)}"></td><td><div class="currency-input"><span>R$</span><input class="input amount" type="number" min="0" step="0.01" data-import-index="${index}" data-import-field="amount" value="${Number(row.amount)||0}"></div></td><td><input class="input" data-import-index="${index}" data-import-field="installment" value="${html(row.installment)}"></td></tr>`).join('')}</tbody></table></div>`;
  }

  function setMessage(message, isError=false) {
    const target = document.getElementById('expenseImportMessage');
    if (target) { target.textContent = message; target.className = isError ? 'import-message error' : 'import-message'; }
  }

  function importedFiles() {
    try { return JSON.parse(localStorage.getItem(IMPORTED_FILES_KEY)) || {}; } catch { return {}; }
  }

  async function fileFingerprint(file) {
    const buffer = await file.arrayBuffer();
    if (globalThis.crypto?.subtle) {
      const digest = await crypto.subtle.digest('SHA-256', buffer);
      return [...new Uint8Array(digest)].map(byte=>byte.toString(16).padStart(2,'0')).join('');
    }
    // Deterministic local fallback for browsers where WebCrypto is unavailable.
    const bytes = new Uint8Array(buffer); let hash = 2166136261;
    for (const byte of bytes) hash = Math.imul(hash ^ byte, 16777619);
    return `fnv-${(hash>>>0).toString(16)}-${bytes.length}`;
  }

  function renderPreview() {
    const target = document.getElementById('expenseImportPreview');
    if (target) target.innerHTML = pendingRows.length ? previewMarkup() : '';
    const button = target?.querySelector('[data-import-commit]');
    if (button) button.textContent = `Adicionar ${pendingRows.filter(row=>row.selected).length} lançamentos`;
  }

  function arrangeExpenseTable(page) {
    const table = page.querySelector('.table-wrap table');
    if (!table || table.dataset.importArranged === '1') return;
    const headers = table.querySelectorAll('thead th');
    const names = ['DATA','LANÇAMENTOS','DESCRIÇÃO','VALOR (R$)','PARCELA','TIPO','STATUS',''];
    names.forEach((name,index)=>{ if (headers[index]) headers[index].textContent = name; });
    for (const row of table.querySelectorAll('tbody tr[data-record]')) {
      const cells = [...row.children];
      [3,2,0,4,1,5,6,7].forEach((source,index)=>{ if (cells[source]) row.append(cells[source]); });
    }
    table.dataset.importArranged = '1';
    const filter = page.querySelector('#categoryFilter');
    if (filter?.options[0]) filter.options[0].textContent = 'Todos os lançamentos';
    const label = page.querySelector('label[for="newCategory"]');
    if (label) label.textContent = 'Lançamentos';
  }

  function ensurePanel() {
    const page = document.getElementById('pageContent');
    if (!page || !page.querySelector('#expenseForm')) return;
    arrangeExpenseTable(page);
    if (page.querySelector('#expenseImportFile')) return;
    const panel = document.createElement('section');
    panel.className = 'card expense-import-panel';
    panel.innerHTML = `<div class="card-title-row"><div><h2 class="card-title">Importar gastos</h2><div class="card-subtitle">Selecione planilha Excel/CSV ou fatura em PDF. Os dados são lidos no seu navegador e não são enviados a um servidor.</div></div><label class="btn primary" for="expenseImportFile">⇧ Importar arquivos</label><input id="expenseImportFile" type="file" accept=".xlsx,.xls,.xlsm,.ods,.csv,.pdf,application/pdf" multiple hidden></div><p class="import-help">Serão lidos apenas Data, Descrição/estabelecimento, Parcela e Valor (R$). Faturas PDF são agrupadas pelo mês de vencimento; se a data não for identificada, o arquivo não será importado para evitar o mês errado. Totais, pagamentos e juros ficam fora da importação. PDFs digitalizados como imagem precisam de OCR. Limite: 25 MB por arquivo e até 50 páginas de PDF.</p><div id="expenseImportMessage" class="import-message" role="status" aria-live="polite"></div><div id="expenseImportPreview"></div>`;
    const anchor = page.querySelector('.table-wrap')?.closest('section.card');
    anchor?.before(panel);
    renderPreview();
  }

  async function importFiles(files) {
    pendingRows = [];
    pendingFiles = [];
    renderPreview();
    for (const file of files) {
      if (file.size > 25 * 1024 * 1024) { setMessage(`${file.name}: arquivo acima de 25 MB, ignorado.`, true); continue; }
      setMessage(`Lendo ${file.name} no navegador…`);
      try {
        const fingerprint = await fileFingerprint(file);
        const imported = importedFiles()[fingerprint];
        if (imported) {
          state.month = imported.month || state.month;
          save(); render();
          setMessage('Arquivo já anexo em seu devido mês.');
          toast('Arquivo já anexo em seu devido mês');
          continue;
        }
        const ext = file.name.split('.').pop().toLowerCase();
        let rows, dueMonth = '';
        if (ext === 'pdf') {
          const parsed = await readPdf(file);
          rows = parsed.rows;
          dueMonth = parsed.dueMonth;
          if (!dueMonth) throw new Error('Não encontrei a data de vencimento da fatura. O arquivo não foi importado para evitar lançá-lo no mês errado.');
        } else rows = await readSpreadsheet(file);
        const paymentMonth = dueMonth || rows[0]?.date?.slice(0,7) || state.month;
        pendingRows.push(...rows.map(row=>({...row,paymentMonth})));
        if (rows.length) pendingFiles.push({fingerprint,name:file.name,month:paymentMonth});
        if (!rows.length) setMessage(`${file.name}: não encontrei linhas reconhecíveis. Se for PDF digitalizado, cadastre os itens manualmente ou use uma versão com texto selecionável.`, true);
      } catch (error) {
        setMessage(`${file.name}: ${error?.message || 'não foi possível ler este arquivo.'}`, true);
      }
    }
    pendingRows = uniqueRows(pendingRows).map(row=>({...row,selected:true}));
    renderPreview();
    if (pendingRows.length) setMessage(`${pendingRows.length} lançamentos prontos para revisão. Nada foi salvo ainda.`);
  }

  function commitRows() {
    const selected = pendingRows.filter(row => row.selected);
    const fingerprints = new Map(state.records.map(row => [[row.date,norm(row.description),Number(row.amount)].join('|'),row]));
    let added = 0, duplicates = 0, invalid = 0, firstSelectedMonth = '';
    for (const row of selected) {
      let amount = parseAmount(row.amount);
      let installment = text(row.installment) || '—';
      // Accept decimal values even when the PDF extractor placed them in the
      // installment field. Never treat a real installment such as 03/10 as money.
      if ((!Number.isFinite(amount) || amount <= 0) && /^\d+[,.]\d{1,2}$/.test(installment.replace(/\s/g,''))) {
        amount = parseAmount(installment);
        installment = '—';
      }
      if (!Number.isFinite(amount) || amount <= 0 || !text(row.description)) { invalid++; continue; }
      const date = parseDate(row.date);
      const paymentMonth = row.paymentMonth || date.slice(0,7);
      if (!firstSelectedMonth) firstSelectedMonth = paymentMonth;
      // Match legacy imports without paymentMonth too, so deploying this
      // update does not duplicate invoices that were imported by older builds.
      const key = [date,norm(row.description),amount].join('|');
      const previous = fingerprints.get(key);
      if (previous) {
        if (previous.paymentMonth !== paymentMonth) previous.paymentMonth = paymentMonth;
        duplicates++;
        continue;
      }
      fingerprints.set(key,{paymentMonth});
      state.records.push({id:Date.now()+Math.floor(Math.random()*1000000)+added,date,paymentMonth,category:row.category||'Importado',description:row.description,installment,amount,kind:'dinheiro',status:'Pendente'});
      added++;
    }
    pendingRows = [];
    if (added+duplicates > 0) {
      const registry = importedFiles();
      pendingFiles.forEach(file=>{ registry[file.fingerprint]={name:file.name,month:file.month,importedAt:new Date().toISOString()}; });
      localStorage.setItem(IMPORTED_FILES_KEY,JSON.stringify(registry));
    }
    pendingFiles = [];
    // When the selected import is already present, still switch the page to
    // its month so those saved records are visible and included in the KPIs.
    if (firstSelectedMonth) state.month = firstSelectedMonth;
    save();
    render();
    const details = [duplicates ? `${duplicates} duplicados ignorados` : '', invalid ? `${invalid} sem descrição ou valor válido` : ''].filter(Boolean).join(' · ');
    if (added) toast(`${added} lançamento${added===1?'':'s'} importado${added===1?'':'s'}${details ? ` · ${details}` : ''}.`);
    else if (duplicates) {
      setMessage('Arquivo já anexo em seu devido mês.');
      toast('Arquivo já anexo em seu devido mês');
    } else toast(`Nenhum lançamento importado. ${details || 'Confira a prévia antes de importar.'}`);
  }

  document.addEventListener('change', event => {
    const input = event.target;
    if (input.id === 'expenseImportFile') {
      if (input.files?.length) importFiles([...input.files]);
      input.value = '';
      return;
    }
    if (input.dataset.importIndex === undefined) return;
    const row = pendingRows[Number(input.dataset.importIndex)];
    if (!row) return;
    const field = input.dataset.importField;
    row[field] = field === 'selected' ? input.checked : field === 'amount' ? Number(input.value) : input.value;
    if (field === 'selected') renderPreview();
  });

  document.addEventListener('click', event => {
    if (event.target.closest('[data-import-commit]')) commitRows();
    if (event.target.closest('[data-import-cancel]')) { pendingRows=[]; pendingFiles=[]; renderPreview(); setMessage('Importação cancelada.'); }
  });

  const target = document.getElementById('pageContent');
  if (target) {
    new MutationObserver(ensurePanel).observe(target, { childList:true, subtree:true });
    ensurePanel();
  }
})();
