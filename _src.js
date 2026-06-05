/**
 * RE Excel <-> DMN — conversor próprio, controlado por nós.
 * Importar: .xlsx -> tabela de decisão DMN (cria a aba no editor) ou salva .dmn.
 * Exportar: DMN aberto -> .xlsx (download).
 * SheetJS (window.XLSX) é embutida no client.js (concatenada antes deste código).
 * DMN é gerado/lido em JS puro (DOMParser nativo).
 */
(function() {
  'use strict';

  var React = window.react;
  var components = window.components || {};
  if (!React || !window.plugins) { return; }

  var Component = React.PureComponent || React.Component;
  var Fragment = React.Fragment;
  var Fill = components.Fill;
  var Overlay = components.Overlay;
  var Section = components.Section;
  function h() { return React.createElement.apply(React, arguments); }

  var OVERLAY_OFFSET = { top: 0, right: 0 };
  var HIT_POLICIES = [ 'UNIQUE', 'FIRST', 'COLLECT', 'ANY', 'PRIORITY' ];

  function XLSX() { return window.XLSX || null; }
  function isBpmnTab(t) { return !!(t && t.type && /bpmn/i.test(t.type)); }
  function isDmnTab(t) { return !!(t && t.type && /dmn/i.test(t.type)); }
  function esc(s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
  // escape para conteudo de <text> (aspas podem ficar literais)
  function escText(s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
  // converte o valor da celula em expressao FEEL: texto com aspas, numero/boolean sem
  function entryText(typeRef, cell) {
    var s = (cell === null || cell === undefined) ? '' : String(cell);
    if (s.trim() === '') { return ''; }
    if (typeRef === 'string') { return '"' + s.replace(/"/g, '\\"') + '"'; }
    if (typeRef === 'boolean') { return /^true$/i.test(s.trim()) ? 'true' : 'false'; }
    return s.replace(',', '.');
  }
  function slug(s) { return (String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^a-zA-Z0-9]+/g, '_').replace(/^_+|_+$/g, '')) || 'col'; }
  function typeRefOf(v) {
    if (v === null || v === undefined || v === '') { return 'string'; }
    if (typeof v === 'number') { return Number.isInteger(v) ? 'integer' : 'double'; }
    var s = String(v).trim();
    if (/^-?\d+$/.test(s)) { return 'integer'; }
    if (/^-?\d+[.,]\d+$/.test(s)) { return 'double'; }
    if (/^(true|false)$/i.test(s)) { return 'boolean'; }
    return 'string';
  }

  // ----------------------------------------------------- gerar DMN (puro JS)
  function buildDmn(name, headers, rows, amountOutputs, hitPolicy) {
    var total = headers.length;
    if (amountOutputs < 1) { amountOutputs = 1; }      // DMN exige >= 1 saida
    if (amountOutputs > total) { amountOutputs = total; }
    var nIn = total - amountOutputs;                    // pode ser 0 (tabela so de saidas)
    var first = rows[0] || [];
    var inputs = [], outputs = [];
    for (var i = 0; i < total; i++) {
      var tr = typeRefOf(first[i]);
      if (i < nIn) { inputs.push({ label: headers[i], typeRef: tr }); }
      else { outputs.push({ label: headers[i], name: slug(headers[i]), typeRef: tr }); }
    }
    var colTypes = inputs.map(function(x) { return x.typeRef; }).concat(outputs.map(function(x) { return x.typeRef; }));
    var uid = 0; function id(p) { uid++; return p + uid; }
    var decId = id('Decision_');
    var inXml = inputs.map(function(inp) {
      return '<input id="' + id('Input_') + '" label="' + esc(inp.label) + '">' +
        '<inputExpression id="' + id('InputExpression_') + '" typeRef="' + inp.typeRef + '">' +
        '<text>' + esc(inp.label) + '</text></inputExpression></input>';
    }).join('');
    var outXml = outputs.map(function(o) {
      return '<output id="' + id('Output_') + '" label="' + esc(o.label) + '" name="' + esc(o.name) + '" typeRef="' + o.typeRef + '"/>';
    }).join('');
    var rulesXml = rows.map(function(r) {
      var ie = '', oe = '';
      for (var i = 0; i < total; i++) {
        var txt = '<text>' + escText(entryText(colTypes[i], r[i])) + '</text>';
        if (i < nIn) { ie += '<inputEntry id="' + id('UnaryTests_') + '">' + txt + '</inputEntry>'; }
        else { oe += '<outputEntry id="' + id('LiteralExpression_') + '">' + txt + '</outputEntry>'; }
      }
      return '<rule id="' + id('DecisionRule_') + '">' + ie + oe + '</rule>';
    }).join('');
    var hp = (hitPolicy && hitPolicy !== 'UNIQUE') ? ' hitPolicy="' + hitPolicy + '"' : '';
    var dt = '<decisionTable id="' + id('DecisionTable_') + '"' + hp + '>' + inXml + outXml + rulesXml + '</decisionTable>';
    var di = '<dmndi:DMNDI><dmndi:DMNDiagram><dmndi:DMNShape dmnElementRef="' + decId + '">' +
      '<dc:Bounds height="80" width="180" x="160" y="100"/></dmndi:DMNShape></dmndi:DMNDiagram></dmndi:DMNDI>';
    return '<?xml version="1.0" encoding="UTF-8"?>\n' +
      '<definitions xmlns="https://www.omg.org/spec/DMN/20191111/MODEL/" ' +
      'xmlns:dmndi="https://www.omg.org/spec/DMN/20191111/DMNDI/" ' +
      'xmlns:dc="http://www.omg.org/spec/DMN/20180521/DC/" ' +
      'id="Definitions_' + id('d') + '" name="' + esc(name) + '" namespace="http://camunda.org/schema/1.0/dmn">' +
      '<decision id="' + decId + '" name="' + esc(name) + '">' + dt + '</decision>' + di + '</definitions>';
  }

  // ----------------------------------------------------- ler DMN -> matriz
  function stripQuotes(s) {
    s = String(s == null ? '' : s).trim();
    if (s.length >= 2 && s.charAt(0) === '"' && s.charAt(s.length - 1) === '"') { return s.slice(1, -1).replace(/\\"/g, '"'); }
    return s;
  }
  function directChildren(parent, local) {
    var out = [], all = parent.getElementsByTagNameNS('*', local);
    for (var i = 0; i < all.length; i++) { if (all[i].parentNode === parent) { out.push(all[i]); } }
    return out;
  }
  function firstText(el) {
    var t = el.getElementsByTagNameNS('*', 'text')[0];
    return t ? t.textContent : '';
  }
  function dmnToAoa(xml) {
    var doc = new DOMParser().parseFromString(xml, 'text/xml');
    if (doc.getElementsByTagName('parsererror').length) { throw new Error('XML do DMN inválido.'); }
    var tables = doc.getElementsByTagNameNS('*', 'decisionTable');
    if (!tables.length) { throw new Error('Nenhuma tabela de decisão encontrada neste DMN.'); }
    var dt = tables[0];
    var inputs = directChildren(dt, 'input');
    var outputs = directChildren(dt, 'output');
    var rules = directChildren(dt, 'rule');
    var header = [];
    inputs.forEach(function(inp) { header.push(inp.getAttribute('label') || firstText(inp) || 'input'); });
    outputs.forEach(function(o) { header.push(o.getAttribute('label') || o.getAttribute('name') || 'output'); });
    var aoa = [ header ];
    rules.forEach(function(rule) {
      var row = [];
      directChildren(rule, 'inputEntry').forEach(function(e) { row.push(stripQuotes(firstText(e))); });
      directChildren(rule, 'outputEntry').forEach(function(e) { row.push(stripQuotes(firstText(e))); });
      aoa.push(row);
    });
    return aoa;
  }

  // ----------------------------------------------------------- componente
  function ReXlsx(props) {
    Component.call(this, props);
    this.state = {
      open: false, isBpmn: false, isDmn: false,
      fileName: '', headers: null, dataRows: 0, rows: null,
      amountOutputs: 1, hitPolicy: 'UNIQUE',
      busy: false, msg: '', err: ''
    };
    this._btn = React.createRef();
    this._file = React.createRef();
    this._activeTab = null;
    this.toggle = this.toggle.bind(this);
    this.onClose = this.onClose.bind(this);
    this.onFile = this.onFile.bind(this);
  }
  ReXlsx.prototype = Object.create(Component.prototype);
  ReXlsx.prototype.constructor = ReXlsx;

  ReXlsx.prototype.componentDidMount = function() {
    var self = this;
    this.props.subscribe('app.activeTabChanged', function(e) {
      self._activeTab = e.activeTab;
      self.setState({ isBpmn: isBpmnTab(e.activeTab), isDmn: isDmnTab(e.activeTab), open: false });
    });
  };

  ReXlsx.prototype.notify = function(type, title, content) {
    try { this.props.displayNotification({ type: type, title: title, content: content || '', duration: 7000 }); } catch (e) {}
  };
  ReXlsx.prototype.toggle = function() { this.setState({ open: !this.state.open, msg: '', err: '' }); };
  ReXlsx.prototype.onClose = function() { this.setState({ open: false }); };

  // ----- importar: ler o arquivo escolhido
  ReXlsx.prototype.onFile = function(ev) {
    var self = this;
    var f = ev.target.files && ev.target.files[0];
    if (!f) { return; }
    if (!XLSX()) { this.setState({ err: 'A biblioteca de leitura (SheetJS) não carregou.' }); return; }
    var reader = new FileReader();
    reader.onload = function(e) {
      try {
        var wb = XLSX().read(new Uint8Array(e.target.result), { type: 'array' });
        var ws = wb.Sheets[wb.SheetNames[0]];
        var aoa = XLSX().utils.sheet_to_json(ws, { header: 1, raw: true, defval: '' });
        // remove linhas totalmente vazias
        aoa = aoa.filter(function(r) { return r && r.some(function(c) { return String(c == null ? '' : c).trim() !== ''; }); });
        if (aoa.length < 2) { throw new Error('A planilha precisa de um cabeçalho e ao menos 1 linha de dados.'); }
        var headers = aoa[0].map(function(c) { return String(c == null ? '' : c).trim(); });
        // remove colunas finais sem cabeçalho
        while (headers.length && headers[headers.length - 1] === '') { headers.pop(); }
        var rows = aoa.slice(1).map(function(r) { return headers.map(function(_, i) { return r[i]; }); });
        var out = Math.min(self.state.amountOutputs, headers.length) || 1;
        self.setState({ fileName: f.name, headers: headers, rows: rows, dataRows: rows.length, amountOutputs: out, err: '', msg: '' });
      } catch (err) { self.setState({ err: 'Falha ao ler o Excel: ' + (err && err.message || err) }); }
    };
    reader.onerror = function() { self.setState({ err: 'Não foi possível ler o arquivo.' }); };
    reader.readAsArrayBuffer(f);
    ev.target.value = '';
  };

  ReXlsx.prototype._baseName = function() {
    return (this.state.fileName || 'decisao').replace(/\.(xlsx|xls)$/i, '');
  };

  // ----- importar: criar a aba DMN no editor
  ReXlsx.prototype.createDmn = function() {
    var self = this;
    if (!this.state.headers) { return; }
    var xml = buildDmn(this._baseName(), this.state.headers, this.state.rows, this.state.amountOutputs, this.state.hitPolicy);
    this.setState({ busy: true, err: '', msg: '' });
    var sub = this.props.subscribe('dmn.modeler.created', function(e) {
      try { e.modeler.once('import.parse.start', 5000, function() { return xml; }); } catch (x) {}
    });
    Promise.resolve(this.props.triggerAction('create-dmn-diagram')).then(function() {
      sub.cancel();
      self.setState({ busy: false, msg: 'DMN criado a partir de "' + self.state.fileName + '" (' + self.state.rows.length + ' regras). Confira a nova aba.' });
      self.notify('success', 'DMN criado', 'Tabela de decisão gerada do Excel.');
    }).catch(function(err) {
      try { sub.cancel(); } catch (x) {}
      self.setState({ busy: false, err: 'Falha ao criar a aba DMN: ' + (err && err.message || err) + '\nUse "Salvar .dmn" como alternativa.' });
    });
  };

  // ----- importar: salvar como arquivo .dmn (alternativa robusta)
  ReXlsx.prototype.saveDmn = function() {
    var self = this;
    if (!this.state.headers) { return; }
    var xml = buildDmn(this._baseName(), this.state.headers, this.state.rows, this.state.amountOutputs, this.state.hitPolicy);
    var name = this._baseName() + '.dmn';
    var dialog = this.props._getGlobal('dialog');
    var fileSystem = this.props._getGlobal('fileSystem');
    this.setState({ busy: true, err: '', msg: '' });
    Promise.resolve(dialog.showSaveFileDialog({ file: { name: name, path: name }, title: 'Salvar ' + name, filters: [ { name: 'DMN', encoding: 'utf8', extensions: [ 'dmn' ] } ] }))
      .then(function(p) {
        if (!p) { self.setState({ busy: false }); return; }
        return Promise.resolve(fileSystem.writeFile(p, { name: name, contents: xml }, { encoding: 'utf8' })).then(function() {
          self.setState({ busy: false, msg: 'DMN salvo em:\n' + p });
          self.notify('success', 'DMN salvo', p);
        });
      }).catch(function(err) { self.setState({ busy: false, err: 'Falha ao salvar: ' + (err && err.message || err) }); });
  };

  // ----- exportar: DMN aberto -> Excel
  ReXlsx.prototype.exportToExcel = function() {
    var self = this;
    if (!XLSX()) { this.setState({ err: 'A biblioteca SheetJS não carregou.' }); return; }
    if (!isDmnTab(this._activeTab)) { this.notify('warning', 'Abra um DMN', 'A exportação funciona com uma tabela de decisão (DMN) aberta.'); return; }
    this.setState({ busy: true, err: '', msg: '' });
    Promise.resolve(this.props.triggerAction('save-tab', { tab: this._activeTab })).then(function(saved) {
      var xml = saved && saved.file && saved.file.contents;
      if (!xml) { throw new Error('Não foi possível ler o conteúdo do DMN.'); }
      var aoa = dmnToAoa(xml);
      var X = XLSX();
      var ws = X.utils.aoa_to_sheet(aoa);
      var wb = X.utils.book_new();
      X.utils.book_append_sheet(wb, ws, 'DMN');
      var arr = X.write(wb, { type: 'array', bookType: 'xlsx' });
      var base = ((self._activeTab && self._activeTab.name) || 'decisao').replace(/\.dmn$/i, '');
      self.downloadBlob(base + '.xlsx', new Blob([ arr ], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
      self.setState({ busy: false, msg: 'Excel exportado (' + (aoa.length - 1) + ' regras). Veja na pasta de downloads.' });
      self.notify('success', 'Excel exportado', 'O DMN foi convertido para .xlsx.');
    }).catch(function(err) { self.setState({ busy: false, err: 'Falha ao exportar: ' + (err && err.message || err) }); });
  };

  ReXlsx.prototype.downloadBlob = function(filename, blob) {
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a'); a.href = url; a.download = filename;
    document.body.appendChild(a); a.click(); document.body.removeChild(a);
    setTimeout(function() { URL.revokeObjectURL(url); }, 4000);
  };

  // -------------------------------------------------------------- render
  ReXlsx.prototype.icon = function() {
    return h('svg', { width: 18, height: 18, viewBox: '0 0 16 16', 'aria-hidden': true },
      h('rect', { x: 2, y: 2.5, width: 12, height: 11, rx: 1, fill: 'none', stroke: 'currentColor', 'stroke-width': 1.1 }),
      h('path', { d: 'M2 6h12M6 2.5v11', stroke: 'currentColor', 'stroke-width': 1.1 }));
  };

  ReXlsx.prototype.renderImport = function() {
    var self = this;
    var d = this.state.busy;
    var info = this.state.headers
      ? h('div', null,
          h('p', { className: 're-xlsx-muted' }, this.state.fileName + ' — ' + this.state.headers.length + ' col., ' + this.state.dataRows + ' linhas'),
          h('div', { className: 're-xlsx-field' },
            h('label', null, 'Colunas de saída'),
            h('input', { type: 'number', min: 1, max: this.state.headers.length, className: 'form-control re-xlsx-num', value: this.state.amountOutputs, disabled: d,
              onChange: function(e) { var v = parseInt(e.target.value, 10) || 1; self.setState({ amountOutputs: Math.max(1, Math.min(v, self.state.headers.length)) }); } })),
          h('div', { className: 're-xlsx-field' },
            h('label', null, 'Hit policy'),
            h('select', { className: 'form-control', value: this.state.hitPolicy, disabled: d,
              onChange: function(e) { self.setState({ hitPolicy: e.target.value }); } },
              HIT_POLICIES.map(function(p) { return h('option', { key: p, value: p }, p); }))),
          h('div', { className: 're-xlsx-btns' },
            h('button', { className: 'btn btn-primary', disabled: d, onClick: function() { self.createDmn(); } }, 'Criar DMN no editor'),
            h('button', { className: 'btn', disabled: d, onClick: function() { self.saveDmn(); } }, 'Salvar .dmn')))
      : null;
    return h('div', { className: 're-xlsx-sec' },
      h('p', { className: 're-xlsx-h' }, 'Excel → DMN'),
      h('input', { type: 'file', accept: '.xlsx,.xls', ref: this._file, style: { display: 'none' }, onChange: this.onFile }),
      h('button', { className: 'btn', disabled: d, onClick: function() { self._file.current && self._file.current.click(); } }, 'Escolher Excel...'),
      info);
  };

  ReXlsx.prototype.renderExport = function() {
    var self = this;
    return h('div', { className: 're-xlsx-sec' },
      h('p', { className: 're-xlsx-h' }, 'DMN → Excel'),
      h('div', { className: 're-xlsx-btns' },
        h('button', { className: 'btn', disabled: this.state.busy || !this.state.isDmn, onClick: function() { self.exportToExcel(); } }, 'Exportar DMN → Excel')));
  };

  ReXlsx.prototype.renderOverlay = function() {
    return h(Overlay, { key: 'ov', offset: OVERLAY_OFFSET, anchor: this._btn.current, onClose: this.onClose, maxWidth: 720, maxHeight: '85vh' },
      h(Section, { className: 're-xlsx-panel' },
        h(Section.Header, null, 'Excel ⇄ DMN'),
        h(Section.Body, null,
          this.renderImport(),
          this.renderExport(),
          this.state.busy ? h('p', { className: 're-xlsx-spin' }, 'Processando...') : null,
          this.state.err ? h('pre', { className: 're-xlsx-msg re-xlsx-err' }, this.state.err) : null,
          this.state.msg ? h('pre', { className: 're-xlsx-msg re-xlsx-ok' }, this.state.msg) : null)));
  };

  ReXlsx.prototype.render = function() {
    if (!this.state.isBpmn && !this.state.isDmn) { return null; }
    return h(Fragment, null,
      h(Fill, { slot: 'tab-actions', group: '93_re-xlsx' },
        h('button', { ref: this._btn, className: 'btn btn--tab-action' + (this.state.open ? ' btn--active' : ''),
          title: 'RE Excel ⇄ DMN', onClick: this.toggle }, this.icon())),
      this.state.open ? this.renderOverlay() : null);
  };

  window.plugins.push({ plugin: ReXlsx, type: 'client' });
})();
