// Code.gs를 Apps Script 밖(Node 테스트, 브라우저 미리보기)에서 돌리기 위한 가짜 구글 서비스.
// Code.gs가 쓰는 기능만 흉내 낸다. 시트 칸은 메모리에 2차원 배열로 둔다.
(function (root) {
  function a1(text) {
    const m = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/.exec(text);
    if (!m) throw new Error('A1 표기를 모름: ' + text);
    const col = s => s.split('').reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
    const r1 = Number(m[2]), c1 = col(m[1]);
    const r2 = m[4] ? Number(m[4]) : r1, c2 = m[3] ? col(m[3]) : c1;
    return [r1, c1, r2 - r1 + 1, c2 - c1 + 1];
  }

  function makeEnv(opts) {
    opts = opts || {};
    let nextId = 1;
    const files = {}, props = {}, calls = { flush: 0 };

    function Range(sheet, row, col, rows, cols) {
      Object.assign(this, { sheet, row, col, rows, cols });
    }
    Range.prototype = {
      each_(fn) {
        for (let i = 0; i < this.rows; i++) for (let j = 0; j < this.cols; j++) fn(this.row - 1 + i, this.col - 1 + j, i, j);
        return this;
      },
      grid_(name, value) {
        return this.each_((r, c, i, j) => {
          const g = this.sheet[name];
          (g[r] = g[r] || [])[c] = typeof value === 'function' ? value(i, j) : value;
        });
      },
      shape_(v) {
        if (!Array.isArray(v) || v.length !== this.rows || v.some(row => !Array.isArray(row) || row.length !== this.cols)) {
          throw new Error('칸 수가 범위와 다릅니다 (' + this.rows + 'x' + this.cols + ')');
        }
      },
      getValues() {
        const out = [];
        for (let i = 0; i < this.rows; i++) {
          const row = [];
          for (let j = 0; j < this.cols; j++) {
            const v = (this.sheet.cells[this.row - 1 + i] || [])[this.col - 1 + j];
            row.push(v === undefined || v === null ? '' : v);
          }
          out.push(row);
        }
        return out;
      },
      setValues(v) {
        this.shape_(v);
        return this.grid_('cells', (i, j) => {
          const value = v[i][j];
          // 진짜 시트처럼 '로 시작하는 글자는 '를 빼고 보관한다.
          return typeof value === 'string' && value[0] === "'" ? value.slice(1) : value;
        });
      },
      setValue(v) { return this.setValues([[v]]); },
      clearContent() { return this.grid_('cells', ''); },
      setBackgrounds(v) { this.shape_(v); return this.grid_('bg', (i, j) => v[i][j]); },
      setBackground(color) { return this.grid_('bg', color); },
      getBackgrounds() {
        const out = [];
        for (let i = 0; i < this.rows; i++) {
          const row = [];
          for (let j = 0; j < this.cols; j++) row.push((this.sheet.bg[this.row - 1 + i] || [])[this.col - 1 + j] || null);
          out.push(row);
        }
        return out;
      },
      setFontWeight(w) { return this.grid_('bold', w === 'bold'); },
      setFontColor() { return this; },
      setHorizontalAlignment() { return this; },
      setNumberFormat() { return this; }
    };

    function Sheet(ss, name) {
      Object.assign(this, { ss, name, id: nextId++, cells: [], bg: [], bold: [], frozen: 0 });
    }
    Sheet.prototype = {
      getName() { return this.name; },
      setName(name) { this.name = name; return this; },
      getSheetId() { return this.id; },
      getParent() { return this.ss; },
      getLastRow() {
        let n = 0;
        this.cells.forEach((row, i) => { if (row && row.some(v => v !== '' && v !== undefined && v !== null)) n = i + 1; });
        return n;
      },
      getLastColumn() {
        let n = 0;
        this.cells.forEach(row => (row || []).forEach((v, j) => { if (v !== '' && v !== undefined && v !== null) n = Math.max(n, j + 1); }));
        return n;
      },
      getDataRange() { return new Range(this, 1, 1, Math.max(1, this.getLastRow()), Math.max(1, this.getLastColumn())); },
      getRange(row, col, rows, cols) {
        if (typeof row === 'string') { const p = a1(row); return new Range(this, p[0], p[1], p[2], p[3]); }
        if (row < 1 || col < 1) throw new Error('범위가 시트 밖입니다');
        return new Range(this, row, col, rows || 1, cols || 1);
      },
      getRangeList(list) {
        const ranges = list.map(text => this.getRange(text));
        return { setFontWeight(w) { ranges.forEach(r => r.setFontWeight(w)); return this; } };
      },
      clear() { this.cells = []; this.bg = []; this.bold = []; return this; },
      setFrozenRows(n) { this.frozen = n; return this; },
      // 테스트용: 칸 하나 읽기/쓰기 (A1 표기)
      cell(text, value) {
        const p = a1(text);
        if (arguments.length > 1) { (this.cells[p[0] - 1] = this.cells[p[0] - 1] || [])[p[1] - 1] = value; return this; }
        const v = (this.cells[p[0] - 1] || [])[p[1] - 1];
        return v === undefined ? '' : v;
      },
      // 테스트용: 값이 있는 부분을 표처럼 보여준다.
      dump() {
        const w = this.getLastColumn();
        return this.cells.slice(0, this.getLastRow()).map(row => {
          const out = [];
          for (let j = 0; j < w; j++) { const v = (row || [])[j]; out.push(v === undefined || v === null ? '' : String(v)); }
          return out.join('|');
        }).join('\n');
      }
    };

    function Spreadsheet(name) {
      Object.assign(this, { name, id: 'ss' + nextId++, sheets: [] });
      files[this.id] = this;
    }
    Spreadsheet.prototype = {
      getId() { return this.id; },
      getUrl() { return 'https://docs.google.com/spreadsheets/d/' + this.id + '/edit'; },
      getSheets() { return this.sheets.slice(); },
      getSheetByName(name) { return this.sheets.find(s => s.name === name) || null; },
      insertSheet(name, index) {
        if (this.getSheetByName(name)) throw new Error('같은 이름의 탭이 있습니다: ' + name);
        const sheet = new Sheet(this, name);
        if (index === undefined || index === null) this.sheets.push(sheet);
        else this.sheets.splice(index, 0, sheet);
        return sheet;
      },
      names() { return this.sheets.map(s => s.name); }
    };

    let active = null;
    if (opts.bound) {
      active = new Spreadsheet('My Routine');
      active.insertSheet('시트1');
    }

    const formatter = new Intl.DateTimeFormat('en-CA', { timeZone: 'Asia/Seoul', year: 'numeric', month: '2-digit', day: '2-digit' });
    const services = {
      SpreadsheetApp: {
        getActiveSpreadsheet: () => active,
        openById: id => { if (!files[id]) throw new Error('없는 시트: ' + id); return files[id]; },
        create: name => { const ss = new Spreadsheet(name); ss.insertSheet('Sheet1'); return ss; },
        flush: () => { calls.flush++; }
      },
      PropertiesService: {
        getScriptProperties: () => ({
          getProperty: k => (k in props ? props[k] : null),
          setProperty: (k, v) => { props[k] = String(v); }
        })
      },
      LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
      Utilities: {
        formatDate: (date, tz, format) => {
          if (format !== 'yyyy-MM-dd') throw new Error('가짜 formatDate는 yyyy-MM-dd만 압니다');
          return formatter.format(date);
        }
      },
      HtmlService: {
        createHtmlOutput: html => { const out = { html, setTitle() { return out; }, addMetaTag() { return out; } }; return out; }
      }
    };
    return { services, files, props, calls, get active() { return active; }, spreadsheets: () => Object.values(files) };
  }

  const api = { makeEnv };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.FakeGAS = api;
})(this);
