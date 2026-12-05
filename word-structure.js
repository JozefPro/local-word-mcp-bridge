'use strict';

const wordStructure = (() => {
  const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const pkg = 'http://schemas.microsoft.com/office/2006/xmlPackage';
  const rels = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const xmlns = 'http://www.w3.org/2000/xmlns/';
  class StructureError extends Error {}

  const children = (node, name) => Array.from(node?.children ?? [])
    .filter((child) => child.namespaceURI === w && (!name || child.localName === name));
  const child = (node, name) => children(node, name)[0];
  const attr = (node, name = 'val') => node?.getAttributeNS(w, name) ?? null;
  const number = (node, name = 'val', fallback = 0) => Number(attr(node, name) ?? fallback);
  const elements = (node, name) => Array.from(node.getElementsByTagNameNS(w, name));

  function parse(source) {
    if (/<!DOCTYPE|<!ENTITY/i.test(source)) throw new StructureError('Unsupported Word XML.');
    const xml = new DOMParser().parseFromString(source, 'application/xml');
    if (xml.getElementsByTagName('parsererror').length) throw new StructureError('Word returned invalid XML.');
    const parts = Array.from(xml.getElementsByTagNameNS(pkg, 'part'));
    const main = parts.find((part) => part.getAttributeNS(pkg, 'name') === '/word/document.xml');
    const body = elements(main ?? xml, 'body')[0];
    if (!body) throw new StructureError('Word did not return a document body for this range.');
    return { xml, body, parts };
  }

  function tableNode(source) {
    const data = parse(source);
    const tables = children(data.body, 'tbl');
    if (tables.length !== 1 || children(data.body).some((item) =>
      !['tbl', 'sectPr'].includes(item.localName) && (item.localName !== 'p' || children(item).some((x) => x.localName !== 'pPr')))) {
      throw new StructureError('Word did not return an isolated table.');
    }
    return { ...data, table: tables[0] };
  }

  function canonical(node) {
    if (node.nodeType === 3 || node.nodeType === 4) return node.nodeValue;
    if (node.nodeType !== 1) return null;
    const attributes = Array.from(node.attributes)
      .filter((item) => item.namespaceURI !== xmlns && !/^rsid|^(?:paraId|textId)$/.test(item.localName))
      .map((item) => [item.namespaceURI, item.localName, item.value]).sort();
    return [node.namespaceURI, node.localName, attributes, Array.from(node.childNodes, canonical).filter((item) => item !== null)];
  }

  async function digest(data, root = data.body, identity = []) {
    const ids = new Set([root, ...Array.from(root.getElementsByTagName('*'))]
      .flatMap((element) => Array.from(element.attributes)).filter((item) => item.namespaceURI === rel).map((item) => item.value));
    const relationPart = data.parts.find((part) => /\/word\/_rels\/document\.xml\.rels$/.test(part.getAttributeNS(pkg, 'name')));
    const links = Array.from(relationPart?.getElementsByTagNameNS(rels, 'Relationship') ?? [])
      .filter((item) => ids.has(item.getAttribute('Id'))).map(canonical);
    const targets = new Set(Array.from(relationPart?.getElementsByTagNameNS(rels, 'Relationship') ?? [])
      .filter((item) => ids.has(item.getAttribute('Id')) && item.getAttribute('TargetMode') !== 'External')
      .map((item) => new URL(item.getAttribute('Target'), 'https://word.invalid/word/document.xml').pathname));
    const resources = data.parts.filter((part) => targets.has(part.getAttributeNS(pkg, 'name'))).map(canonical);
    const bytes = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(JSON.stringify([identity, canonical(root), links, resources])));
    return Array.from(new Uint8Array(bytes), (byte) => byte.toString(16).padStart(2, '0')).join('');
  }

  const getText = (node) => {
    if (node.localName === 'tc' && children(node, 'p').length) return children(node, 'p').map(getText).join('\n');
    const parts = Array.from(node.getElementsByTagNameNS(w, '*'))
      .filter((item) => ['t', 'tab', 'br', 'cr'].includes(item.localName));
    return parts.map((item) => item.localName === 't' ? item.textContent : item.localName === 'tab' ? '\t' : '\n').join('');
  };

  function tableLayout(table) {
    const properties = child(table, 'tblPr');
    const grid = children(child(table, 'tblGrid'), 'gridCol');
    const rows = children(table, 'tr');
    const merges = [];
    let prior = new Map(), complete = true, width = grid.length;
    const contents = rows.map((row, rowIndex) => {
      const rowProps = child(row, 'trPr');
      let column = number(child(rowProps, 'gridBefore'));
      const before = column;
      const active = new Map();
      const cells = children(row, 'tc').map((cell) => {
        const props = child(cell, 'tcPr');
        const span = number(child(props, 'gridSpan'), 'val', 1);
        if (!Number.isInteger(span) || span < 1 || span > 63) throw new StructureError('Unsupported Word table span.');
        const vertical = child(props, 'vMerge');
        const item = { cell, row: rowIndex, column, span, rows: 1 };
        if (vertical && attr(vertical) !== 'restart') {
          const anchor = prior.get(column);
          if (!anchor || anchor.span !== span) complete = false;
          else { item.anchor = anchor; anchor.rows++; active.set(column, anchor); }
        } else {
          if (vertical) active.set(column, item);
          merges.push(item);
        }
        if (child(props, 'hMerge')) complete = false;
        column += span;
        return item;
      });
      const after = number(child(rowProps, 'gridAfter'));
      width = Math.max(width, column + after);
      if (before || after || column !== grid.length || !cells.length) complete = false;
      prior = active;
      return cells;
    });
    let headerRows = 0;
    for (const row of rows) {
      const flag = child(child(row, 'trPr'), 'tblHeader');
      if (!flag || ['0', 'false', 'off'].includes(attr(flag))) break;
      headerRows++;
    }
    return { properties, grid, rows, columns: width, contents, complete, headerRows,
      title: attr(child(properties, 'tblCaption')), style: attr(child(properties, 'tblStyle')),
      merges: merges.filter((item) => item.span > 1 || item.rows > 1) };
  }

  function properties(node) {
    return Object.fromEntries(children(node).map((item) => {
      const values = Object.fromEntries(Array.from(item.attributes)
        .filter((entry) => entry.namespaceURI === w).map((entry) => [entry.localName, entry.value]));
      const sub = properties(item);
      return [item.localName, Object.keys(sub).length ? { ...values, ...sub } : Object.keys(values).length ? values : true];
    }));
  }

  function cellFormat(cell) {
    const paragraph = child(cell, 'p');
    return { cell: properties(child(cell, 'tcPr')), paragraph: properties(child(paragraph, 'pPr')),
      runs: children(paragraph, 'r').slice(0, 4).map((run) => properties(child(run, 'rPr'))) };
  }

  function make(owner, name, values = {}, content = []) {
    const node = owner.createElementNS(w, 'w:' + name);
    for (const [key, value] of Object.entries(values)) node.setAttributeNS(w, 'w:' + key, String(value));
    node.append(...content);
    return node;
  }

  function ensure(node, name) {
    const value = child(node, name);
    if (value) return value;
    const item = make(node.ownerDocument, name);
    if (node.localName === 'pPr' && name === 'rPr') node.insertBefore(item, child(node, 'sectPr') ?? child(node, 'pPrChange') ?? null);
    else node.prepend(item);
    return item;
  }

  function set(node, name, data, order) {
    child(node, name)?.remove();
    if (data === null) return;
    const position = order.indexOf(name);
    const before = children(node).find((element) => order.indexOf(element.localName) > position);
    node.insertBefore(make(node.ownerDocument, name, data), before ?? null);
  }

  const tableOrder = ['tblStyle', 'tblpPr', 'tblOverlap', 'bidiVisual', 'tblStyleRowBandSize', 'tblStyleColBandSize',
    'tblW', 'jc', 'tblCellSpacing', 'tblInd', 'tblBorders', 'shd', 'tblLayout', 'tblCellMar', 'tblLook', 'tblCaption', 'tblDescription'];
  const rowOrder = ['cnfStyle', 'divId', 'gridBefore', 'gridAfter', 'wBefore', 'wAfter', 'cantSplit', 'trHeight', 'tblHeader', 'tblCellSpacing', 'jc'];
  const cellOrder = ['cnfStyle', 'tcW', 'gridSpan', 'hMerge', 'vMerge', 'tcBorders', 'shd', 'noWrap',
    'tcMar', 'textDirection', 'tcFitText', 'vAlign', 'hideMark'];
  const paragraphOrder = ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'widowControl', 'numPr', 'pBdr', 'shd',
    'tabs', 'spacing', 'ind', 'contextualSpacing', 'jc', 'outlineLvl', 'rPr', 'sectPr'];
  const runOrder = ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'strike', 'color', 'sz', 'szCs', 'u'];

  function textNodes(owner, value) {
    if (/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/u.test(value)) throw new StructureError('Text contains unsupported control characters.');
    return value.split(/(\r\n|\r|\n|\t)/).filter(Boolean).map((part) => {
      if (/^[\r\n]/.test(part)) return make(owner, 'br');
      if (part === '\t') return make(owner, 'tab');
      const text = make(owner, 't');
      text.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
      text.textContent = part;
      return text;
    });
  }

  function writeText(cell, value) {
    const paragraphs = children(cell, 'p');
    if (!paragraphs.length || children(cell).some((item) => !['tcPr', 'p'].includes(item.localName))
        || paragraphs.some((p) => children(p).some((item) => !['pPr', 'r'].includes(item.localName))
          || children(p, 'r').some((run) => children(run).some((item) => !['rPr', 't', 'tab', 'br', 'cr'].includes(item.localName))))) {
      throw new StructureError('The target cell contains rich objects or fields. Change those in Word.');
    }
    const p = paragraphs[0];
    const run = child(p, 'r') ?? p.appendChild(make(cell.ownerDocument, 'r'));
    for (const item of children(run)) if (item.localName !== 'rPr') item.remove();
    for (const other of children(p, 'r')) if (other !== run) other.remove();
    for (const other of paragraphs.slice(1)) other.remove();
    run.append(...textNodes(cell.ownerDocument, value));
  }

  const align = (value) => ({ Left: 'left', Centered: 'center', Right: 'right', Justified: 'both' })[value];

  function formatCell(cell, change) {
    if (change.shading !== undefined) set(ensure(cell, 'tcPr'), 'shd', { val: 'clear', color: 'auto', fill: change.shading.slice(1) }, cellOrder);
    for (const paragraph of children(cell, 'p')) {
      if (change.alignment) set(ensure(paragraph, 'pPr'), 'jc', { val: align(change.alignment) }, paragraphOrder);
      if (!change.font) continue;
      for (const run of [paragraph, ...elements(paragraph, 'r')]) {
        const props = run === paragraph ? ensure(ensure(paragraph, 'pPr'), 'rPr') : ensure(run, 'rPr');
        for (const [key, value] of Object.entries(change.font)) {
          const map = { bold: 'b', italic: 'i', strikethrough: 'strike', underline: 'u', name: 'rFonts', size: 'sz', color: 'color' };
          const data = key === 'name' ? { ascii: value, hAnsi: value }
            : { val: key === 'size' ? Math.round(value * 2) : key === 'color' ? value.slice(1)
              : key === 'underline' ? (value ? 'single' : 'none') : Number(value) };
          set(props, map[key], data, runOrder);
        }
      }
    }
  }

  function applyFormat(table, layout, format) {
    const props = ensure(table, 'tblPr');
    if (format.title !== undefined) set(props, 'tblCaption', { val: format.title }, tableOrder);
    if (format.style !== undefined) set(props, 'tblStyle', { val: format.style }, tableOrder);
    if (format.alignment) set(props, 'jc', { val: align(format.alignment) }, tableOrder);
    if (format.header_rows !== undefined) layout.rows.forEach((row, i) => {
      if (i < format.header_rows || child(row, 'trPr')) set(ensure(row, 'trPr'), 'tblHeader', i < format.header_rows ? { val: 1 } : null, rowOrder);
    });
    if (format.banded_rows !== undefined || format.total_row !== undefined || format.header_rows !== undefined) {
      const look = child(props, 'tblLook');
      const data = Object.fromEntries(Array.from(look?.attributes ?? [])
        .filter((entry) => entry.namespaceURI === w).map((entry) => [entry.localName, entry.value]));
      let bits = parseInt(data.val ?? '0000', 16) || 0;
      for (const [key, value, mask] of [['noHBand', format.banded_rows === undefined ? undefined : !format.banded_rows, 0x200],
        ['lastRow', format.total_row, 0x40], ['firstRow', format.header_rows === undefined ? undefined : format.header_rows > 0, 0x20]]) {
        if (value === undefined) continue;
        data[key] = Number(value);
        bits = value ? bits | mask : bits & ~mask;
      }
      data.val = bits.toString(16).padStart(4, '0');
      set(props, 'tblLook', data, tableOrder);
    }
    if (!format.column_widths) return;
    if (format.column_widths.length !== layout.grid.length) throw new StructureError('Supply one width per grid column.');
    set(props, 'tblLayout', { type: 'fixed' }, tableOrder);
    layout.grid.forEach((col, i) => col.setAttributeNS(w, 'w:w', Math.round(format.column_widths[i] * 20)));
    for (const row of layout.contents) for (const item of row) {
      const width = format.column_widths.slice(item.column, item.column + item.span).reduce((sum, value) => sum + value, 0);
      set(ensure(item.cell, 'tcPr'), 'tcW', { type: 'dxa', w: Math.round(width * 20) }, cellOrder);
    }
  }

  function newCell(owner, value, original, width) {
    const p = child(original, 'p');
    const tcProps = child(original, 'tcPr')?.cloneNode(true) ?? make(owner, 'tcPr', {});
    for (const type of ['gridSpan', 'vMerge', 'hMerge', 'cnfStyle', 'tcPrChange']) child(tcProps, type)?.remove();
    if (width) set(tcProps, 'tcW', { type: 'dxa', w: width }, cellOrder);
    const pProps = child(p, 'pPr')?.cloneNode(true) ?? make(owner, 'pPr');
    for (const type of ['sectPr', 'pPrChange', 'numPr']) child(pProps, type)?.remove();
    const rProps = child(child(p, 'r'), 'rPr')?.cloneNode(true);
    if (rProps) child(rProps, 'rPrChange')?.remove();
    return make(owner, 'tc', {}, [owner.importNode(tcProps, true), make(owner, 'p', {}, [
      owner.importNode(pProps, true), make(owner, 'r', {}, [...(rProps ? [owner.importNode(rProps, true)] : []), ...textNodes(owner, value)]),
    ])]);
  }

  function resize(table, layout, args) {
    if (!layout.complete) throw new StructureError('This table grid cannot be resized safely.');
    const rows = args.action.endsWith('_rows');
    const size = rows ? layout.rows.length : layout.columns;
    const limit = args.index + args.count;
    if (args.action.startsWith('delete_')) {
      if (args.index < 0 || limit > size || args.count === size) throw new StructureError('Deletion would exceed the table grid.');
      for (const item of layout.merges) {
        const start = rows ? item.row : item.column;
        const end = start + (rows ? item.rows : item.span);
        if (start < limit && end > args.index && (start < args.index || end > limit)) {
          throw new StructureError('Deletion would cut through a merged cell. Select the entire merge.');
        }
      }
      if (rows) layout.rows.slice(args.index, limit).forEach((row) => row.remove());
      else {
        layout.grid.slice(args.index, limit).forEach((item) => item.remove());
        for (const row of layout.contents) for (const item of row) {
          if (item.column >= args.index && item.column < limit) item.cell.remove();
        }
      }
      return;
    }
    const owner = table.ownerDocument;
    const start = args.where === 'start';
    if (rows) {
      const template = start ? 0 : layout.rows.length - 1;
      const before = start ? layout.rows[0] : null;
      for (let i = 0; i < args.count; i++) {
        const cells = layout.grid.map((column, j) => newCell(owner, args.values?.[i][j] ?? '',
          layout.contents[template].find((item) => item.column <= j && item.column + item.span > j)?.cell,
          number(column, 'w')));
        table.insertBefore(make(owner, 'tr', {}, cells), before);
      }
      if (start && layout.headerRows) applyFormat(table, tableLayout(table), { header_rows: layout.headerRows + args.count });
    } else {
      if (layout.columns + args.count > 63) throw new StructureError('Word tables may have at most 63 columns.');
      const grid = child(table, 'tblGrid');
      const template = start ? layout.grid[0] : layout.grid.at(-1);
      const width = number(template, 'w');
      for (let i = 0; i < args.count; i++) grid.insertBefore(template.cloneNode(true), start ? template : null);
      layout.rows.forEach((row, i) => {
        const template = start ? layout.contents[i][0].cell : layout.contents[i].at(-1).cell;
        for (let j = 0; j < args.count; j++) row.insertBefore(newCell(owner, args.values?.[i][j] ?? '', template, width), start ? template : null);
      });
    }
  }

  function buildTable(owner, values, format, template) {
    const columns = values[0].length;
    const sample = template ? tableLayout(template) : null;
    const templateGrid = children(child(template, 'tblGrid'), 'gridCol');
    const templateProps = child(template, 'tblPr');
    const props = templateProps ? owner.importNode(templateProps, true) : make(owner, 'tblPr', {}, [
      make(owner, 'tblStyle', { val: 'TableGrid' }), make(owner, 'tblW', { type: 'auto', w: 0 }),
    ]);
    for (const name of ['tblCaption', 'tblDescription', 'tblpPr', 'tblPrChange']) child(props, name)?.remove();
    const widths = Array.from({ length: columns }, (_, i) =>
      templateGrid.length === columns ? number(templateGrid[i], 'w', 900) : Math.floor(8500 / columns));
    const table = make(owner, 'tbl', {}, [props, make(owner, 'tblGrid', {}, widths.map((width) => make(owner, 'gridCol', { w: width }))),
      ...values.map((row, rowIndex) => make(owner, 'tr', {}, row.map((value, column) => {
        const modelRow = sample?.contents[Math.min(rowIndex, sample.rows.length - 1)];
        const model = modelRow?.find((item) => item.column <= column && item.column + item.span > column);
        return newCell(owner, value, (model?.anchor ?? model)?.cell, widths[column]);
      })))]);
    applyFormat(table, tableLayout(table), { ...(sample && { header_rows: Math.min(sample.headerRows, values.length) }), ...format });
    return table;
  }

  function httpUrl(value) {
    let url;
    try { url = new URL(/^www\./i.test(value) ? 'https://' + value : value); } catch { /* Report a user-correctable error below. */ }
    if (!url || !['https:', 'http:'].includes(url.protocol) || url.username || url.password) {
      throw new StructureError('Links must use HTTP or HTTPS without credentials.');
    }
    return url.href;
  }

  function packageFragment(build, source) {
    const template = '<pkg:package xmlns:pkg="' + pkg + '">'
      + '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">'
      + '<pkg:xmlData><Relationships xmlns="' + rels + '"><Relationship Id="rId1" Type="' + rel
      + '/officeDocument" Target="word/document.xml"/></Relationships></pkg:xmlData></pkg:part>'
      + '<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">'
      + '<pkg:xmlData><w:document xmlns:w="' + w + '" xmlns:r="' + rel + '"><w:body/></w:document></pkg:xmlData></pkg:part>'
      + '<pkg:part pkg:name="/word/_rels/document.xml.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">'
      + '<pkg:xmlData><Relationships xmlns="' + rels + '"/></pkg:xmlData></pkg:part></pkg:package>';
    const { xml, body, parts } = parse(template);
    const relationships = parts[2].getElementsByTagNameNS(rels, 'Relationships')[0];
    const stylesPart = xml.createElementNS(pkg, 'pkg:part');
    stylesPart.setAttributeNS(pkg, 'pkg:name', '/word/styles.xml');
    stylesPart.setAttributeNS(pkg, 'pkg:contentType', 'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml');
    const stylesData = xml.createElementNS(pkg, 'pkg:xmlData');
    const existing = source?.parts.find((part) => part.getAttributeNS(pkg, 'name') === '/word/styles.xml');
    const originalStyles = existing ? elements(existing, 'styles')[0] : null;
    const styles = originalStyles ? xml.importNode(originalStyles, true) : make(xml, 'styles');
    const defined = new Set(children(styles, 'style').map((item) => attr(item, 'styleId')));
    const addStyle = (id, name, type, content = []) => {
      if (!defined.has(id)) styles.append(make(xml, 'style', { type, styleId: id }, [make(xml, 'name', { val: name }), ...content]));
    };
    for (let n = 1; n <= 9; n++) addStyle('Heading' + n, 'heading ' + n, 'paragraph', [
      make(xml, 'basedOn', { val: 'Normal' }), make(xml, 'next', { val: 'Normal' }), make(xml, 'qFormat'),
      make(xml, 'pPr', {}, [make(xml, 'keepNext'), make(xml, 'outlineLvl', { val: n - 1 })]),
    ]);
    addStyle('Caption', 'caption', 'paragraph', [make(xml, 'basedOn', { val: 'Normal' }), make(xml, 'qFormat')]);
    addStyle('TableGrid', 'Table Grid', 'table', [make(xml, 'basedOn', { val: 'TableNormal' })]);
    addStyle('Hyperlink', 'Hyperlink', 'character', [make(xml, 'rPr', {}, [make(xml, 'u', { val: 'single' })])]);
    stylesData.append(styles);
    stylesPart.append(stylesData);
    xml.documentElement.append(stylesPart);
    const stylesLink = xml.createElementNS(rels, 'Relationship');
    stylesLink.setAttribute('Id', 'rIdStyles');
    stylesLink.setAttribute('Type', rel + '/styles');
    stylesLink.setAttribute('Target', 'styles.xml');
    relationships.append(stylesLink);
    let nextLink = 1;
    const hyperlink = (text, target) => {
      const id = 'rId' + nextLink++;
      const relationship = xml.createElementNS(rels, 'Relationship');
      for (const [key, value] of Object.entries({ Id: id, Type: rel + '/hyperlink', Target: httpUrl(target), TargetMode: 'External' })) {
        relationship.setAttribute(key, value);
      }
      relationships.append(relationship);
      const result = make(xml, 'hyperlink', {}, [make(xml, 'r', {}, [
        make(xml, 'rPr', {}, [make(xml, 'rStyle', { val: 'Hyperlink' })]), ...textNodes(xml, text),
      ])]);
      result.setAttributeNS(rel, 'r:id', id);
      return result;
    };
    build(xml, body, hyperlink);
    return new XMLSerializer().serializeToString(xml);
  }

  function caption(owner, title, sequence) {
    if (!/^\p{L}[\p{L}\p{N}_. -]{0,39}$/u.test(sequence)) throw new StructureError('Supply a supported table caption sequence label.');
    const short = /^lent\.?$/iu.test(sequence);
    return make(owner, 'p', {}, [
      make(owner, 'pPr', {}, [make(owner, 'pStyle', { val: 'Caption' }), make(owner, 'keepNext')]),
      ...(short ? [] : [make(owner, 'r', {}, textNodes(owner, sequence + ' '))]),
      make(owner, 'fldSimple', { instr: ' SEQ "' + sequence + '" \\* ARABIC ', dirty: 'true' },
        [make(owner, 'r', {}, textNodes(owner, '0'))]),
      make(owner, 'r', {}, textNodes(owner, (short ? ' ' + sequence.replace(/\.?$/, '.') + ' ' : '. ') + title)),
    ]);
  }

  function fragmentSummary(source) {
    const data = parse(source);
    const documentRelationships = data.parts.find((part) => part.getAttributeNS(pkg, 'name') === '/word/_rels/document.xml.rels');
    const relationships = new Map(Array.from(documentRelationships?.getElementsByTagNameNS(rels, 'Relationship') ?? [])
      .map((item) => [item.getAttribute('Id'), item.getAttribute('Target')]));
    const allTables = children(data.body, 'tbl');
    const allLinks = elements(data.body, 'hyperlink');
    return {
      tableCount: allTables.length, linkCount: allLinks.length,
      headings: children(data.body, 'p').flatMap((paragraph) => {
        const props = child(paragraph, 'pPr');
        const style = /^Heading([1-9])$/i.exec(attr(child(props, 'pStyle')) ?? '');
        const level = style ? Number(style[1]) : number(child(props, 'outlineLvl'), 'val', 9) + 1;
        return level >= 1 && level <= 9 ? [{ level, text: getText(paragraph).slice(0, 256) }] : [];
      }).slice(0, 16),
      tables: allTables.slice(0, 8).map((table) => {
        const layout = tableLayout(table);
        const previous = table.previousElementSibling;
        return { rows: layout.rows.length, columns: layout.columns,
          title: layout.title, caption: previous?.localName === 'p' && (/^caption/i.test(attr(child(child(previous, 'pPr'), 'pStyle')) ?? '')
            || elements(previous, 'fldSimple').some((field) => /^\s*SEQ\s/i.test(attr(field, 'instr') ?? ''))
            || elements(previous, 'instrText').some((field) => /^\s*SEQ\s/i.test(field.textContent)))
            ? getText(previous).slice(0, 256) : null,
          values: layout.contents.slice(0, 4).map((cells) => cells.slice(0, 6).map((item) =>
            Array.from(getText(item.cell)).slice(0, 100).join(''))) };
      }),
      links: allLinks.slice(0, 16).map((link) => ({ text: getText(link).slice(0, 200),
        href: relationships.get(link.getAttributeNS(rel, 'id')) ?? attr(link, 'anchor') })),
    };
  }

  return { StructureError, attr, applyFormat, buildTable, canonical, caption, cellFormat, child, children,
    digest, formatCell, fragmentSummary, getText, httpUrl, make, number, packageFragment, parse, properties, resize,
    tableLayout, tableNode, textNodes, writeText };
})();
