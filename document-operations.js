'use strict';

const wordDocumentOperations = (() => {
  class TargetError extends Error {}
  const inlineFields = 'width,height,altTextDescription,altTextTitle,lockAspectRatio';
  const floatingFields = 'id,name,width,height,rotation,altTextDescription,lockAspectRatio,textWrap/type';
  const tableFields = 'rowCount,isUniform,headerRowCount,style';

  async function storyBody(context, args) {
    if (args.story !== 'header' && args.story !== 'footer') return context.document.body;
    const sections = context.document.sections;
    sections.load('items');
    await context.sync();
    const section = sections.items[args.section ?? 0];
    if (!section) throw new TargetError('The requested section does not exist.');
    const variant = { primary: 'Primary', first: 'FirstPage', even: 'EvenPages' }[args.variant ?? 'primary'];
    return args.story === 'header' ? section.getHeader(variant) : section.getFooter(variant);
  }

  function paginate(items, args) {
    const start = args.offset ?? 0;
    const end = Math.min(items.length, start + (args.limit ?? 5));
    return { items: items.slice(start, end), start, nextOffset: end < items.length ? end : null };
  }

  function excerpt(text, offset = 0, limit = 800) {
    const characters = Array.from(text);
    const end = offset + limit;
    return {
      text: characters.slice(offset, end).join(''),
      nextCharacterOffset: end < characters.length ? end : null,
    };
  }

  async function readParagraphs(context, body, args) {
    const paragraphs = body.paragraphs;
    paragraphs.load('items');
    await context.sync();
    const page = paginate(paragraphs.items, args);
    for (const paragraph of page.items) paragraph.load('text,style,alignment');
    await context.sync();
    return {
      paragraphCount: paragraphs.items.length,
      nextOffset: page.nextOffset,
      paragraphs: page.items.map((paragraph, i) => ({
        index: page.start + i, style: paragraph.style, alignment: paragraph.alignment,
        ...excerpt(paragraph.text, args.character_offset, args.character_limit),
      })),
    };
  }

  async function paragraphAt(context, body, index) {
    const paragraphs = body.paragraphs;
    paragraphs.load('items');
    await context.sync();
    const paragraph = paragraphs.items[index];
    if (!paragraph) throw new TargetError('The requested paragraph does not exist.');
    return paragraph;
  }

  async function searchRanges(context, body, args) {
    // Word Find gives caret sequences special meanings even with wildcards off.
    const query = args.find.replace(/\^/g, '^^');
    if (query.length > 255) throw new TargetError('This search exceeds Word’s 255-character limit.');
    const results = body.search(query, {
      matchCase: args.match_case ?? true,
      matchWholeWord: args.whole_word ?? false,
      matchWildcards: false,
    });
    results.load('items/text');
    await context.sync();
    const normalize = (value) => args.match_case === false ? value.toLocaleLowerCase() : value;
    return results.items.filter((range) => normalize(range.text) === normalize(args.find));
  }

  function chooseRanges(ranges, args) {
    if (!ranges.length) throw new TargetError('No exact text matches were found.');
    if (args.all) return ranges;
    if (args.occurrence === undefined && ranges.length > 1) {
      throw new TargetError('More than one match. Specify occurrence or all: true.');
    }
    const selected = ranges[args.occurrence ?? 0];
    if (!selected) throw new TargetError('The requested occurrence does not exist.');
    return [selected];
  }

  async function findText(context, body, args) {
    const ranges = await searchRanges(context, body, args);
    const page = paginate(ranges, args);
    const includeContext = args.context_characters !== 0;
    const paragraphs = includeContext ? page.items.map((range) => range.paragraphs.getFirst()) : [];
    if (paragraphs.length) {
      for (const paragraph of paragraphs) paragraph.load('text');
      await context.sync();
    }
    return {
      matchCount: ranges.length, nextOffset: page.nextOffset,
      matches: page.items.map((range, i) => ({
        occurrence: page.start + i, text: range.text,
        ...(includeContext && { paragraphExcerpt: excerpt(paragraphs[i].text, 0, args.context_characters).text }),
      })),
    };
  }

  function setParagraphStyle(paragraph, args) {
    if (args.style !== undefined) paragraph.style = args.style;
    if (args.built_in_style !== undefined) paragraph.styleBuiltIn = args.built_in_style;
    if (args.alignment !== undefined) paragraph.alignment = args.alignment;
  }

  function setFont(font, properties) {
    const { underline, ...other } = properties;
    if (underline !== undefined) other.underline = underline ? 'Single' : 'None';
    font.set(other);
  }

  async function formatText(context, body, args, authorize) {
    const indexed = args.paragraph_index !== undefined;
    const paragraph = indexed ? await paragraphAt(context, body, args.paragraph_index) : null;
    const ranges = indexed ? [paragraph.getRange('Content')] : chooseRanges(await searchRanges(context, body, args), args);
    const hasParagraphFormat = args.style || args.built_in_style || args.alignment;
    const paragraphs = indexed ? [paragraph] : [];
    if (!indexed && hasParagraphFormat) {
      const collections = ranges.map((range) => range.paragraphs);
      for (const collection of collections) collection.load('items');
      await context.sync();
      for (const collection of collections) paragraphs.push(...collection.items);
    }
    await authorize();
    if (hasParagraphFormat) {
      for (const item of paragraphs) setParagraphStyle(item, args);
    }
    if (args.font) {
      for (const range of ranges) setFont(range.font, args.font);
    }
    await context.sync();
    return { formattedRanges: ranges.length };
  }

  async function listTables(context, body, args) {
    const tables = body.tables;
    tables.load('items');
    await context.sync();
    const page = paginate(tables.items, args);
    for (const table of page.items) table.load(tableFields);
    await context.sync();

    const firstRows = page.items.map((table) => table.isUniform && table.rows.getFirst());
    for (const row of firstRows) if (row) row.load('cellCount');
    if (firstRows.some(Boolean)) await context.sync();
    return {
      tableCount: tables.items.length, nextOffset: page.nextOffset,
      tables: page.items.map((table, i) => ({
        index: page.start + i, rows: table.rowCount, columns: firstRows[i] ? firstRows[i].cellCount : null,
        uniform: table.isUniform, headerRows: table.headerRowCount, style: table.style,
      })),
    };
  }

  async function rectangularTable(context, body, tableIndex) {
    const tables = body.tables;
    tables.load('items');
    await context.sync();
    const table = tables.items[tableIndex];
    if (!table) throw new TargetError('The requested table does not exist. List tables first.');
    table.load(tableFields);
    await context.sync();
    if (!table.isUniform) throw new TargetError('The requested table has a nonuniform grid. Use a table with uniform rows and columns.');
    const firstRow = table.rows.getFirst();
    firstRow.load('cellCount');
    await context.sync();
    return { table, rows: table.rowCount, columns: firstRow.cellCount };
  }

  async function readTable(context, body, args) {
    const { table, rows, columns } = await rectangularTable(context, body, args.table_index);
    const startRow = args.row_offset ?? 0;
    const startColumn = args.column_offset ?? 0;
    const endRow = Math.min(rows, startRow + (args.row_limit ?? 5));
    const endColumn = Math.min(columns, startColumn + (args.column_limit ?? 6));
    if (startRow >= rows || startColumn >= columns) throw new TargetError('The requested window starts outside the table.');

    const window = [];
    for (let row = startRow; row < endRow; row++) {
      const cells = [];
      for (let column = startColumn; column < endColumn; column++) {
        const cell = table.getCell(row, column);
        cell.load('value');
        cells.push(cell);
      }
      window.push(cells);
    }
    await context.sync();
    return {
      tableIndex: args.table_index, rowCount: rows, columnCount: columns,
      headerRows: table.headerRowCount, style: table.style,
      rowOffset: startRow, columnOffset: startColumn,
      nextRowOffset: endRow < rows ? endRow : null,
      nextColumnOffset: endColumn < columns ? endColumn : null,
      cells: window.map((row) => row.map((cell) => excerpt(cell.value, args.character_offset, args.character_limit ?? 160))),
    };
  }

  async function insertTable(context, body, args, authorize) {
    let target = body;
    if (args.paragraph_index !== undefined) {
      const paragraph = await paragraphAt(context, body, args.paragraph_index);
      const parent = paragraph.parentTableOrNullObject;
      if (args.expected_paragraph_text !== undefined) paragraph.load('text');
      await context.sync();
      if (!parent.isNullObject) throw new TargetError('Choose an anchor paragraph outside a table.');
      if (args.expected_paragraph_text !== undefined && paragraph.text !== args.expected_paragraph_text) {
        throw new TargetError('The anchor paragraph no longer matches expected_paragraph_text.');
      }
      target = paragraph.getRange();
    }
    const rows = args.values.length;
    const columns = args.values[0].length;
    await authorize();
    const table = target.insertTable(rows, columns, args.where, args.values);
    if (args.header_rows !== undefined) table.headerRowCount = args.header_rows;
    await context.sync();
    return { inserted: true, rows, columns };
  }

  async function updateTable(context, body, args, authorize) {
    const { table, rows, columns } = await rectangularTable(context, body, args.table_index);
    const changes = args.cells ?? [];
    const format = args.format ?? {};
    if (format.header_rows > rows) throw new TargetError('Header rows cannot exceed the number of rows.');
    if (changes.some(({ row, column }) => row >= rows || column >= columns)) {
      throw new TargetError('A requested cell is outside the table.');
    }
    const targets = changes.map(({ row, column }) => table.getCell(row, column));
    for (const [i, change] of changes.entries()) {
      if (change.expected_text !== undefined) targets[i].load('value');
    }
    if (changes.some(({ expected_text }) => expected_text !== undefined)) await context.sync();
    for (const [i, change] of changes.entries()) {
      if (change.expected_text !== undefined && change.expected_text !== targets[i].value) {
        throw new TargetError(`Cell (${change.row}, ${change.column}) no longer matches expected_text.`);
      }
    }

    await authorize();
    if (format.style !== undefined) table.style = format.style;
    if (format.header_rows !== undefined) table.headerRowCount = format.header_rows;
    if (format.banded_rows !== undefined) table.styleBandedRows = format.banded_rows;
    if (format.alignment !== undefined) table.alignment = format.alignment;
    for (const [i, change] of changes.entries()) {
      const cell = targets[i];
      if (change.text !== undefined) cell.value = change.text;
      if (change.font) setFont(cell.body.font, change.font);
      if (change.shading !== undefined) cell.shadingColor = change.shading;
      if (change.alignment !== undefined) cell.horizontalAlignment = change.alignment;
    }
    await context.sync();
    return { tableIndex: args.table_index, updatedCells: targets.length, formattedTable: Object.keys(format).length > 0 };
  }

  async function resizeTable(context, body, args, authorize) {
    const { table, rows, columns } = await rectangularTable(context, body, args.table_index);
    if (rows !== args.expected_rows || columns !== args.expected_columns) {
      throw new TargetError('The table dimensions changed. Read the table again before resizing.');
    }
    await authorize();
    switch (args.action) {
      case 'add_rows': table.addRows(args.where, args.count, args.values); break;
      case 'add_columns': table.addColumns(args.where, args.count, args.values); break;
      case 'delete_rows': table.deleteRows(args.index, args.count); break;
      case 'delete_columns': table.deleteColumns(args.index, args.count); break;
    }
    await context.sync();
    return { tableIndex: args.table_index, action: args.action, count: args.count };
  }

  function checkDesktopPictures() {
    if (!Office.context.requirements.isSetSupported('WordApiDesktop', '1.2')) {
      throw new TargetError('Floating pictures require Word desktop with WordApiDesktop 1.2.');
    }
  }

  async function inlinePictureAt(context, body, args) {
    const pictures = body.inlinePictures;
    pictures.load('items');
    await context.sync();
    const picture = pictures.items[args.index];
    if (!picture) throw new TargetError('The requested inline picture does not exist.');
    picture.load(inlineFields);
    await context.sync();
    if (args.expected_alt_text !== undefined && picture.altTextDescription !== args.expected_alt_text) {
      throw new TargetError('The picture alternative text no longer matches.');
    }
    return picture;
  }

  function pictureDetails(picture, floating, index) {
    const identifier = floating
      ? { shapeId: picture.id, name: picture.name, rotation: picture.rotation, wrap: picture.textWrap.type }
      : { index, altTitle: picture.altTextTitle };
    return {
      ...identifier, width: picture.width, height: picture.height,
      altText: picture.altTextDescription, lockAspectRatio: picture.lockAspectRatio,
    };
  }

  async function listPictures(context, body, args) {
    const floating = args.kind === 'floating';
    if (floating) checkDesktopPictures();
    const pictures = floating ? body.shapes.getByTypes(['Picture']) : body.inlinePictures;
    pictures.load('items');
    await context.sync();
    let items = pictures.items;
    if (floating) {
      for (const picture of items) picture.textWrap.load('type');
      await context.sync();
      items = items.filter((picture) => picture.textWrap.type !== 'Inline');
    }
    const page = paginate(items, args);
    for (const picture of page.items) picture.load(floating ? floatingFields : inlineFields);
    await context.sync();
    return {
      kind: floating ? 'floating' : 'inline', pictureCount: items.length, nextOffset: page.nextOffset,
      pictures: page.items.map((picture, i) => pictureDetails(picture, floating, page.start + i)),
    };
  }

  function resizePicture(picture, args) {
    const hasWidth = args.width !== undefined;
    const hasHeight = args.height !== undefined;
    if (hasWidth && hasHeight) picture.lockAspectRatio = false;
    if (hasWidth !== hasHeight) picture.lockAspectRatio = args.lock_aspect_ratio ?? true;
    if (hasWidth) picture.width = args.width;
    if (hasHeight) picture.height = args.height;
    if (args.lock_aspect_ratio !== undefined) picture.lockAspectRatio = args.lock_aspect_ratio;
  }

  async function addPicture(context, body, args, authorize) {
    const floating = args.kind === 'floating';
    if (floating) checkDesktopPictures();
    if (floating && args.alt_title !== undefined) throw new TargetError('Use alt_text for a floating picture.');
    const index = args.paragraph_index;
    const existing = index === undefined ? null : await paragraphAt(context, body, index);
    await authorize();
    const anchor = floating && !existing ? body.insertParagraph('', args.where) : existing;
    let picture;
    if (floating) {
      picture = anchor.insertPictureFromBase64(args.base64);
    } else {
      picture = (existing ? existing.getRange('Content') : body)
        .insertInlinePictureFromBase64(args.base64, args.where);
    }
    if (args.alt_text !== undefined) picture.altTextDescription = args.alt_text;
    if (args.alt_title !== undefined) picture.altTextTitle = args.alt_title;
    resizePicture(picture, args);
    picture.load(floating ? floatingFields : inlineFields);
    await context.sync();
    return { picture: pictureDetails(picture, floating) };
  }

  async function adjustPicture(context, body, args, authorize) {
    const floating = args.shape_id !== undefined;
    let picture;
    if (floating) {
      checkDesktopPictures();
      if (args.alt_title !== undefined) throw new TargetError('Use alt_text for a floating picture.');
      picture = body.shapes.getByIdOrNullObject(args.shape_id);
      picture.load('type,' + floatingFields);
      await context.sync();
      if (picture.isNullObject || picture.type !== 'Picture' || picture.textWrap.type === 'Inline') {
        throw new TargetError('The requested floating picture does not exist.');
      }
      if (args.expected_alt_text !== undefined && picture.altTextDescription !== args.expected_alt_text) {
        throw new TargetError('The picture alternative text no longer matches.');
      }
    } else {
      picture = await inlinePictureAt(context, body, args);
    }
    const previousLock = picture.lockAspectRatio;
    await authorize();
    resizePicture(picture, args);
    if (args.alt_text !== undefined) picture.altTextDescription = args.alt_text;
    if (args.alt_title !== undefined) picture.altTextTitle = args.alt_title;
    if (args.rotation !== undefined) picture.rotation = args.rotation;
    if (args.move_x !== undefined) picture.moveHorizontally(args.move_x);
    if (args.move_y !== undefined) picture.moveVertically(args.move_y);
    if (args.lock_aspect_ratio === undefined && args.width !== undefined && args.height !== undefined) {
      picture.lockAspectRatio = previousLock;
    }
    picture.load(floating ? floatingFields : inlineFields);
    await context.sync();
    return { picture: pictureDetails(picture, floating, args.index) };
  }

  const wordNs = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const drawingNs = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const drawingWordNs = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
  const pictureNs = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
  const relationNs = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const packageNs = 'http://schemas.microsoft.com/office/2006/xmlPackage';
  const cropEdges = { left: 'l', right: 'r', top: 't', bottom: 'b' };

  function parsePicture(ooxml) {
    if (/<!DOCTYPE|<!ENTITY/i.test(ooxml)) throw new TargetError('This picture uses unsupported XML.');
    const xml = new DOMParser().parseFromString(ooxml, 'application/xml');
    const mainPart = Array.from(xml.getElementsByTagNameNS(packageNs, 'part'))
      .find((part) => part.getAttributeNS(packageNs, 'name') === '/word/document.xml');
    const body = (mainPart ?? xml).getElementsByTagNameNS(wordNs, 'body')[0];
    const drawings = body?.getElementsByTagNameNS(wordNs, 'drawing');
    const inline = drawings?.[0]?.getElementsByTagNameNS(drawingWordNs, 'inline');
    const fills = inline?.[0]?.getElementsByTagNameNS(pictureNs, 'blipFill');
    const fill = fills?.[0];
    const blip = fill?.getElementsByTagNameNS(drawingNs, 'blip')[0];
    if (drawings?.length !== 1 || inline?.length !== 1 || fills?.length !== 1
        || !blip?.getAttributeNS(relationNs, 'embed') || blip.hasAttributeNS(relationNs, 'link')
        || body.getElementsByTagNameNS(wordNs, 't').length) {
      throw new TargetError('Word did not return an isolated, embedded inline picture.');
    }
    const source = Array.from(fill.children).find((child) => child.namespaceURI === drawingNs && child.localName === 'srcRect');
    return { xml, fill, blip, source };
  }

  function cropPercent(source, attr) {
    const value = source?.getAttribute(attr) ?? '0';
    return value.endsWith('%') ? Number(value.slice(0, -1)) : Number(value) / 1000;
  }

  async function cropPicture(context, body, args, authorize) {
    const picture = await inlinePictureAt(context, body, args);
    const range = picture.getRange('Whole');
    const original = range.getOoxml();
    await context.sync();
    const { xml, fill, blip, source } = parsePicture(original.value);
    const crop = {};
    const updated = source ?? xml.createElementNS(drawingNs, 'a:srcRect');
    for (const [edge, attribute] of Object.entries(cropEdges)) {
      crop[edge] = args.crop[edge] ?? cropPercent(source, attribute);
      if (!Number.isFinite(crop[edge])) throw new TargetError('Word returned an unsupported crop value.');
      if (args.crop[edge] !== undefined) updated.setAttribute(attribute, String(Math.round(crop[edge] * 1000)));
    }
    if (crop.left + crop.right >= 100 || crop.top + crop.bottom >= 100) {
      throw new TargetError('Opposite crop edges must leave part of the image visible.');
    }
    if (!source) fill.insertBefore(updated, blip.nextSibling);
    await authorize();
    const inserted = range.insertOoxml(new XMLSerializer().serializeToString(xml), 'Replace');
    const result = inserted.getOoxml();
    await context.sync();
    const applied = parsePicture(result.value).source;
    const verified = Object.fromEntries(Object.entries(cropEdges).map(([edge, attr]) => [edge, cropPercent(applied, attr)]));
    if (Object.keys(args.crop).some((edge) => Math.abs(verified[edge] - crop[edge]) > 0.002)) {
      throw new Error('Word did not preserve the requested crop.');
    }
    return { index: args.index, crop: verified };
  }

  function checkWordFields() {
    const required = Office.context.requirements;
    if (!required.isSetSupported('WordApi', '1.5') || !required.isSetSupported('WordApiDesktop', '1.4')) {
      throw new TargetError('These Word fields require a supported version of Word desktop.');
    }
  }

  async function loadFields(context, body) {
    const fields = body.fields;
    fields.load('items/type,items/code,items/locked');
    await context.sync();
    return fields.items;
  }

  function figureSequence(field) {
    if (field.type.toLowerCase() !== 'toc') return null;
    const match = field.code.match(/\\(?:c|a)\s+(?:"([^"]+)"|([^\s\\]+))/i);
    return match ? match[1] ?? match[2] : null;
  }

  async function addFigureCaption(context, body, args, authorize) {
    checkWordFields();
    const anchor = args.index === undefined
      ? await paragraphAt(context, body, args.paragraph_index)
      : (await inlinePictureAt(context, body, args)).paragraph;
    const mainFields = await loadFields(context, context.document.body);
    const label = args.label ?? 'pav.';
    const filters = [...new Set(mainFields.map(figureSequence).filter(Boolean))];
    const matching = filters.find((filter) => filter.toLowerCase() === label.toLowerCase());
    const figureFilters = filters.filter((filter) => /^(?:pav|fig)/i.test(filter));
    const sequence = args.sequence_label ?? matching
      ?? (figureFilters.length === 1 ? figureFilters[0] : label);
    if (!/^\p{L}[\p{L}\p{N}_. -]{0,39}$/u.test(sequence)) {
      throw new TargetError('Specify sequence_label for this document’s figure list.');
    }
    const bookmark = 'CodexFig' + Array.from(crypto.getRandomValues(new Uint8Array(12)),
      (octet) => octet.toString(16).padStart(2, '0')).join('');
    await authorize();
    const caption = anchor.insertParagraph(' ' + label + ' ' + args.title, 'After');
    caption.styleBuiltIn = 'Caption';
    const field = caption.getRange('Content').insertField('Start', 'Seq', '"' + sequence + '" \\* ARABIC');
    await context.sync();
    field.updateResult();
    await context.sync();
    caption.getRange('Content').insertBookmark(bookmark);
    caption.load('text');
    await context.sync();
    return { caption: caption.text, sequenceLabel: sequence, bookmark };
  }

  async function addFigureReference(context, body, args, authorize) {
    checkWordFields();
    const bookmark = context.document.getBookmarkRangeOrNullObject(args.bookmark);
    const paragraph = await paragraphAt(context, body, args.paragraph_index);
    await context.sync();
    if (bookmark.isNullObject) throw new TargetError('The caption bookmark does not exist.');
    await authorize();
    const end = paragraph.getRange('Content').getRange('End');
    const space = end.insertText(' ', 'End');
    const field = space.getRange('End').insertField('End', 'Ref', args.bookmark + ' \\h');
    await context.sync();
    field.updateResult();
    field.result.load('text');
    await context.sync();
    return { reference: field.result.text, bookmark: args.bookmark };
  }

  async function updateReferenceTables(context, body, args, authorize) {
    checkWordFields();
    const fields = await loadFields(context, body);
    const kind = args.kind ?? 'both';
    const label = args.sequence_label?.toLowerCase();
    const same = (candidate) => !label || candidate?.toLowerCase() === label;
    const contents = [];
    const figures = [];
    let locked = 0;
    for (const field of fields) {
      if (field.type.toLowerCase() !== 'toc') continue;
      const sequence = figureSequence(field);
      if (sequence ? kind === 'contents' || !same(sequence) : kind === 'figures') continue;
      if (field.locked) {
        locked++;
      } else {
        (sequence ? figures : contents).push(field);
      }
    }
    if (contents.length + figures.length === 0) {
      throw new TargetError(locked
        ? 'The matching automatic reference fields are locked.'
        : 'Word found no matching automatic contents or caption list fields.');
    }
    await authorize();
    if (figures.length) {
      for (const field of fields) {
        const type = field.type.toLowerCase();
        const sequence = field.code.match(/^\s*SEQ\s+(?:"([^"]+)"|([^\s\\]+))/i);
        if (!field.locked && type === 'seq' && sequence && same(sequence[1] ?? sequence[2])) {
          field.updateResult();
        }
      }
      await context.sync();
      for (const field of fields) {
        if (!field.locked && field.type.toLowerCase() === 'ref' && /^\s*REF\s+CodexFig[0-9a-f]{24}(?:\s|$)/i.test(field.code)) {
          field.updateResult();
        }
      }
      await context.sync();
    }
    for (const field of [...contents, ...figures]) field.updateResult();
    await context.sync();
    return { contentsUpdated: contents.length, figureListsUpdated: figures.length, locked };
  }

  const tableOperations = {
    word_list_tables: listTables,
    word_read_table: readTable,
    word_insert_table: insertTable,
    word_update_table: updateTable,
    word_resize_table: resizeTable,
  };

  const operations = {
    word_read_document: readParagraphs,
    word_find_text: findText,
    async word_replace_text(context, body, args, authorize) {
      const ranges = chooseRanges(await searchRanges(context, body, args), args);
      await authorize();
      for (const range of ranges) {
        if (args.text === '') range.delete();
        else range.insertText(args.text, 'Replace');
      }
      await context.sync();
      return { replaced: ranges.length };
    },
    async word_insert_text(context, body, args, authorize) {
      const base = args.paragraph_index === undefined ? body : await paragraphAt(context, body, args.paragraph_index);
      await authorize();
      const paragraph = base.insertParagraph(args.text, args.where);
      setParagraphStyle(paragraph, args);
      await context.sync();
      return { inserted: true };
    },
    word_format_text: formatText,
    ...tableOperations,
    word_list_images: listPictures,
    word_add_image: addPicture,
    word_adjust_image: adjustPicture,
    word_crop_image: cropPicture,
    word_add_figure_caption: addFigureCaption,
    word_add_figure_reference: addFigureReference,
    word_update_reference_tables: updateReferenceTables,
  };

  return {
    has(name) {
      return Object.hasOwn(operations, name);
    },
    async run(name, args, authorize) {
      try {
        if (Object.hasOwn(tableOperations, name)
            && !Office.context.requirements.isSetSupported('WordApi', '1.3')) {
          throw new TargetError('Word tables require a host supporting WordApi 1.3.');
        }
        return await Word.run(async (context) =>
          operations[name](context, await storyBody(context, args), args, authorize));
      } catch (error) {
        if (error instanceof TargetError) return { operationError: error.message };
        throw error;
      }
    },
  };
})();
