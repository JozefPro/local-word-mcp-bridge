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
    const limit = args.context_characters ?? 120;
    if (!page.items.length) return { matchCount: ranges.length, nextOffset: null, matches: [] };
    const paragraphs = body.paragraphs;
    paragraphs.load('items/text');
    const matches = page.items.map((range) => {
      const paragraph = range.paragraphs.getFirst();
      paragraph.load('text');
      const prefix = limit ? paragraph.getRange('Start').expandTo(range.getRange('Start')) : null;
      prefix?.load('text');
      return { paragraph, prefix };
    });
    await context.sync();
    const byText = new Map();
    paragraphs.items.forEach((paragraph, index) => {
      const list = byText.get(paragraph.text) ?? [];
      list.push(index);
      byText.set(paragraph.text, list);
    });
    let needsComparison = false;
    for (const match of matches) {
      match.indices = byText.get(match.paragraph.text) ?? [];
      if (match.indices.length < 2) continue;
      const location = match.paragraph.getRange('Whole');
      match.comparisons = match.indices.map((index) => location.compareLocationWith(paragraphs.items[index].getRange('Whole')));
      needsComparison = true;
    }
    if (needsComparison) await context.sync();
    return {
      matchCount: ranges.length, nextOffset: page.nextOffset,
      matches: matches.map(({ paragraph, prefix, indices, comparisons }, i) => {
        const candidate = comparisons ? comparisons.findIndex((comparison) => comparison.value.toLowerCase() === 'equal') : 0;
        const center = prefix ? Array.from(prefix.text).length : 0;
        const offset = Math.max(0, center - Math.floor(limit / 2));
        return { occurrence: page.start + i, paragraphIndex: indices[candidate] ?? null, text: page.items[i].text,
          ...(limit > 0 && { paragraphExcerpt: excerpt(paragraph.text, offset, limit).text, excerptOffset: offset }) };
      }),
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
    const story = body.getOoxml();
    await context.sync();
    const page = paginate(tables.items, args);
    const nodes = wordStructure.children(wordStructure.parse(story.value).body, 'tbl');
    if (nodes.length === tables.items.length) {
      return { tableCount: nodes.length, nextOffset: page.nextOffset, tables: page.items.map((_, i) => {
        const index = page.start + i;
        const node = nodes[index];
        const layout = wordStructure.tableLayout(node);
        const previous = node.previousElementSibling;
        const style = wordStructure.attr(wordStructure.child(wordStructure.child(previous, 'pPr'), 'pStyle'));
        return { index, rows: layout.rows.length, columns: layout.columns, title: layout.title,
          caption: style === 'Caption' ? wordStructure.getText(previous).slice(0, 256) : null,
          merged: layout.merges.length > 0, headerRows: layout.headerRows, style: layout.style };
      }) };
    }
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

  function sameRevision(actual, expected) {
    if (actual !== expected) throw new TargetError('The target changed since it was read. Read it again before writing.');
  }

  const tableValues = (args) => args.headers ? [args.headers, ...args.values] : args.values;
  const tableFormat = (args) => ({
    ...((args.header_rows !== undefined || args.headers) && { header_rows: args.header_rows ?? 1 }),
    ...(args.caption && { title: args.caption }),
    ...args.format,
  });

  async function tableState(context, body, index) {
    const tables = body.tables;
    tables.load('items');
    const story = body.getOoxml();
    await context.sync();
    const table = tables.items[index];
    if (!table) throw new TargetError('The requested table does not exist. List tables first.');
    const range = table.getRange('Whole');
    const xml = range.getOoxml();
    await context.sync();
    const data = wordStructure.tableNode(xml.value);
    const layout = wordStructure.tableLayout(data.table);
    const storyBlocks = wordStructure.children(wordStructure.parse(story.value).body);
    const storyTables = storyBlocks.filter((item) => item.localName === 'tbl');
    const anchor = storyTables.length === tables.items.length ? storyTables[index] : null;
    const previous = anchor?.previousElementSibling;
    const next = anchor?.nextElementSibling;
    const label = (item) => item?.localName === 'p' ? wordStructure.getText(item).trim() : '';
    const style = (item) => wordStructure.attr(wordStructure.child(wordStructure.child(item, 'pPr'), 'pStyle'));
    const heading = anchor ? storyBlocks.slice(0, storyBlocks.indexOf(anchor)).reverse()
      .find((item) => item.localName === 'p' && /^heading[1-9]$/i.test(style(item) ?? '')) : null;
    const caption = previous?.localName === 'p' && (/^caption$/i.test(style(previous) ?? '') || /^\s*(?:\d+\s+)?(?:lent(?:el[ėe])?|table)(?:[.\s]|$)/iu.test(label(previous)))
      ? label(previous).slice(0, 256) : null;
    const location = { tableIndex: index, caption,
      heading: label(heading).slice(0, 256) || null, previousParagraph: label(previous).slice(0, 160) || null };
    const revision = await wordStructure.digest(data, data.table, [index, tables.items.length, label(previous), label(next), label(heading)]);
    return { table, range, data, layout, location, revision };
  }

  function tableWindow(layout, args) {
    const startRow = args.row_offset ?? 0;
    const startColumn = args.column_offset ?? 0;
    const rows = layout.rows.length, columns = layout.columns;
    const endRow = Math.min(rows, startRow + (args.row_limit ?? 5));
    const endColumn = Math.min(columns, startColumn + (args.column_limit ?? 6));
    if (startRow >= rows || startColumn >= columns) throw new TargetError('The requested window starts outside the table.');
    return {
      rowCount: rows, columnCount: columns, headerRows: layout.headerRows, title: layout.title,
      style: layout.style, columnWidths: layout.grid.map((column) => wordStructure.number(column, 'w') / 20),
      rowOffset: startRow, columnOffset: startColumn,
      nextRowOffset: endRow < rows ? endRow : null, nextColumnOffset: endColumn < columns ? endColumn : null,
      merges: layout.merges.filter((item) => item.row < endRow && item.row + item.rows > startRow
        && item.column < endColumn && item.column + item.span > startColumn).slice(0, 100)
        .map((item) => ({ row: item.row, column: item.column, rowSpan: item.rows, columnSpan: item.span })),
      cells: layout.contents.slice(startRow, endRow).map((cells, i) => Array.from({ length: endColumn - startColumn }, (_, j) => {
        const row = startRow + i, column = startColumn + j;
        const item = cells.find((cell) => cell.column <= column && cell.column + cell.span > column);
        if (!item) return null;
        const source = item.anchor ?? item;
        if (row !== source.row || column !== source.column) return { mergedInto: [source.row, source.column] };
        return { ...excerpt(wordStructure.getText(item.cell), args.character_offset, args.character_limit ?? 120),
          ...(args.include_format && { format: wordStructure.cellFormat(item.cell) }) };
      })),
      ...(args.include_format && { format: wordStructure.properties(layout.properties) }),
    };
  }

  async function readTable(context, body, args) {
    const { layout, location, revision } = await tableState(context, body, args.table_index);
    return { ...location, story: args.story ?? 'body', section: args.section ?? null, revision, ...tableWindow(layout, args) };
  }

  async function refreshCaptionFields(context, range) {
    const fields = range.fields;
    fields.load('items/type,items/locked');
    await context.sync();
    for (const field of fields.items) {
      if (!field.locked && field.type.toLowerCase() === 'seq') field.updateResult();
    }
    await context.sync();
  }

  async function insertTable(context, body, args, authorize) {
    let target = body.getRange(args.where === 'start' ? 'Start' : 'End');
    if (args.paragraph_index !== undefined) {
      const paragraph = await paragraphAt(context, body, args.paragraph_index);
      const parent = paragraph.parentTableOrNullObject;
      paragraph.load('text');
      await context.sync();
      if (!parent.isNullObject) throw new TargetError('Choose an anchor paragraph outside a table.');
      if (paragraph.text !== args.expected_paragraph_text) throw new TargetError('The anchor paragraph no longer matches expected_paragraph_text.');
      target = paragraph.getRange(args.where === 'after' ? 'After' : 'Start');
    }
    const template = args.template_table_index === undefined
      ? null : (await tableState(context, body, args.template_table_index)).data;
    if (args.caption) checkWordFields();
    const sequence = args.caption ? await tableSequence(context, context.document.body, args.sequence_label) : null;
    const fragment = wordStructure.packageFragment((owner, fragmentBody) => {
      if (args.caption) fragmentBody.append(wordStructure.caption(owner, args.caption, sequence));
      fragmentBody.append(wordStructure.buildTable(owner, tableValues(args), tableFormat(args), template?.table));
    }, template);
    await authorize();
    const inserted = target.insertOoxml(fragment, 'Start');
    await context.sync();
    if (args.caption) await refreshCaptionFields(context, inserted);
    const actual = inserted.getOoxml();
    await context.sync();
    const outcome = wordStructure.fragmentSummary(actual.value);
    if (outcome.tableCount !== 1 || outcome.tables[0].rows !== tableValues(args).length
        || outcome.tables[0].columns !== args.values[0].length || (args.caption && !outcome.tables[0].caption)) {
      throw new Error('Word did not return the expected inserted table.');
    }
    return { inserted: true, ...outcome.tables[0] };
  }

  async function commitTable(context, body, args, state, authorize, verify) {
    const fresh = await tableState(context, body, args.table_index);
    sameRevision(fresh.revision, args.expected_revision);
    for (const block of wordStructure.children(state.data.body)) if (block !== state.data.table) block.remove();
    await authorize();
    fresh.range.insertOoxml(new XMLSerializer().serializeToString(state.data.xml), 'Replace');
    await context.sync();
    const actual = await tableState(context, body, args.table_index);
    const gridSignature = (layout) => layout.contents.map((row) => row.map((item) => [
      item.column, item.span, item.rows, item.anchor?.row ?? null, wordStructure.getText(item.cell),
    ]));
    if (!verify(actual.layout) || JSON.stringify(gridSignature(wordStructure.tableLayout(state.data.table)))
        !== JSON.stringify(gridSignature(actual.layout))) throw new Error('Word did not confirm the intended table changes.');
    return actual;
  }

  async function updateTable(context, body, args, authorize) {
    const state = await tableState(context, body, args.table_index);
    sameRevision(state.revision, args.expected_revision);
    const { layout, data } = state;
    const changes = args.cells ?? [];
    const format = args.format ?? {};
    if (!layout.complete) throw new TargetError('Word returned an irregular grid that cannot be changed safely.');
    if (format.header_rows > layout.rows.length) throw new TargetError('Header rows cannot exceed the number of rows.');
    const edits = changes.map((change) => {
      const item = layout.contents[change.row]?.find((cell) => cell.column === change.column && !cell.anchor);
      if (!item) throw new TargetError('Use an existing cell or the upper-left anchor of a merge.');
      if (change.expected_text !== undefined && wordStructure.getText(item.cell) !== change.expected_text) {
        throw new TargetError(`Cell (${change.row}, ${change.column}) no longer matches expected_text.`);
      }
      return { item, change };
    });
    wordStructure.applyFormat(data.table, layout, format);
    for (const { item, change } of edits) {
      if (change.text !== undefined) wordStructure.writeText(item.cell, change.text);
      wordStructure.formatCell(item.cell, change);
    }
    const { revision, location, layout: result } = await commitTable(context, body, args, state, authorize, (actual) =>
      actual.rows.length === layout.rows.length && actual.columns === layout.columns && edits.every(({ change }) => {
        const cell = actual.contents[change.row]?.find((item) => item.column === change.column && !item.anchor);
        return cell && (change.text === undefined || wordStructure.getText(cell.cell) === change.text.replace(/\r\n?/g, '\n'));
      }));
    return { ...location, revision, title: result.title, style: result.style, headerRows: result.headerRows,
      cells: edits.map(({ change }) => {
        const item = result.contents[change.row].find((cell) => cell.column === change.column);
        return { row: change.row, column: change.column, ...excerpt(wordStructure.getText(item.cell), 0, 120) };
      }) };
  }

  async function resizeTable(context, body, args, authorize) {
    const state = await tableState(context, body, args.table_index);
    sameRevision(state.revision, args.expected_revision);
    const { data, layout } = state;
    if (layout.rows.length !== args.expected_rows || layout.columns !== args.expected_columns) {
      throw new TargetError('The table dimensions changed. Read the table again before resizing.');
    }
    wordStructure.resize(data.table, layout, args);
    const planned = wordStructure.tableLayout(data.table);
    const result = await commitTable(context, body, args, state, authorize,
      (actual) => actual.rows.length === planned.rows.length && actual.columns === planned.columns);
    const delta = args.action.startsWith('add_') && args.where === 'end' ? args.count : 0;
    const rowOffset = args.action.endsWith('_rows') && delta ? result.layout.rows.length - delta : 0;
    const columnOffset = args.action.endsWith('_columns') && delta ? result.layout.columns - delta : 0;
    return { ...result.location, revision: result.revision, action: args.action,
      ...tableWindow(result.layout, { row_offset: rowOffset, column_offset: columnOffset, row_limit: 2, column_limit: 4 }) };
  }

  async function addTableCaption(context, body, args, authorize) {
    checkWordFields();
    const state = await tableState(context, body, args.table_index);
    sameRevision(state.revision, args.expected_revision);
    if (state.location.caption) throw new TargetError('This table already has a caption.');
    const sequence = await tableSequence(context, context.document.body, args.sequence_label);
    const fragment = wordStructure.packageFragment((owner, contents) =>
      contents.append(wordStructure.caption(owner, args.title, sequence)), state.data);
    await authorize();
    const inserted = state.range.insertOoxml(fragment, 'Before');
    await context.sync();
    await refreshCaptionFields(context, inserted);
    inserted.load('text');
    await context.sync();
    const actual = await tableState(context, body, args.table_index);
    if (!inserted.text.includes(args.title)) throw new Error('Word did not return the inserted caption.');
    return { ...actual.location, revision: actual.revision, caption: inserted.text.trim(), sequenceLabel: sequence };
  }

  function headingMatches(text, label) {
    const value = text.trim().normalize('NFC').toLowerCase();
    const target = label.trim().normalize('NFC').toLowerCase();
    if (/^ld\d+$/u.test(target) && new RegExp('\\(\\s*' + target + '\\s*\\)\\s*[.]?$', 'u').test(value)) return true;
    return !!target && value.startsWith(target) && (!value[target.length] || /[\s.:)–—-]/u.test(value[target.length]));
  }

  async function sectionState(context, body, args) {
    const paragraphs = body.paragraphs;
    paragraphs.load('items/text,items/styleBuiltIn,items/outlineLevel');
    await context.sync();
    const headings = [];
    paragraphs.items.forEach((paragraph, index) => {
      const style = /^heading\s*([1-9])$/i.exec(paragraph.styleBuiltIn ?? '');
      if (/^toc/i.test(paragraph.styleBuiltIn ?? '')) return;
      const level = style ? Number(style[1]) : paragraph.outlineLevel;
      if (level >= 1 && level <= 9 && paragraph.text.trim()) {
        headings.push({ paragraph, index, level, parent: paragraph.parentTableOrNullObject });
      }
    });
    await context.sync();
    const outline = headings.filter(({ parent }) => parent.isNullObject);
    const matches = outline.filter(({ paragraph }) => headingMatches(paragraph.text, args.heading));
    if (matches.length !== 1) throw new TargetError(matches.length
      ? 'More than one real heading matches. Use the complete heading text.' : 'No real Word heading matches the requested title.');
    const start = matches[0];
    const end = outline.find(({ index, level }) => index > start.index && level <= start.level);
    if (args.end_heading && (!end || !headingMatches(end.paragraph.text, args.end_heading))) {
      throw new TargetError('The next peer heading does not match end_heading.');
    }
    const range = start.paragraph.getRange('After').expandTo(end ? end.paragraph.getRange('Start') : body.getRange('End'));
    const xml = range.getOoxml();
    await context.sync();
    const data = wordStructure.parse(xml.value);
    const revision = await wordStructure.digest(data, data.body, [start.paragraph.text, start.level, end?.paragraph.text ?? null, end?.level ?? null]);
    return { range, xml: xml.value, revision, start, end };
  }

  function sectionResult(state) {
    return { heading: state.start.paragraph.text, headingIndex: state.start.index, level: state.start.level,
      nextHeading: state.end?.paragraph.text ?? null, nextHeadingIndex: state.end?.index ?? null,
      revision: state.revision, ...wordStructure.fragmentSummary(state.xml) };
  }

  async function readSection(context, body, args) {
    return sectionResult(await sectionState(context, body, args));
  }

  async function replaceSection(context, body, args, authorize) {
    const state = await sectionState(context, body, args);
    sameRevision(state.revision, args.expected_revision);
    const hasCaptions = args.blocks.some((block) => block.caption);
    if (hasCaptions) checkWordFields();
    const defaultSequence = args.blocks.some((block) => block.caption && !block.sequence_label)
      ? await tableSequence(context, body) : null;
    const fragment = wordStructure.packageFragment((owner, contents, hyperlink) => {
      for (const block of args.blocks) {
        if (block.type === 'table') {
          if (block.caption) contents.append(wordStructure.caption(owner, block.caption, block.sequence_label ?? defaultSequence));
          contents.append(wordStructure.buildTable(owner, tableValues(block), tableFormat(block)));
          continue;
        }
        let formatting = [];
        if (block.type === 'heading') {
          const level = block.level ?? state.start.level + 1;
          if (level <= state.start.level || level > 9) throw new TargetError('Inserted headings must be subordinate to the section heading.');
          formatting = [wordStructure.make(owner, 'pPr', {}, [wordStructure.make(owner, 'pStyle', { val: 'Heading' + level }),
            wordStructure.make(owner, 'outlineLvl', { val: level - 1 })])];
        }
        const run = (text) => wordStructure.make(owner, 'r', {}, wordStructure.textNodes(owner, text));
        contents.append(wordStructure.make(owner, 'p', {}, [...formatting, run(block.text ?? ''),
          ...(block.links ?? []).flatMap((link) => [run(' '), hyperlink(link.text, link.href)])]));
      }
    }, wordStructure.parse(state.xml));
    const planned = wordStructure.fragmentSummary(fragment);
    const fresh = await sectionState(context, body, args);
    sameRevision(fresh.revision, args.expected_revision);
    await authorize();
    const inserted = fresh.range.insertOoxml(fragment, 'Replace');
    await context.sync();
    if (hasCaptions) await refreshCaptionFields(context, inserted);
    const actual = sectionResult(await sectionState(context, body, args));
    if (actual.heading !== state.start.paragraph.text || actual.nextHeading !== (state.end?.paragraph.text ?? null)
        || actual.tableCount !== planned.tableCount || actual.linkCount !== planned.linkCount
        || JSON.stringify(actual.headings) !== JSON.stringify(planned.headings)
        || actual.tables.some(({ values, caption }, i) => JSON.stringify(values) !== JSON.stringify(planned.tables[i]?.values)
          || (planned.tables[i]?.caption && !caption))
        || actual.links.some(({ href }, i) => href !== planned.links[i]?.href)) {
      throw new Error('Word did not confirm the complete section replacement.');
    }
    return actual;
  }

  async function insertLink(context, body, args, authorize) {
    const href = wordStructure.httpUrl(args.href);
    const paragraph = await paragraphAt(context, body, args.paragraph_index);
    paragraph.load('text');
    await context.sync();
    if (paragraph.text !== args.expected_paragraph_text) throw new TargetError('The paragraph no longer matches expected_paragraph_text.');
    await authorize();
    const tail = paragraph.getRange('Content').getRange('End');
    const space = tail.insertText(' ', 'End');
    const link = space.getRange('End').insertText(args.text, 'End');
    link.hyperlink = href;
    link.load('text,hyperlink');
    await context.sync();
    if (link.text !== args.text || !link.hyperlink) throw new Error('Word did not confirm the hyperlink.');
    return { paragraphIndex: args.paragraph_index, text: link.text, href: link.hyperlink };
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
    if (floating) return { picture: pictureDetails(picture, true) };
    const pictures = body.inlinePictures;
    pictures.load('items');
    await context.sync();
    const inserted = picture.getRange('Whole');
    const parts = pictures.items.map((item) => inserted.compareLocationWith(item.getRange('Whole')));
    await context.sync();
    const insertedIndex = parts.findIndex((part) => part.value.toLowerCase() === 'equal');
    if (insertedIndex < 0) throw new Error('Word did not return the inserted picture index.');
    return { picture: pictureDetails(picture, false, insertedIndex) };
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

  const isTableSequence = (sequence) => /^(?:lent(?:el[ėe])?|table)(?:[.\s_-]|$)/iu.test(sequence ?? '');

  async function tableSequence(context, body, explicit) {
    if (explicit) return explicit;
    const fields = await loadFields(context, body);
    const candidates = [...new Set(fields.map(figureSequence).filter(isTableSequence))];
    if (candidates.length > 1) throw new TargetError('Several table caption sequences exist. Supply sequence_label.');
    return candidates[0] ?? 'Lentelė';
  }

  function sequenceName(field) {
    if (field.type.toLowerCase() !== 'seq') return null;
    const match = field.code.match(/^\s*SEQ\s+(?:"([^"]+)"|([^\s\\]+))/i);
    return (match?.[1] ?? match?.[2])?.toLowerCase() ?? null;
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
    const sequences = new Set();
    let locked = 0;
    for (const field of fields) {
      if (field.type.toLowerCase() !== 'toc') continue;
      const sequence = figureSequence(field);
      const isTable = isTableSequence(sequence);
      if (sequence ? kind === 'contents' || !same(sequence)
          || (!label && ((kind === 'figures' && isTable) || (kind === 'tables' && !isTable)))
        : kind === 'figures' || kind === 'tables') continue;
      if (field.locked) {
        locked++;
      } else {
        (sequence ? figures : contents).push(field);
        if (sequence) sequences.add(sequence.toLowerCase());
      }
    }
    if (contents.length + figures.length === 0) {
      throw new TargetError(locked
        ? 'The matching automatic reference fields are locked.'
        : 'Word found no matching automatic contents or caption list fields.');
    }
    const references = [];
    if (figures.length) {
      for (const field of fields) {
        const bookmark = field.type.toLowerCase() === 'ref' && /^\s*REF\s+(CodexFig[0-9a-f]{24})(?:\s|$)/i.exec(field.code);
        if (!field.locked && bookmark) {
          references.push({ field, target: context.document.getBookmarkRangeOrNullObject(bookmark[1]) });
        }
      }
      if (references.length) {
        await context.sync();
        for (const item of references) if (!item.target.isNullObject) {
          item.fields = item.target.fields;
          item.fields.load('items/type,items/code');
        }
        await context.sync();
      }
    }
    await authorize();
    if (figures.length) {
      for (const field of fields) {
        if (!field.locked && sequences.has(sequenceName(field))) field.updateResult();
      }
      await context.sync();
      for (const item of references) {
        if (item.fields?.items.some((field) => sequences.has(sequenceName(field)))) item.field.updateResult();
      }
      await context.sync();
    }
    for (const field of [...contents, ...figures]) field.updateResult();
    await context.sync();
    const tableListsUpdated = figures.filter((field) => isTableSequence(figureSequence(field))).length;
    return { contentsUpdated: contents.length, figureListsUpdated: figures.length - tableListsUpdated, tableListsUpdated, locked };
  }

  const tableOperations = {
    word_list_tables: listTables,
    word_read_table: readTable,
    word_insert_table: insertTable,
    word_update_table: updateTable,
    word_resize_table: resizeTable,
    word_add_table_caption: addTableCaption,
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
    word_read_section: readSection,
    word_replace_section: replaceSection,
    word_insert_link: insertLink,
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
        if (error instanceof TargetError || error instanceof wordStructure.StructureError) return { operationError: error.message };
        throw error;
      }
    },
  };
})();
