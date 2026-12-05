const text = (maxLength, minLength = 0) => ({ type: 'string', minLength, maxLength });
const array = (items, maxItems) => ({ type: 'array', items, minItems: 1, maxItems });
const integer = (minimum, maximum) => ({ type: 'integer', minimum, maximum });
const number = (minimum, maximum) => ({ type: 'number', minimum, maximum });
const bool = { type: 'boolean' };
const choice = (...values) => ({ enum: values });
const record = (properties, required = []) => ({ type: 'object', properties, required, additionalProperties: false });
const story = {
  story: choice('body', 'header', 'footer'),
  section: integer(0, 10000),
  variant: choice('primary', 'first', 'even'),
};
const page = { offset: integer(0, 1000000), limit: integer(1, 10) };
const search = { find: text(255, 1), match_case: bool, whole_word: bool };
const match = { ...search, occurrence: integer(0, 1000000), all: bool };
const pictureSize = { width: number(1, 2000), height: number(1, 2000), lock_aspect_ratio: bool };
const pictureLabel = { alt_text: text(1024), alt_title: text(256) };
const inlineTarget = { index: integer(0, 1000000), expected_alt_text: text(1024) };
const floatingTarget = { shape_id: integer(0, 2147483647) };
const index = integer(0, 1000000);
const color = text(7, 7);
const alignment = choice('Left', 'Centered', 'Right', 'Justified');
const font = record({
  bold: bool, italic: bool, underline: bool, strikethrough: bool,
  name: text(100, 1), size: number(1, 400), color,
});
const cellText = text(2048);
const tableValues = array(array(cellText, 63), 100);
const revision = text(64, 64);
const tableTarget = { table_index: index, expected_revision: revision };
const cellUpdate = record({
  row: index, column: index, text: cellText, expected_text: text(8192),
  font, shading: color, alignment,
}, ['row', 'column']);
const tableFormat = record({
  style: text(100, 1), title: text(256, 1), header_rows: index, banded_rows: bool, total_row: bool,
  column_widths: array(number(4, 1000), 63),
  alignment: choice('Left', 'Centered', 'Right'),
});
const headingTarget = { heading: text(256, 1), end_heading: text(256, 1) };
const link = record({ text: text(256, 1), href: text(2048, 1) }, ['text', 'href']);
const sectionBlock = record({
  type: choice('heading', 'paragraph', 'table'), text: text(8192), level: integer(2, 9), links: array(link, 12),
  headers: array(cellText, 63), values: tableValues, format: tableFormat, caption: text(256, 1), sequence_label: text(40, 1),
}, ['type']);

function tool(name, description, properties, required, readOnly = false) {
  return {
    name,
    description,
    inputSchema: record({ ...story, ...properties }, required),
    annotations: {
      readOnlyHint: readOnly,
      ...(!readOnly && { destructiveHint: true, idempotentHint: false }),
      openWorldHint: false,
    },
  };
}

export const documentTools = [
  tool('word_read_document', 'Read indexed paragraphs and styles from the paired Word body, table cells, header or footer. Request only the needed page and set character_limit to cap text per paragraph. Use nextCharacterOffset to continue a paragraph.', {
    ...page, character_offset: integer(0, 1000000), character_limit: integer(1, 800),
  }, [], true),
  tool('word_find_text', 'Find literal text. Returns zero-based occurrences and paragraph indices, by default with a short excerpt around the match. Set context_characters to 0 for addresses only.', {
    ...search, ...page, context_characters: integer(0, 800),
  }, ['find'], true),
  tool('word_replace_text', 'Replace literal text in the document body or chosen header/footer with plain text. If more than one match exists, specify a zero-based occurrence or all: true. An empty replacement deletes the matched text.', {
    ...match, text: text(32768),
  }, ['find', 'text']),
  tool('word_insert_text', 'Insert a plain-text paragraph at the start or end of the body/header/footer, or before or after a zero-based paragraph index.', {
    where: choice('start', 'end', 'before', 'after'),
    paragraph_index: integer(0, 1000000),
    text: text(32768, 1),
    style: text(100, 1),
    built_in_style: text(100, 1),
  }, ['where', 'text']),
  tool('word_format_text', 'Apply character formatting or a paragraph style to literal matches or a zero-based paragraph index. Specify one target. For multiple matches supply occurrence or all: true.', {
    ...match,
    paragraph_index: integer(0, 1000000),
    font,
    style: text(100, 1),
    built_in_style: text(100, 1),
    alignment,
  }, []),
  tool('word_list_tables', 'List native Word tables in the paired story, with zero-based indices, row/column counts, header row counts and style. Returns metadata only.', page, [], true),
  tool('word_read_table', 'Read a window of a Word table, including grid merges, actual title, caption, position and a revision for editing. Indices start at zero. Request include_format for direct formatting.', {
    table_index: index, row_offset: index, column_offset: index,
    row_limit: integer(1, 10), column_limit: integer(1, 10),
    character_offset: index, character_limit: integer(1, 256), include_format: bool,
  }, ['table_index'], true),
  tool('word_insert_table', 'Insert an editable Word table. Supply rows and optional separate headers, style ID or template_table_index, and an optional numbered caption. Anchor after a verified paragraph to target a section.', {
    where: choice('start', 'end', 'before', 'after'), paragraph_index: index, expected_paragraph_text: text(8192),
    values: tableValues, headers: array(cellText, 63), header_rows: index, format: tableFormat,
    template_table_index: index, caption: text(256, 1), sequence_label: text(40, 1),
  }, ['where', 'values']),
  tool('word_update_table', 'Update selected cells or layout while preserving the other cells. Supply the revision from word_read_table and use the anchor of a merged cell. expected_text checks the old value.', {
    ...tableTarget, cells: array(cellUpdate, 30), format: tableFormat,
  }, ['table_index', 'expected_revision']),
  tool('word_resize_table', 'Add rows or columns at either edge, or delete a zero-based range. Supply the revision and dimensions from word_read_table. Deletions must preserve or remove entire merged cells.', {
    ...tableTarget, expected_rows: integer(1, 1000000), expected_columns: integer(1, 63),
    action: choice('add_rows', 'add_columns', 'delete_rows', 'delete_columns'),
    count: integer(1, 100), where: choice('start', 'end'), index, values: tableValues,
  }, ['table_index', 'expected_revision', 'expected_rows', 'expected_columns', 'action', 'count']),
  tool('word_read_section', 'Find one real Word heading by title or leading label such as LD2, ignoring TOC entries. Returns its interior bounds, fingerprint, tables and links. Optionally require the next peer heading (e.g. LD3).', headingTarget, ['heading'], true),
  tool('word_replace_section', 'Replace the verified interior of a section in one Word operation. Preserve the opening and next headings. Supply the revision from word_read_section and ordered heading, paragraph and table blocks. Paragraphs may include HTTP(S) links.', {
    ...headingTarget, expected_revision: revision, blocks: array(sectionBlock, 80),
  }, ['heading', 'expected_revision', 'blocks']),
  tool('word_add_table_caption', 'Insert an automatically numbered caption above a table. Supply its current revision. The default sequence is Lentelė.', {
    ...tableTarget, title: text(256, 1), sequence_label: text(40, 1),
  }, ['table_index', 'expected_revision', 'title']),
  tool('word_insert_link', 'Append a clickable HTTP(S) link to a paragraph whose current text is verified. Accepts www.example.org and converts it to HTTPS.', {
    paragraph_index: index, expected_paragraph_text: text(8192), ...link.properties,
  }, ['paragraph_index', 'expected_paragraph_text', 'text', 'href']),
  tool('word_list_images', 'List image identifiers, dimensions in points, and alternative text in the paired document body or chosen header/footer. Use kind: floating to list floating Word desktop pictures.', {
    ...page, kind: choice('inline', 'floating'),
  }, [], true),
  tool('word_add_image', 'Insert a PNG or JPEG at the start, end, or after a paragraph. For local files or saved chat attachments, use the image_id from stage-image (up to 8 MiB). Also accepts base64 (up to 1 MiB). Dimensions are in points. Use kind: floating for Word desktop.', {
    base64: text(1398104, 4),
    image_id: text(48, 48),
    where: choice('start', 'end', 'after'),
    paragraph_index: integer(0, 1000000),
    kind: choice('inline', 'floating'),
    ...pictureSize, ...pictureLabel,
  }, ['where']),
  tool('word_adjust_image', 'Resize an in-line picture by its zero-based index or a floating picture by its shape ID, set alternative text, or move and rotate a floating picture on Word desktop. Dimensions and movement are in points.', {
    ...inlineTarget, ...floatingTarget, ...pictureSize, ...pictureLabel,
    rotation: number(-360, 360), move_x: number(-2000, 2000), move_y: number(-2000, 2000),
  }, []),
  tool('word_crop_image', 'Set the crop of an embedded in-line picture by its zero-based index. Edges are percentages of the original image from 0 to 99, and unspecified edges are kept. Supply zero to reset an edge. The source pixels are preserved.', {
    ...inlineTarget,
    crop: record({ left: number(0, 99), right: number(0, 99), top: number(0, 99), bottom: number(0, 99) }),
  }, ['index', 'crop']),
  tool('word_add_figure_caption', 'Insert a live, numbered Word caption below an inline picture by zero-based index, or below its anchor paragraph by paragraph_index. Lithuanian display format is "3 pav. Title". Defaults to the existing figure-list sequence when uniquely identifiable. Returns a bookmark for cross-references.', {
    ...inlineTarget, paragraph_index: integer(0, 1000000), title: text(256, 1),
    label: text(32, 1), sequence_label: text(40, 1),
  }, ['title']),
  tool('word_add_figure_reference', 'Append a live Word cross-reference to a caption bookmark at the end of the given zero-based paragraph. Use the bookmark returned by word_add_figure_caption.', {
    bookmark: text(40, 1), paragraph_index: integer(0, 1000000),
  }, ['bookmark', 'paragraph_index']),
  tool('word_update_reference_tables', 'Refresh existing automatic contents and caption lists on Word desktop. Use tables for table lists, figures for figure lists, or both for contents and caption lists. sequence_label narrows the captions.', {
    kind: choice('contents', 'figures', 'tables', 'both'), sequence_label: text(40, 1),
  }, []),
];

export const maxStagedImageBytes = 8 * 1024 * 1024;

export function validImageBytes(image, maxSize) {
  const png = image.subarray(0, 8).equals(Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]));
  const jpeg = image.subarray(0, 3).equals(Buffer.from([255, 216, 255]));
  return image.length <= maxSize && (png || jpeg);
}

function validValue(value, schema) {
  if (schema.enum) return schema.enum.includes(value);
  switch (schema.type) {
    case 'string':
      if (typeof value !== 'string' || value.length > schema.maxLength * 2) return false;
      return Array.from(value).length >= schema.minLength && Array.from(value).length <= schema.maxLength;
    case 'object':
      return value !== null && typeof value === 'object' && !Array.isArray(value)
        && schema.required.every((key) => Object.hasOwn(value, key))
        && Object.keys(value).every((key) =>
          Object.hasOwn(schema.properties, key) && validValue(value[key], schema.properties[key]));
    case 'array':
      return Array.isArray(value) && value.length >= schema.minItems && value.length <= schema.maxItems
        && value.every((item) => validValue(item, schema.items));
    case 'integer':
      if (!Number.isInteger(value)) return false;
      // Integers and other numbers share the same bounds.
      // falls through
    case 'number':
      return Number.isFinite(value) && value >= schema.minimum && value <= schema.maximum;
    case 'boolean':
      return typeof value === 'boolean';
    default:
      return false;
  }
}

export function validateDocumentArguments(tool, args) {
  if (!validValue(args, tool.inputSchema)) return 'Invalid arguments for ' + tool.name + '.';
  if (args.all && args.occurrence !== undefined) return 'Choose all matches or one occurrence.';
  if (args.style !== undefined && args.built_in_style !== undefined) return 'Choose a custom style or a built-in style.';
  if (args.font?.color !== undefined && !/^#[0-9a-f]{6}$/i.test(args.font.color)) return 'Use a six-digit hex font color.';
  if ((args.story ?? 'body') === 'body' && (args.section !== undefined || args.variant !== undefined)) {
    return 'Section and variant apply to headers and footers.';
  }
  if (tool.name === 'word_format_text') {
    if ((args.find === undefined) === (args.paragraph_index === undefined)) {
      return 'Specify either find or paragraph_index.';
    }
    if (!Object.keys(args.font ?? {}).length && !args.style && !args.built_in_style && !args.alignment) {
      return 'Specify at least one formatting or style change.';
    }
  }
  if (['word_insert_text', 'word_add_image', 'word_insert_table'].includes(tool.name)) {
    if (['before', 'after'].includes(args.where) !== (args.paragraph_index !== undefined)) {
      return 'Provide a paragraph index for before or after, or use start or end without an index.';
    }
  }
  if (args.values) {
    const columns = args.values[0].length;
    if (args.values.some((row) => row.length !== columns)) return 'Provide a rectangular array of table values.';
    if (args.values.length * columns > 500) return 'Supply at most 500 table cells per request.';
  }
  if (tool.name === 'word_insert_table') {
    if (args.expected_paragraph_text !== undefined && args.paragraph_index === undefined) {
      return 'Provide a paragraph index to check expected_paragraph_text.';
    }
    if (args.paragraph_index !== undefined && args.expected_paragraph_text === undefined) return 'Verify the anchor with expected_paragraph_text.';
    if (args.headers && args.headers.length !== args.values[0].length) return 'Headers must match the table width.';
    if ((args.format?.header_rows ?? args.header_rows) > args.values.length + Number(!!args.headers)) {
      return 'Header rows cannot exceed the number of rows.';
    }
  }
  if (args.expected_revision !== undefined && !/^[0-9a-f]{64}$/.test(args.expected_revision)) {
    return 'Use the revision returned by the corresponding read tool.';
  }
  if (tool.name === 'word_replace_section') {
    let cells = 0;
    for (const block of args.blocks) {
      if (block.type === 'table') {
        if (!block.values || block.text !== undefined || block.links || block.level) return 'Table blocks require only table fields.';
        const width = block.values[0].length;
        if ((block.headers && block.headers.length !== width) || block.values.some((row) => row.length !== width)) {
          return 'Table data and headers in each section block must have the same width.';
        }
        if (block.format?.header_rows > block.values.length + Number(!!block.headers)) return 'Invalid header count in section table.';
        if (block.sequence_label && !/^\p{L}[\p{L}\p{N}_. -]*$/u.test(block.sequence_label)) return 'Invalid section caption sequence.';
        cells += (block.values.length + Number(!!block.headers)) * width;
      } else {
        if (block.values || block.headers || block.caption || block.format || block.sequence_label) return 'Table fields require a table block.';
        if (block.type === 'heading' && (!block.text?.trim() || block.links)) return 'A heading needs nonempty plain text.';
        if (block.type === 'paragraph' && (block.level || (block.text === undefined && !block.links))) return 'Supply paragraph text or links.';
      }
    }
    if (cells > 1000) return 'Supply at most 1,000 table cells per section replacement.';
  }
  if (['word_read_section', 'word_replace_section'].includes(tool.name) && args.story && args.story !== 'body') {
    return 'Sections are resolved in the main document body.';
  }
  if (tool.name === 'word_update_table') {
    if (!args.cells && !Object.keys(args.format ?? {}).length) return 'Specify cell updates or table formatting.';
    const coordinates = new Set();
    for (const cell of args.cells ?? []) {
      const key = `${cell.row}:${cell.column}`;
      if (coordinates.has(key)) return 'Each cell may be updated once per request.';
      coordinates.add(key);
      if (cell.text === undefined && !cell.shading && !cell.alignment && !Object.keys(cell.font ?? {}).length) {
        return 'Each cell update must include text or formatting.';
      }
      if ([cell.shading, cell.font?.color].some((value) => value !== undefined && !/^#[0-9a-f]{6}$/i.test(value))) {
        return 'Use six-digit hex cell and font colors.';
      }
    }
  }
  if (tool.name === 'word_resize_table') {
    const adds = args.action.startsWith('add_');
    const rows = args.action.endsWith('_rows');
    if (adds ? (!args.where || args.index !== undefined) : (args.index === undefined || args.where || args.values)) {
      return 'Use where for additions and index for deletions. Only additions accept values.';
    }
    if (adds && !rows && args.expected_columns + args.count > 63) return 'Word tables may have at most 63 columns.';
    if (!adds && (args.index + args.count > (rows ? args.expected_rows : args.expected_columns)
        || args.count === (rows ? args.expected_rows : args.expected_columns))) {
      return 'The deletion must be within the table and leave at least one row and one column.';
    }
    if (args.values && (args.values.length !== (rows ? args.count : args.expected_rows)
        || args.values[0].length !== (rows ? args.expected_columns : args.count))) {
      return 'Values must match the new rows or columns and the existing table dimensions.';
    }
  }
  if (tool.name === 'word_add_image') {
    if ((args.base64 === undefined) === (args.image_id === undefined)) return 'Provide either base64 or image_id.';
    if (args.image_id !== undefined && !/^[a-f0-9]{48}$/.test(args.image_id)) return 'Provide a valid staged image ID.';
    if (args.base64 !== undefined) {
      if (!/^[A-Za-z0-9+/]+={0,2}$/.test(args.base64) || args.base64.length % 4 !== 0) return 'Provide image base64 without a data URL.';
      if (!validImageBytes(Buffer.from(args.base64, 'base64'), 1048576)) return 'Provide a PNG or JPEG of up to 1 MiB.';
    }
  }
  if (tool.name === 'word_adjust_image') {
    if ((args.index === undefined) === (args.shape_id === undefined)) return 'Specify either index or shape_id.';
    if (args.index !== undefined && [args.rotation, args.move_x, args.move_y].some((value) => value !== undefined)) {
      return 'Rotation and movement require a floating picture shape ID.';
    }
    if (![...Object.keys(pictureSize), ...Object.keys(pictureLabel), 'rotation', 'move_x', 'move_y']
      .some((key) => Object.hasOwn(args, key))) return 'Specify at least one picture adjustment.';
  }
  if (tool.name === 'word_crop_image' && Object.keys(args.crop).length === 0) return 'Specify at least one crop edge.';
  if (args.sequence_label !== undefined && !/^\p{L}[\p{L}\p{N}_. -]*$/u.test(args.sequence_label)) {
    return 'Use letters, digits, spaces, periods, hyphens, or underscores in the caption sequence.';
  }
  if (tool.name === 'word_add_figure_caption') {
    if ((args.index === undefined) === (args.paragraph_index === undefined)) {
      return 'Specify either an inline picture index or its anchor paragraph index.';
    }
    if ([args.title, args.label].some((value) => value && /[\r\n\t]/.test(value))) {
      return 'Use a single line for the caption.';
    }
  }
  if (tool.name === 'word_add_figure_reference' && !/^[A-Za-z_][A-Za-z0-9_]*$/.test(args.bookmark)) {
    return 'Provide a valid Word bookmark name.';
  }
  if (tool.name === 'word_update_reference_tables' && args.story && args.story !== 'body') {
    return 'Reference-table updates apply to automatic fields in the main document.';
  }
  return null;
}
