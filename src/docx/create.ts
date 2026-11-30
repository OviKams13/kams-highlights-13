/**
 * A new, clean .docx (phases 12.2 and 12.4), for pasted text, which has no
 * original file. Only what is needed: the document, its styles, the numbering
 * when there are lists, and the package relations. Output is deterministic
 * (fixed zip dates), so the same pasted content has the same fingerprint.
 *
 * An imported .docx never comes here: it is rewritten byte for byte (./zip.ts).
 */
import JSZip from 'jszip';
import type { MarkStyle } from '@/core/marks';
import { W, isW, wChild } from './xml';

export type PastedAlignment = 'left' | 'center' | 'right' | 'justify';

export type PastedRun = {
  /** `\t` and `\n` are a tab and a line break. */
  text: string;
  font?: string;
  sizePt?: number;
  /** `RRGGBB`. */
  color?: string;
  mark: MarkStyle;
};

export type PastedParagraph = {
  kind: 'paragraph';
  runs: PastedRun[];
  /** 1–6. */
  heading?: number;
  align?: PastedAlignment;
  list?: { numId: number; ilvl: number };
};

export type PastedCell = { blocks: PastedBlock[]; colSpan: number; rowSpan: number };

export type PastedBlock = PastedParagraph | { kind: 'table'; rows: PastedCell[][] };

export type ListFormat =
  'bullet' | 'decimal' | 'lowerLetter' | 'upperLetter' | 'lowerRoman' | 'upperRoman';

export type PastedList = {
  numId: number;
  /** ilvl → format. */
  levels: Map<number, { format: ListFormat; start: number }>;
};

export type PastedContent = { blocks: PastedBlock[]; lists: PastedList[] };

/** Used where the pasted content gives no font or size. */
export const PASTE_FONT = 'Times New Roman';
export const PASTE_SIZE_PT = 16;

const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS_PACKAGE = 'http://schemas.openxmlformats.org/package/2006';
const MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const ZIP_DATE = new Date('2026-01-01T00:00:00Z');

/** A4 with the WPS default margins. */
const PAGE_WIDTH = 11906;
const MARGIN_X = 1800;
const TEXT_WIDTH = PAGE_WIDTH - 2 * MARGIN_X;
const SECTION =
  `<w:sectPr><w:pgSz w:w="${PAGE_WIDTH}" w:h="16838"/>` +
  `<w:pgMar w:top="1440" w:right="${MARGIN_X}" w:bottom="1440" w:left="${MARGIN_X}" w:header="851" w:footer="992" w:gutter="0"/>` +
  '</w:sectPr>';

/** Without the characters that XML 1.0 cannot hold (control codes, half pairs). */
export function xmlText(text: string): string {
  // eslint-disable-next-line no-control-regex
  return text.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\ufffe\uffff\p{Surrogate}]/gu, '');
}

function escapeXml(text: string): string {
  return xmlText(text)
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;');
}

/** w:rPr in schema order (CT_RPr). */
function runProperties({ font, sizePt, color, mark }: PastedRun): string {
  const name = font ? escapeXml(font) : '';
  const size = sizePt ? Math.round(sizePt * 2) : 0;
  const inner =
    (name ? `<w:rFonts w:ascii="${name}" w:hAnsi="${name}" w:cs="${name}"/>` : '') +
    (mark.bold ? '<w:b/>' : '') +
    (mark.italic ? '<w:i/>' : '') +
    (color ? `<w:color w:val="${escapeXml(color)}"/>` : '') +
    (size ? `<w:sz w:val="${size}"/><w:szCs w:val="${size}"/>` : '') +
    (mark.highlightColor ? `<w:highlight w:val="${escapeXml(mark.highlightColor)}"/>` : '') +
    (mark.underline ? '<w:u w:val="single"/>' : '');
  return inner ? `<w:rPr>${inner}</w:rPr>` : '';
}

function runXml(run: PastedRun): string {
  const content = xmlText(run.text)
    .split(/([\t\n])/)
    .map((piece) => {
      if (piece === '\t') return '<w:tab/>';
      if (piece === '\n') return '<w:br/>';
      if (!piece) return '';
      const preserve = /^\s|\s$/.test(piece) ? ' xml:space="preserve"' : '';
      return `<w:t${preserve}>${escapeXml(piece)}</w:t>`;
    })
    .join('');
  return content ? `<w:r>${runProperties(run)}${content}</w:r>` : '';
}

/** w:pPr in schema order (CT_PPr): style, numbering, alignment. */
function paragraphXml({ runs, heading, align, list }: PastedParagraph): string {
  const pPr =
    (heading ? `<w:pStyle w:val="Heading${heading}"/>` : '') +
    (list
      ? `<w:numPr><w:ilvl w:val="${list.ilvl}"/><w:numId w:val="${list.numId}"/></w:numPr>`
      : '') +
    (align ? `<w:jc w:val="${align === 'justify' ? 'both' : align}"/>` : '');
  return `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs.map(runXml).join('')}</w:p>`;
}

type GridCell = { cell?: PastedCell; colSpan: number; vMerge?: 'restart' | 'continue' };

/**
 * The cells of each row on the table grid: an HTML `rowspan` becomes a cell that
 * restarts a vertical merge and empty cells below it that continue it.
 */
function tableGrid(rows: readonly PastedCell[][]): { grid: GridCell[][]; columns: number } {
  /** Column → the merge that is still going down. */
  const spans = new Map<number, { rows: number; colSpan: number }>();
  const grid = rows.map((cells) => {
    const out: GridCell[] = [];
    let column = 0;
    const continueSpans = () => {
      for (let span = spans.get(column); span; span = spans.get(column)) {
        out.push({ colSpan: span.colSpan, vMerge: 'continue' });
        span.rows -= 1;
        if (span.rows === 0) spans.delete(column);
        column += span.colSpan;
      }
    };
    for (const cell of cells) {
      continueSpans();
      const merged = cell.rowSpan > 1;
      out.push({ cell, colSpan: cell.colSpan, vMerge: merged ? 'restart' : undefined });
      if (merged) spans.set(column, { rows: cell.rowSpan - 1, colSpan: cell.colSpan });
      column += cell.colSpan;
    }
    // Merges further to the right than the last cell of this row.
    for (const start of [...spans.keys()].filter((c) => c >= column).sort((a, b) => a - b)) {
      while (column < start) {
        out.push({ colSpan: 1 });
        column += 1;
      }
      continueSpans();
    }
    return out;
  });
  const width = (cells: GridCell[]) => cells.reduce((sum, { colSpan }) => sum + colSpan, 0);
  const columns = Math.max(1, ...grid.map(width));
  for (const cells of grid) {
    for (let column = width(cells); column < columns; column += 1) cells.push({ colSpan: 1 });
  }
  return { grid, columns };
}

function tableXml(rows: readonly PastedCell[][], width: number): string {
  const { grid, columns } = tableGrid(rows);
  const columnWidth = Math.max(1, Math.floor(width / columns));
  const borders = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
    .map((side) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`)
    .join('');
  const cellXml = ({ cell, colSpan, vMerge }: GridCell) => {
    const properties =
      `<w:tcW w:w="${columnWidth * colSpan}" w:type="dxa"/>` +
      (colSpan > 1 ? `<w:gridSpan w:val="${colSpan}"/>` : '') +
      (vMerge === 'restart' ? '<w:vMerge w:val="restart"/>' : '') +
      (vMerge === 'continue' ? '<w:vMerge/>' : '');
    const content = blocksXml(cell?.blocks ?? [], columnWidth * colSpan);
    return `<w:tc><w:tcPr>${properties}</w:tcPr>${content}</w:tc>`;
  };
  return (
    '<w:tbl>' +
    `<w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders>${borders}</w:tblBorders></w:tblPr>` +
    `<w:tblGrid>${`<w:gridCol w:w="${columnWidth}"/>`.repeat(columns)}</w:tblGrid>` +
    grid.map((cells) => `<w:tr>${cells.map(cellXml).join('')}</w:tr>`).join('') +
    '</w:tbl>'
  );
}

/**
 * The content of the body or of a cell. It ends with a paragraph (a cell must),
 * and two tables are kept apart, or Word would make one of them.
 */
function blocksXml(blocks: readonly PastedBlock[], width: number): string {
  let out = '';
  blocks.forEach((block, i) => {
    if (block.kind === 'paragraph') {
      out += paragraphXml(block);
      return;
    }
    if (blocks[i - 1]?.kind === 'table') out += '<w:p/>';
    out += tableXml(block.rows, width);
  });
  return blocks.at(-1)?.kind === 'paragraph' ? out : `${out}<w:p/>`;
}

export function documentXml({ blocks }: Pick<PastedContent, 'blocks'>): string {
  return (
    DECLARATION +
    `<w:document xmlns:w="${W}" xmlns:r="${NS_R}"><w:body>` +
    blocksXml(blocks, TEXT_WIDTH) +
    `${SECTION}</w:body></w:document>`
  );
}

const HEADING_SIZES = [22, 20, 18, 16, 16, 16];

function stylesXml(): string {
  const headings = HEADING_SIZES.map((size, i) => {
    const level = i + 1;
    return (
      `<w:style w:type="paragraph" w:styleId="Heading${level}"><w:name w:val="heading ${level}"/>` +
      '<w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>' +
      `<w:pPr><w:keepNext/><w:spacing w:before="240" w:after="120"/><w:outlineLvl w:val="${i}"/></w:pPr>` +
      `<w:rPr><w:b/><w:bCs/><w:sz w:val="${size * 2}"/><w:szCs w:val="${size * 2}"/></w:rPr></w:style>`
    );
  }).join('');
  return (
    DECLARATION +
    `<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr>` +
    `<w:rFonts w:ascii="${PASTE_FONT}" w:hAnsi="${PASTE_FONT}" w:cs="${PASTE_FONT}"/>` +
    `<w:sz w:val="${PASTE_SIZE_PT * 2}"/><w:szCs w:val="${PASTE_SIZE_PT * 2}"/>` +
    '</w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults>' +
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' +
    headings +
    '</w:styles>'
  );
}

const BULLETS = ['•', '◦', '▪'];

export function numberingXml(lists: readonly PastedList[]): string {
  const abstracts = lists.map(({ numId, levels }) => {
    const first = levels.values().next().value ?? { format: 'bullet' as const, start: 1 };
    let out = `<w:abstractNum w:abstractNumId="${numId - 1}">`;
    for (let ilvl = 0; ilvl < 9; ilvl += 1) {
      const { format, start } = levels.get(ilvl) ?? { format: first.format, start: 1 };
      const text = format === 'bullet' ? BULLETS[ilvl % 3]! : `%${ilvl + 1}.`;
      out +=
        `<w:lvl w:ilvl="${ilvl}"><w:start w:val="${start}"/><w:numFmt w:val="${format}"/>` +
        `<w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/>` +
        `<w:pPr><w:ind w:left="${(ilvl + 1) * 420}" w:hanging="420"/></w:pPr></w:lvl>`;
    }
    return `${out}</w:abstractNum>`;
  });
  const nums = lists.map(
    ({ numId }) => `<w:num w:numId="${numId}"><w:abstractNumId w:val="${numId - 1}"/></w:num>`,
  );
  return `${DECLARATION}<w:numbering xmlns:w="${W}">${abstracts.join('')}${nums.join('')}</w:numbering>`;
}

/** The zip package around a word/document.xml. */
export async function packageDocx(document: string, numbering?: string): Promise<Uint8Array> {
  const parts = [
    { name: 'styles', content: stylesXml() },
    ...(numbering ? [{ name: 'numbering', content: numbering }] : []),
  ];
  const override = (path: string, type: string) =>
    `<Override PartName="/${path}" ContentType="${MIME}.${type}+xml"/>`;
  const relationships = (items: string) =>
    `${DECLARATION}<Relationships xmlns="${NS_PACKAGE}/relationships">${items}</Relationships>`;
  const files: [path: string, content: string][] = [
    [
      '[Content_Types].xml',
      `${DECLARATION}<Types xmlns="${NS_PACKAGE}/content-types">` +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        override('word/document.xml', 'document.main') +
        parts.map(({ name }) => override(`word/${name}.xml`, name)).join('') +
        '</Types>',
    ],
    [
      '_rels/.rels',
      relationships(
        `<Relationship Id="rId1" Type="${NS_R}/officeDocument" Target="word/document.xml"/>`,
      ),
    ],
    ['word/document.xml', document],
    [
      'word/_rels/document.xml.rels',
      relationships(
        parts
          .map(
            ({ name }, i) =>
              `<Relationship Id="rId${i + 1}" Type="${NS_R}/${name}" Target="${name}.xml"/>`,
          )
          .join(''),
      ),
    ],
    ...parts.map(({ name, content }): [string, string] => [`word/${name}.xml`, content]),
  ];
  const zip = new JSZip();
  for (const [path, content] of files) {
    zip.file(path, content, { date: ZIP_DATE, createFolders: false });
  }
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

/** The .docx of pasted content. */
export function createDocx(content: PastedContent): Promise<Uint8Array> {
  return packageDocx(
    documentXml(content),
    content.lists.length > 0 ? numberingXml(content.lists) : undefined,
  );
}

const propertiesOf = (run: Element) => {
  const rPr = wChild(run, 'rPr');
  return rPr ? new XMLSerializer().serializeToString(rPr) : '';
};

/**
 * Joins neighbouring runs with the same w:rPr, and their neighbouring texts:
 * writing marks cuts runs, and a new file needs no cut that shows nothing.
 * Only for documents made here (their runs hold w:t, w:tab and w:br).
 * Changes `xml` in place.
 */
export function mergeRuns(xml: XMLDocument): void {
  for (const paragraph of Array.from(xml.getElementsByTagNameNS(W, 'p'))) {
    let previous: Element | undefined;
    for (const child of Array.from(paragraph.children)) {
      if (!isW(child, 'r')) {
        previous = undefined;
        continue;
      }
      if (!previous || propertiesOf(previous) !== propertiesOf(child)) {
        previous = child;
        continue;
      }
      for (const node of Array.from<Node>(child.childNodes)) {
        if (isW(node, 'rPr')) continue;
        const last = previous.lastElementChild;
        if (isW(node, 't') && isW(last, 't')) {
          last.textContent = `${last.textContent ?? ''}${node.textContent ?? ''}`;
          if (/^\s|\s$/.test(last.textContent)) {
            last.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
          }
        } else {
          previous.appendChild(node);
        }
      }
      child.remove();
    }
  }
}
