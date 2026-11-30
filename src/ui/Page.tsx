/**
 * The document as a white page (phase 6.1, a.ui-spec.md §4): paragraphs and
 * tables in body order. Faithful but not pixel-exact (D-10).
 */
import { useMemo } from 'react';
import type { MarkStyle } from '@/core/marks';
import { resolveRunFormat } from '@/docx/format';
import type { Block, DocModel, ParagraphModel, RunFormat } from '@/docx/types';
import { wChild } from '@/docx/xml';
import { HighlightParagraph } from './HighlightParagraph';
import { type Marks, NO_UNITS, type ToggleTarget } from './marksState';
import { layoutTable } from './tableLayout';

/**
 * Top-level blocks per `.doc-chunk`. The browser skips the style, layout and
 * paint of the chunks that are off screen (`content-visibility`, globals.css).
 */
export const CHUNK_SIZE = 20;

type PageProps = {
  doc: Pick<DocModel, 'blocks' | 'paragraphs' | 'styles'>;
  marks: Marks;
  /** The current pen (which gaps can be tapped). */
  pen: MarkStyle;
  onToggle: (paragraph: ToggleTarget, unit: number) => void;
};

/**
 * The font of a paragraph itself: its first run, completed by the paragraph mark
 * (w:pPr/w:rPr over the styles), which is all an empty paragraph has.
 */
function baseFormat(styles: DocModel['styles'], paragraph: ParagraphModel): RunFormat {
  const { element, props, runs } = paragraph;
  const mark = resolveRunFormat(styles, props.styleId, wChild(element, 'pPr') ?? element);
  const first = runs[0];
  return {
    fontFamily: first?.fontFamily ?? mark.fontFamily,
    sizePt: first?.sizePt ?? mark.sizePt,
  };
}

export function Page({ doc, marks, pen, onToggle }: PageProps) {
  const bases = useMemo(
    () => doc.paragraphs.map((paragraph) => baseFormat(doc.styles, paragraph)),
    [doc],
  );

  /** `offset`: position of the first block in its container. */
  function renderBlocks(blocks: readonly Block[], offset = 0) {
    return blocks.map((block, index) => {
      const position = offset + index;
      if (block.kind === 'paragraph') {
        const paragraph = doc.paragraphs[block.paragraphIndex]!;
        return (
          <HighlightParagraph
            key={paragraph.index}
            paragraph={paragraph}
            units={marks.get(paragraph.index) ?? NO_UNITS}
            pen={pen}
            base={bases[paragraph.index]!}
            onToggle={onToggle}
          />
        );
      }
      return (
        // The document never changes, so the position is a stable key.
        <div key={`table-${position}`} className="doc-table-scroll">
          <table className="doc-table">
            <tbody>
              {layoutTable(block.rows).map((row, r) => (
                <tr key={r}>
                  {row.map(({ cell, colSpan, rowSpan }, c) => (
                    <td key={c} colSpan={colSpan} rowSpan={rowSpan}>
                      {renderBlocks(cell.blocks)}
                    </td>
                  ))}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      );
    });
  }

  const chunks = [];
  for (let start = 0; start < doc.blocks.length; start += CHUNK_SIZE) {
    chunks.push(
      <div key={start} className="doc-chunk">
        {renderBlocks(doc.blocks.slice(start, start + CHUNK_SIZE), start)}
      </div>,
    );
  }

  return (
    <div className="doc-stage">
      <article className="doc-page">{chunks}</article>
    </div>
  );
}
