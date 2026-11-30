import { act, cleanup, fireEvent, render, screen, waitFor } from '@testing-library/react';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { markStyle } from '@/core/marks';
import { docMarks } from '@/core/testing';
import { openDocx } from '@/docx/open';
import { documentXml, makeDocx } from '@/docx/testing';
import { Editor } from './Editor';
import { initialMarksState } from './marksState';
import { groupByMark } from './segments';

// `groupByMark` runs once per paragraph render: the spy counts the renders.
vi.mock(import('./segments'), async (importOriginal) => {
  const original = await importOriginal();
  return { ...original, groupByMark: vi.fn(original.groupByMark) };
});

afterEach(() => {
  cleanup();
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
  vi.mocked(groupByMark).mockClear();
});

/** Replaces the download of the browser (jsdom has none); returns the files given to it. */
function catchDownloads() {
  const files: File[] = [];
  vi.stubGlobal(
    'URL',
    Object.assign(class extends URL {}, {
      createObjectURL: (file: File) => `blob:${files.push(file)}`,
      revokeObjectURL: () => {},
    }),
  );
  vi.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => {});
  return files;
}

const run = (text: string, rPr = '') =>
  `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (...runs: string[]) => `<w:p>${runs.join('')}</w:p>`;
const DARK = '<w:highlight w:val="darkYellow"/>';

const PHRASE = p(run('Extremely pleased and excited.'));

async function open(body: string) {
  const bytes = await makeDocx({ 'word/document.xml': documentXml(body) });
  return openDocx(bytes, 'answer.docx');
}

async function renderEditor(body: string = PHRASE) {
  const onExported = vi.fn();
  const doc = await open(body);
  const view = render(<Editor doc={doc} onExported={onExported} />);
  return { ...view, doc, onExported };
}

const word = (name: string) => screen.getByRole('button', { name });
const gap = (before: string, after: string) =>
  screen.getByRole('button', { name: `Space between “${before}” and “${after}”` });
const tap = (element: Element) => fireEvent.click(element);
/** The text of each `<mark>`, in order. */
const marksIn = (container: HTMLElement) =>
  Array.from(container.querySelectorAll('mark.hl-mark'), (mark) => mark.textContent);
const pressed = (element: Element) => element.getAttribute('aria-pressed');
const tappable = (element: Element) => element.hasAttribute('data-tappable');
const undoButton = () => screen.getByRole<HTMLButtonElement>('button', { name: 'Undo' });
const clearButton = () => screen.getByRole<HTMLButtonElement>('button', { name: 'Clear all' });
const counter = () => screen.getByRole('toolbar').querySelector('[aria-live]')!.textContent;

describe('tap rules in the page', () => {
  it('highlights the tapped word only', async () => {
    const { container } = await renderEditor();
    tap(word('pleased'));

    expect(marksIn(container)).toEqual(['pleased']);
    expect(pressed(word('pleased'))).toBe('true');
    expect(pressed(word('and'))).toBe('false');
    expect(counter()).toBe('1 word');
  });

  it('never joins two neighbouring words by itself', async () => {
    const { container } = await renderEditor();
    tap(word('pleased'));
    tap(word('and'));
    expect(marksIn(container)).toEqual(['pleased', 'and']);
  });

  it('makes a gap tappable only between two highlighted words', async () => {
    const { container } = await renderEditor();
    const space = () => gap('pleased', 'and');
    expect(tappable(space())).toBe(false);
    expect(space().getAttribute('aria-disabled')).toBe('true');
    expect(space().getAttribute('tabindex')).toBe('-1');

    tap(word('pleased'));
    expect(tappable(space())).toBe(false);
    tap(space()); // does nothing
    expect(marksIn(container)).toEqual(['pleased']);

    tap(word('and'));
    expect(tappable(space())).toBe(true);
    expect(space().getAttribute('aria-disabled')).toBe('false');
    expect(space().getAttribute('tabindex')).toBe('0');
    expect(pressed(space())).toBe('false');
  });

  it('joins two words with a tap on their gap, and splits them with a second tap', async () => {
    const { container } = await renderEditor();
    tap(word('pleased'));
    tap(word('and'));

    tap(gap('pleased', 'and'));
    expect(marksIn(container)).toEqual(['pleased and']);
    expect(pressed(gap('pleased', 'and'))).toBe('true');
    expect(counter()).toBe('2 words');

    tap(gap('pleased', 'and'));
    expect(marksIn(container)).toEqual(['pleased', 'and']);
  });

  it('removes a word and the gaps beside it on a second tap', async () => {
    const { container } = await renderEditor();
    for (const name of ['pleased', 'and', 'excited']) tap(word(name));
    tap(gap('pleased', 'and'));
    tap(gap('and', 'excited'));
    expect(marksIn(container)).toEqual(['pleased and excited']);

    tap(word('and'));
    expect(marksIn(container)).toEqual(['pleased', 'excited']);
    expect(tappable(gap('pleased', 'and'))).toBe(false);
    expect(tappable(gap('and', 'excited'))).toBe(false);

    // Highlighting the word again does not bring the joins back.
    tap(word('and'));
    expect(marksIn(container)).toEqual(['pleased', 'and', 'excited']);
  });

  it('never makes a gap with a line break or a tab tappable', async () => {
    const { container } = await renderEditor(
      p(run('one'), '<w:r><w:br/></w:r>', run('two'), '<w:r><w:tab/></w:r>', run('three')),
    );
    for (const name of ['one', 'two', 'three']) tap(word(name));
    expect(tappable(gap('one', 'two'))).toBe(false);
    expect(tappable(gap('two', 'three'))).toBe(false);
    expect(marksIn(container)).toEqual(['one', 'two', 'three']);
  });

  it('works with the keyboard and keeps the focus on the unit', async () => {
    const { container } = await renderEditor();
    for (const [name, key] of [
      ['pleased', 'Enter'],
      ['and', ' '],
    ] as const) {
      word(name).focus();
      expect(fireEvent.keyDown(word(name), { key })).toBe(false); // preventDefault
      expect(document.activeElement).toBe(word(name));
    }
    gap('pleased', 'and').focus();
    fireEvent.keyDown(gap('pleased', 'and'), { key: 'Enter' });
    expect(marksIn(container)).toEqual(['pleased and']);
    expect(document.activeElement).toBe(gap('pleased', 'and'));

    fireEvent.keyDown(word('excited'), { key: 'a' });
    expect(pressed(word('excited'))).toBe('false');
  });
});

describe('the marks of the file', () => {
  const BODY = p(run('Cyprus International', DARK), run(' University'));

  it('shows the darkYellow already there as marks that can be edited', async () => {
    const { container } = await renderEditor(BODY);
    expect(marksIn(container)).toEqual(['Cyprus International']);
    expect(counter()).toBe('2 words');
    expect(undoButton().disabled).toBe(true);

    tap(gap('Cyprus', 'International'));
    expect(marksIn(container)).toEqual(['Cyprus', 'International']);
  });
});

describe('Download', () => {
  const BODY = p(run('Cyprus International', DARK), run(' University'));
  const button = () => screen.getByRole<HTMLButtonElement>('button', { name: 'Download' });

  it('downloads <name>_highlighted.docx with the current marks, and says so', async () => {
    const files = catchDownloads();
    const { onExported } = await renderEditor(BODY);
    tap(word('University'));
    tap(button());

    await screen.findByText('Downloaded answer_highlighted.docx');
    expect(files.map((file) => file.name)).toEqual(['answer_highlighted.docx']);
    const exported = await openDocx(files[0]!, files[0]!.name);
    expect(initialMarksState(exported).marks).toEqual(docMarks([0, [0, 1, 2, 4]]));
    expect(onExported).toHaveBeenCalledWith(docMarks([0, [0, 1, 2, 4]]));
    await waitFor(() => expect(button().disabled).toBe(false));
  });

  it('says when the file cannot be created, and keeps the highlights', async () => {
    const files = catchDownloads();
    vi.spyOn(console, 'error').mockImplementation(() => {});
    const { doc, onExported, container } = await renderEditor(BODY);
    doc.zip.remove('word/document.xml');
    tap(button());

    await screen.findByText(/could not be created/);
    expect(files).toEqual([]);
    expect(onExported).not.toHaveBeenCalled();
    expect(marksIn(container)).toEqual(['Cyprus International']);
  });
});

describe('Copy', () => {
  const BODY = p(run('Cyprus International', DARK), run(' University'));
  const button = () => screen.getByRole<HTMLButtonElement>('button', { name: 'Copy' });

  /** Replaces the clipboard of the browser (jsdom has none); returns what is written to it. */
  function catchClipboard(write = vi.fn<(items: unknown[]) => Promise<void>>(async () => {})) {
    vi.stubGlobal(
      'ClipboardItem',
      class {
        data: Record<string, Blob>;
        constructor(data: Record<string, Blob>) {
          this.data = data;
        }
      },
    );
    vi.stubGlobal('navigator', { clipboard: { write } });
    return write;
  }

  it('writes text/html and text/plain with the current marks, and says so', async () => {
    const write = catchClipboard();
    const { onExported } = await renderEditor(BODY);
    tap(word('University'));
    tap(button());
    // Written during the tap itself, as some browsers require.
    expect(write).toHaveBeenCalledOnce();

    await screen.findByText('Copied to the clipboard');
    const [item] = write.mock.calls[0]![0] as { data: Record<string, Blob> }[];
    expect(Object.keys(item!.data)).toEqual(['text/html', 'text/plain']);
    expect(await item!.data['text/plain']!.text()).toBe('Cyprus International University');
    const html = await item!.data['text/html']!.text();
    expect(html.match(/mso-highlight:olive/g)).toHaveLength(2);
    // A copy is not a file.
    expect(onExported).not.toHaveBeenCalled();
    await waitFor(() => expect(button().disabled).toBe(false));
  });

  it('says when the browser refuses', async () => {
    catchClipboard(vi.fn(() => Promise.reject(new DOMException('no', 'NotAllowedError'))));
    vi.spyOn(console, 'error').mockImplementation(() => {});
    const { container } = await renderEditor(BODY);
    tap(button());

    await screen.findByText(/could not be copied/);
    expect(marksIn(container)).toEqual(['Cyprus International']);
    expect(button().disabled).toBe(false);
  });

  it('says when the browser has no clipboard for formatted text', async () => {
    vi.stubGlobal('navigator', {});
    vi.spyOn(console, 'error').mockImplementation(() => {});
    await renderEditor(BODY);
    tap(button());
    await screen.findByText(/could not be copied/);
  });
});

describe('formatting of a unit', () => {
  const BODY = p(
    run('Engin', '<w:sz w:val="40"/><w:color w:val="FF0000"/>'),
    run('eering', '<w:sz w:val="20"/>'),
    run(' now', '<w:highlight w:val="yellow"/>'),
  );
  /** The `<mark>` around an element, and its colour name. */
  const markOf = (element: Element) => element.closest('mark')?.getAttribute('data-color') ?? null;

  it('keeps each run formatting inside a word cut over two runs', async () => {
    await renderEditor(BODY);
    const [first, second] = Array.from(word('Engineering').children) as HTMLElement[];
    expect(first!.textContent).toBe('Engin');
    expect(first!.style.fontSize).toBe('calc(20 * var(--doc-scale))');
    expect(first!.style.color).toBe('rgb(255, 0, 0)');
    expect(second!.textContent).toBe('eering');
    expect(second!.style.fontSize).toBe('calc(10 * var(--doc-scale))');
    expect(second!.style.color).toBe('');
  });

  it('V2: a direct bold or italic on part of a word marks the whole word', async () => {
    await renderEditor(p(run('Engin', '<w:b/>'), run('eering', '<w:i/>'), run(' now')));
    expect(pressed(word('Engineering'))).toBe('true');
    for (const piece of Array.from(word('Engineering').children) as HTMLElement[]) {
      expect([piece.style.fontWeight, piece.style.fontStyle]).toEqual(['700', 'italic']);
    }
    expect(pressed(word('now'))).toBe('false');
  });

  it('shows any highlight colour of the file as a mark, and black on Dark Yellow', async () => {
    await renderEditor(BODY);
    expect(markOf(word('now'))).toBe('yellow');
    expect(pressed(word('now'))).toBe('true');
    expect(counter()).toBe('1 word');
    tap(word('now')); // the Dark Yellow pen replaces yellow
    tap(word('Engineering'));
    expect(markOf(word('now'))).toBe('darkYellow');
    expect(word('now').style.backgroundColor).toBe('');
    expect((word('Engineering').firstElementChild as HTMLElement).style.color).toBe('');
    const mark = word('now').closest('mark')!;
    expect([mark.style.backgroundColor, mark.style.color]).toEqual([
      'rgb(128, 128, 0)',
      'rgb(0, 0, 0)',
    ]);
  });

  it('shows the text outside the words as the export writes it (a bold label colon)', async () => {
    await renderEditor(p(run('Name:', '<w:b/>'), run(' John')));
    const colon = () => gap('Name', 'John').firstElementChild as HTMLElement;
    expect(colon().textContent).toBe(':');
    expect(colon().style.fontWeight).toBe('700');

    // Bold taken off "Name": the colon follows.
    tap(screen.getByRole('button', { name: 'Dark Yellow highlight' }));
    tap(screen.getByRole('button', { name: 'Bold' }));
    tap(word('Name'));
    expect(word('Name').style.fontWeight).toBe('');
    expect(colon().style.fontWeight).toBe('');
  });

  it('shows white text on a black highlight', async () => {
    const { container } = await renderEditor(p(run('dark', '<w:highlight w:val="black"/>')));
    const mark = container.querySelector<HTMLElement>('mark.hl-mark')!;
    expect([mark.style.backgroundColor, mark.style.color]).toEqual([
      'rgb(0, 0, 0)',
      'rgb(255, 255, 255)',
    ]);
  });

  it('keeps the whole paragraph text, spaces and punctuation included', async () => {
    const { container } = await renderEditor(p(run('  (see: '), run('Node.js) — ok. ')));
    expect(container.querySelector('.doc-paragraph')!.textContent).toBe('  (see: Node.js) — ok. ');
  });
});

describe('Undo', () => {
  it('goes back one tap at a time', async () => {
    const { container } = await renderEditor();
    expect(undoButton().disabled).toBe(true);
    tap(word('pleased'));
    tap(word('and'));
    tap(gap('pleased', 'and'));

    tap(undoButton());
    expect(marksIn(container)).toEqual(['pleased', 'and']);
    tap(undoButton());
    expect(marksIn(container)).toEqual(['pleased']);
    tap(undoButton());
    expect(marksIn(container)).toEqual([]);
    expect(undoButton().disabled).toBe(true);
  });

  it('brings back a removed word with its joins in one step', async () => {
    const { container } = await renderEditor();
    tap(word('pleased'));
    tap(word('and'));
    tap(gap('pleased', 'and'));
    tap(word('and'));
    tap(undoButton());
    expect(marksIn(container)).toEqual(['pleased and']);
  });

  it('ignores a tap that changes nothing', async () => {
    await renderEditor();
    tap(gap('pleased', 'and'));
    expect(undoButton().disabled).toBe(true);
  });

  it.each([
    ['Ctrl+Z', { ctrlKey: true }],
    ['Cmd+Z', { metaKey: true }],
  ])('works with %s', async (_, modifier) => {
    const { container } = await renderEditor();
    tap(word('pleased'));
    expect(fireEvent.keyDown(window, { key: 'z', ...modifier })).toBe(false);
    expect(marksIn(container)).toEqual([]);
  });

  it('leaves Z and Ctrl+Shift+Z alone', async () => {
    const { container } = await renderEditor();
    tap(word('pleased'));
    fireEvent.keyDown(window, { key: 'z' });
    fireEvent.keyDown(window, { key: 'Z', ctrlKey: true, shiftKey: true });
    expect(marksIn(container)).toEqual(['pleased']);
  });
});

describe('Clear all', () => {
  const BODY = p(run('one two', DARK)) + p(run('three', DARK));

  it('does nothing when the question is refused', async () => {
    const confirm = vi.spyOn(window, 'confirm').mockReturnValue(false);
    const { container } = await renderEditor(BODY);
    tap(clearButton());
    expect(confirm).toHaveBeenCalledWith(
      'Remove all highlights, bold, underline and italic from this document? You can undo it.',
    );
    expect(marksIn(container)).toEqual(['one two', 'three']);
  });

  it('removes every highlight, and one Undo brings them all back', async () => {
    vi.spyOn(window, 'confirm').mockReturnValue(true);
    const { container } = await renderEditor(BODY);
    tap(clearButton());
    expect(marksIn(container)).toEqual([]);
    expect(counter()).toBe('0 words');
    expect(clearButton().disabled).toBe(true);

    tap(undoButton());
    expect(marksIn(container)).toEqual(['one two', 'three']);
  });

  it('is in the ⋯ menu, which closes with Escape', async () => {
    await renderEditor(BODY);
    const more = screen.getByRole('button', { name: 'More actions' });
    tap(more);
    expect(more.getAttribute('aria-expanded')).toBe('true');
    act(() => {
      fireEvent.keyDown(document, { key: 'Escape' });
    });
    expect(more.getAttribute('aria-expanded')).toBe('false');
  });
});

describe('hint', () => {
  it('disappears after three highlights', async () => {
    await renderEditor();
    const hint = () => screen.queryByText(/Tap a word to highlight it/);
    tap(word('pleased'));
    tap(word('and'));
    expect(hint()).not.toBeNull();
    tap(word('excited'));
    expect(hint()).toBeNull();
  });
});

describe('the pen (phase 11.4)', () => {
  const penButton = (name: string) => screen.getByRole<HTMLButtonElement>('button', { name });
  const colourOf = (element: Element) =>
    element.closest('mark')?.getAttribute('data-color') ?? null;
  const weight = (element: HTMLElement) => element.style.fontWeight;

  it('starts with Dark Yellow alone', async () => {
    await renderEditor();
    expect(screen.getByRole('group', { name: 'Pen' })).toBeTruthy();
    expect(pressed(penButton('Dark Yellow highlight'))).toBe('true');
    for (const name of ['Red highlight', 'Bold', 'Underline', 'Italic']) {
      expect(pressed(penButton(name))).toBe('false');
    }
  });

  it('chooses one colour at a time, and no colour when the chosen one is tapped again', async () => {
    const onPenChange = vi.fn();
    const doc = await open(PHRASE);
    render(<Editor doc={doc} onPenChange={onPenChange} />);
    tap(penButton('Red highlight'));
    expect(pressed(penButton('Red highlight'))).toBe('true');
    expect(pressed(penButton('Dark Yellow highlight'))).toBe('false');
    expect(onPenChange).toHaveBeenLastCalledWith(markStyle({ highlightColor: 'red' }));
    tap(penButton('Red highlight'));
    expect(onPenChange).toHaveBeenLastCalledWith(markStyle());
  });

  it('gives a word the whole combination, and takes it away on a second tap', async () => {
    const { container } = await renderEditor();
    tap(penButton('Red highlight'));
    tap(penButton('Bold'));
    tap(penButton('Underline'));
    tap(word('pleased'));
    expect(marksIn(container)).toEqual(['pleased']);
    expect(colourOf(word('pleased'))).toBe('red');
    expect(weight(word('pleased'))).toBe('700');
    expect(word('pleased').style.textDecorationLine).toBe('underline');
    expect(counter()).toBe('1 word');

    tap(word('pleased'));
    expect(marksIn(container)).toEqual([]);
    expect(weight(word('pleased'))).toBe('');
    expect(pressed(word('pleased'))).toBe('false');
  });

  it('adds to what a word has, and replaces its colour', async () => {
    const { container } = await renderEditor();
    tap(word('pleased')); // Dark Yellow
    tap(penButton('Dark Yellow highlight')); // no colour
    tap(penButton('Bold'));
    tap(word('pleased')); // + bold
    expect(colourOf(word('pleased'))).toBe('darkYellow');
    expect(weight(word('pleased'))).toBe('700');

    tap(penButton('Bold'));
    tap(penButton('Red highlight'));
    tap(word('pleased')); // red replaces Dark Yellow, bold stays
    expect(colourOf(word('pleased'))).toBe('red');
    expect(weight(word('pleased'))).toBe('700');
    expect(marksIn(container)).toEqual(['pleased']);
  });

  it('bold alone is a mark without a highlight, not counted as a highlighted word', async () => {
    const { container } = await renderEditor();
    tap(penButton('Dark Yellow highlight'));
    tap(penButton('Bold'));
    tap(word('and'));
    expect(pressed(word('and'))).toBe('true');
    expect(weight(word('and'))).toBe('700');
    expect(marksIn(container)).toEqual([]);
    expect(counter()).toBe('0 words');
  });

  it('a gap is tappable only when both words have the whole pen', async () => {
    const { container } = await renderEditor();
    tap(word('pleased'));
    tap(word('and'));
    tap(penButton('Red highlight'));
    expect(tappable(gap('pleased', 'and'))).toBe(false);
    tap(gap('pleased', 'and'));
    expect(marksIn(container)).toEqual(['pleased', 'and']);

    tap(penButton('Dark Yellow highlight'));
    expect(tappable(gap('pleased', 'and'))).toBe(true);
    tap(gap('pleased', 'and'));
    expect(marksIn(container)).toEqual(['pleased and']);

    // A red word splits the Dark Yellow join.
    tap(penButton('Red highlight'));
    tap(word('and'));
    expect(marksIn(container)).toEqual(['pleased', 'and']);
    expect(colourOf(word('and'))).toBe('red');
  });

  it('Undo brings back the exact previous style', async () => {
    await renderEditor();
    tap(word('pleased'));
    tap(penButton('Red highlight'));
    tap(penButton('Italic'));
    tap(word('pleased'));
    expect(colourOf(word('pleased'))).toBe('red');
    tap(undoButton());
    expect(colourOf(word('pleased'))).toBe('darkYellow');
    expect(word('pleased').style.fontStyle).toBe('');
  });

  it('starts with the pen it is given', async () => {
    const doc = await open(PHRASE);
    render(<Editor doc={doc} initialPen={markStyle({ italic: true })} />);
    expect(pressed(penButton('Italic'))).toBe('true');
    expect(pressed(penButton('Dark Yellow highlight'))).toBe('false');
  });

  it('downloads the styles', async () => {
    const files = catchDownloads();
    await renderEditor();
    tap(penButton('Red highlight'));
    tap(penButton('Bold'));
    tap(word('pleased'));
    tap(screen.getByRole('button', { name: 'Download' }));
    await screen.findByText('Downloaded answer_highlighted.docx');
    const exported = await openDocx(files[0]!, files[0]!.name);
    expect(initialMarksState(exported).marks).toEqual(
      new Map([[0, new Map([[2, markStyle({ highlightColor: 'red', bold: true })]])]]),
    );
  });
});

describe('performance (6.5)', () => {
  it('re-renders only the paragraph that was tapped', async () => {
    await renderEditor(p(run('alpha beta')) + p(run('gamma delta')) + p(run('epsilon')));
    const rendered = () =>
      vi.mocked(groupByMark).mock.calls.map(([segments]) => segments[0]!.pieces[0]!.text);
    expect(rendered()).toEqual(['alpha', 'gamma', 'epsilon']);

    for (const action of [() => tap(word('gamma')), () => tap(undoButton())]) {
      vi.mocked(groupByMark).mockClear();
      action();
      expect(rendered()).toEqual(['gamma']);
    }
  });
});
