import { describe, expect, it } from 'vitest';
import { createSessions, sameMarks } from './sessions';

/** One paragraph "ab cd" with no highlight. */
const doc = (id: string) => ({
  id,
  paragraphs: [
    {
      index: 0,
      charMap: [],
      words: [
        { start: 0, end: 2 },
        { start: 3, end: 5 },
      ],
      gaps: [{ start: 2, end: 3, joinable: true }],
    } as never,
  ],
});

const marks = (units: number[]) => new Map([[0, units]]);

describe('sessions', () => {
  it('compares marks by their content', () => {
    expect(sameMarks(marks([0, 2]), marks([0, 2]))).toBe(true);
    expect(sameMarks(marks([0, 2]), marks([0, 1, 2]))).toBe(false);
    expect(sameMarks(marks([0]), marks([2]))).toBe(false);
    expect(sameMarks(marks([0]), new Map([[1, [0]]]))).toBe(false);
    expect(sameMarks(marks([0]), new Map())).toBe(false);
  });

  it('gives a document back as it was left, each one its own', () => {
    const sessions = createSessions();
    const first = sessions.open(doc('a'));
    const changed = { ...first, marks: marks([0]) };
    sessions.update('a', changed);

    expect(sessions.open(doc('b')).marks.size).toBe(0);
    expect(sessions.open(doc('a'))).toBe(changed);
  });

  it('knows when highlights exist only in memory', () => {
    const sessions = createSessions();
    const first = sessions.open(doc('a'));
    expect(sessions.hasUnsaved()).toBe(false);

    sessions.update('a', { ...first, marks: marks([0]) });
    expect(sessions.hasUnsaved()).toBe(true);

    // Undone: the same highlights as the file again.
    sessions.update('a', { ...first, marks: new Map() });
    expect(sessions.hasUnsaved()).toBe(false);

    sessions.update('a', { ...first, marks: marks([2]) });
    sessions.saved('a', marks([2]));
    expect(sessions.hasUnsaved()).toBe(false);
  });
});
