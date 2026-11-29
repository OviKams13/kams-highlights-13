import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { createAutosave } from './autosave';

beforeEach(() => vi.useFakeTimers());
afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

const after = (ms: number) => vi.advanceTimersByTimeAsync(ms);
const sorted = (calls: number[][]) => calls.map((batch) => [...batch].sort((a, b) => a - b));

function setup() {
  const save = vi.fn<(paragraphs: number[]) => Promise<void>>().mockResolvedValue();
  const onChange = vi.fn();
  const autosave = createAutosave(save, onChange);
  const written = () => sorted(save.mock.calls.map(([batch]) => batch));
  return { autosave, save, onChange, written };
}

describe('autosave', () => {
  it('writes a paragraph 300 ms after its last change', async () => {
    const { autosave, written } = setup();
    autosave.change(1);
    await after(200);
    autosave.change(1);
    await after(299);
    expect(written()).toEqual([]);
    expect(autosave.state()).toBe('saving');
    await after(1);
    expect(written()).toEqual([[1]]);
    expect(autosave.state()).toBe('saved');
    expect(autosave.idle()).toBe(true);
  });

  it('delays each paragraph on its own', async () => {
    const { autosave, written } = setup();
    autosave.change(1);
    await after(200);
    autosave.change(2);
    await after(100); // paragraph 1 is not held back by paragraph 2
    expect(written()).toEqual([[1]]);
    expect(autosave.state()).toBe('saving');
    await after(200);
    expect(written()).toEqual([[1], [2]]);
  });

  it('writes the paragraphs changed together in one write', async () => {
    const { autosave, written } = setup();
    for (const paragraph of [3, 1, 2]) autosave.change(paragraph);
    await after(300);
    expect(written()).toEqual([[1, 2, 3]]);
  });

  it('writes everything at once on flush, and waits for the end', async () => {
    const { autosave, save, written } = setup();
    let end = () => {};
    save.mockImplementation(() => new Promise<void>((resolve) => (end = resolve)));
    autosave.change(1);
    autosave.change(2);
    let flushed = false;
    void autosave.flush().then(() => (flushed = true));
    expect(written()).toEqual([[1, 2]]);
    await after(0);
    expect(flushed).toBe(false);
    expect(autosave.idle()).toBe(false);
    end();
    await after(1000);
    expect(flushed).toBe(true);
    expect(written()).toEqual([[1, 2]]); // the timer was stopped
  });

  it('keeps a failed paragraph for the next write, without trying in a loop', async () => {
    vi.spyOn(console, 'error').mockImplementation(() => {});
    const { autosave, save, written, onChange } = setup();
    save.mockRejectedValueOnce(new Error('full'));
    autosave.change(1);
    await after(5000);
    expect(written()).toEqual([[1]]);
    expect(autosave.state()).toBe('unavailable');
    expect(autosave.idle()).toBe(false);
    expect(onChange).toHaveBeenCalled();

    autosave.change(2);
    expect(autosave.state()).toBe('unavailable'); // no flicker before a success
    await after(300);
    expect(written()).toEqual([[1], [1, 2]]);
    expect(autosave.state()).toBe('saved');
    expect(autosave.idle()).toBe(true);
  });

  it('tries the failed paragraphs again on flush', async () => {
    vi.spyOn(console, 'error').mockImplementation(() => {});
    const { autosave, save, written } = setup();
    save.mockRejectedValueOnce(new Error('full'));
    autosave.change(4);
    await autosave.flush();
    await autosave.flush();
    expect(written()).toEqual([[4], [4]]);
    expect(autosave.idle()).toBe(true);
  });
});
