import { act, cleanup, render, screen } from '@testing-library/react';
import { afterEach, expect, it, vi } from 'vitest';
import { Toast, TOAST_MS } from './Toast';

afterEach(() => {
  cleanup();
  vi.useRealTimers();
});

const text = () => screen.getByRole('status').textContent;

it('asks to be removed after 3 s, counted again for a new message', () => {
  vi.useFakeTimers();
  const onDone = vi.fn();
  const view = render(<Toast message={{ id: 1, text: 'Downloaded a.docx' }} onDone={onDone} />);
  expect(TOAST_MS).toBe(3000);
  expect(text()).toBe('Downloaded a.docx');

  act(() => void vi.advanceTimersByTime(2000));
  view.rerender(<Toast message={{ id: 2, text: 'Downloaded a.docx' }} onDone={onDone} />);
  act(() => void vi.advanceTimersByTime(2999));
  expect(onDone).not.toHaveBeenCalled();
  act(() => void vi.advanceTimersByTime(1));
  expect(onDone).toHaveBeenCalledTimes(1);
});

it('keeps an empty live region when there is no message', () => {
  render(<Toast message={null} onDone={() => {}} />);
  expect(text()).toBe('');
});
