/**
 * Files dragged onto the window (phase 7.1). Without this, a dropped file makes
 * the browser leave the app and open it, and the highlights in memory are lost.
 */
import { useEffect, useState } from 'react';

const hasFiles = (event: DragEvent) => event.dataTransfer?.types.includes('Files') ?? false;

/**
 * @param onFile receives the first dropped file; `null` refuses drops.
 * @returns true while files are being dragged over a window that accepts them.
 */
export function useFileDrop(onFile: ((file: File) => void) | null): boolean {
  const [dragging, setDragging] = useState(false);

  useEffect(() => {
    // dragenter / dragleave fire for every element crossed: count them.
    let depth = 0;
    const end = () => {
      depth = 0;
      setDragging(false);
    };
    const onEnter = (event: DragEvent) => {
      if (!hasFiles(event)) return;
      event.preventDefault();
      depth += 1;
      if (onFile) setDragging(true);
    };
    const onOver = (event: DragEvent) => {
      if (!hasFiles(event)) return;
      event.preventDefault();
      event.dataTransfer!.dropEffect = onFile ? 'copy' : 'none';
    };
    const onLeave = (event: DragEvent) => {
      if (!hasFiles(event)) return;
      depth -= 1;
      if (depth <= 0) end();
    };
    const onDrop = (event: DragEvent) => {
      if (!hasFiles(event)) return;
      event.preventDefault();
      end();
      const file = event.dataTransfer!.files[0];
      if (file) onFile?.(file);
    };

    window.addEventListener('dragenter', onEnter);
    window.addEventListener('dragover', onOver);
    window.addEventListener('dragleave', onLeave);
    window.addEventListener('drop', onDrop);
    return () => {
      window.removeEventListener('dragenter', onEnter);
      window.removeEventListener('dragover', onOver);
      window.removeEventListener('dragleave', onLeave);
      window.removeEventListener('drop', onDrop);
      end();
    };
  }, [onFile]);

  return dragging;
}
