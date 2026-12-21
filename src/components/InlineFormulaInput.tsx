import {
  forwardRef,
  useImperativeHandle,
  useLayoutEffect,
  useRef,
} from 'react';
import {
  buildHighlightedFormulaHtml,
  normalizeFormulaInputText,
} from '../utils/formulaBidi';

export interface InlineFormulaInputHandle {
  focus: () => void;
  focusAtOffset: (offset: number) => void;
}

interface InlineFormulaInputProps {
  id?: string;
  value: string;
  onChange: (next: string) => void;
  onCursorChange?: (offset: number) => void;
  onSubmit?: () => void;
  onEscape?: () => void;
  placeholder?: string;
  ariaLabel?: string;
  required?: boolean;
  className?: string;
}

function getSelectionOffsets(root: HTMLElement): { start: number; end: number } | null {
  const sel = window.getSelection();
  if (!sel || sel.rangeCount === 0) return null;
  const range = sel.getRangeAt(0);
  if (!root.contains(range.startContainer) || !root.contains(range.endContainer)) {
    return null;
  }
  const preStart = document.createRange();
  preStart.selectNodeContents(root);
  preStart.setEnd(range.startContainer, range.startOffset);
  const start = normalizeFormulaInputText(preStart.toString()).length;

  const preEnd = document.createRange();
  preEnd.selectNodeContents(root);
  preEnd.setEnd(range.endContainer, range.endOffset);
  const end = normalizeFormulaInputText(preEnd.toString()).length;

  return { start: Math.min(start, end), end: Math.max(start, end) };
}

function setCaretOffset(root: HTMLElement, targetOffset: number): void {
  const sel = window.getSelection();
  if (!sel) return;

  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
  let currentOffset = 0;
  let lastTextNode: Text | null = null;
  let node = walker.nextNode() as Text | null;

  while (node) {
    lastTextNode = node;
    const len = node.textContent?.length ?? 0;
    if (targetOffset <= currentOffset + len) {
      const localOffset = Math.max(0, Math.min(len, targetOffset - currentOffset));
      const range = document.createRange();
      range.setStart(node, localOffset);
      range.collapse(true);
      sel.removeAllRanges();
      sel.addRange(range);
      return;
    }
    currentOffset += len;
    node = walker.nextNode() as Text | null;
  }

  const range = document.createRange();
  if (lastTextNode) {
    range.setStart(lastTextNode, lastTextNode.textContent?.length ?? 0);
  } else {
    range.setStart(root, 0);
  }
  range.collapse(true);
  sel.removeAllRanges();
  sel.addRange(range);
}

/**
 * Single-line, Excel-style inline formula editor with live syntax coloring and
 * BiDi-isolated Arabic string literals (<bdi dir="rtl">). Adjacent Arabic arguments
 * stay in exact left-to-right order while typing, clicking, selecting, and editing,
 * with zero hidden Unicode control characters stored or copied.
 */
export const InlineFormulaInput = forwardRef<
  InlineFormulaInputHandle,
  InlineFormulaInputProps
>(function InlineFormulaInput(
  {
    id,
    value,
    onChange,
    onCursorChange,
    onSubmit,
    onEscape,
    placeholder = '',
    ariaLabel = 'شريط تعديل المعادلة',
    required = false,
    className = '',
  },
  ref
) {
  const editorRef = useRef<HTMLDivElement>(null);
  const isComposingRef = useRef(false);
  const pendingCaretRef = useRef<number | null>(null);
  const lastHtmlRef = useRef<string | null>(null);

  useImperativeHandle(ref, () => ({
    focus: () => {
      editorRef.current?.focus();
    },
    focusAtOffset: (offset: number) => {
      const el = editorRef.current;
      if (!el) return;
      pendingCaretRef.current = offset;
      el.focus();
      setCaretOffset(el, offset);
    },
  }));

  useLayoutEffect(() => {
    const el = editorRef.current;
    if (!el || isComposingRef.current) return;

    const nextHtml = buildHighlightedFormulaHtml(value);
    const currentPlain = normalizeFormulaInputText(el.textContent || '');
    const needsUpdate = nextHtml !== lastHtmlRef.current || currentPlain !== value;

    if (needsUpdate) {
      const isFocused = document.activeElement === el;
      const savedOffset =
        pendingCaretRef.current ??
        (isFocused ? getSelectionOffsets(el)?.end ?? null : null);

      el.innerHTML = nextHtml;
      lastHtmlRef.current = nextHtml;

      if (isFocused && savedOffset !== null) {
        setCaretOffset(el, Math.min(savedOffset, value.length));
      }
      pendingCaretRef.current = null;
    } else if (pendingCaretRef.current !== null && document.activeElement === el) {
      setCaretOffset(el, Math.min(pendingCaretRef.current, value.length));
      pendingCaretRef.current = null;
    }
  }, [value]);

  const emitChangeFromDom = () => {
    const el = editorRef.current;
    if (!el) return;
    const raw = el.textContent || '';
    const clean = normalizeFormulaInputText(raw);
    const offsets = getSelectionOffsets(el);
    if (offsets) {
      pendingCaretRef.current = offsets.end;
      onCursorChange?.(offsets.end);
    }
    onChange(clean);
  };

  const handleInput = () => {
    if (isComposingRef.current) return;
    emitChangeFromDom();
  };

  const handleCompositionStart = () => {
    isComposingRef.current = true;
  };

  const handleCompositionEnd = () => {
    isComposingRef.current = false;
    emitChangeFromDom();
  };

  const handlePaste = (e: React.ClipboardEvent<HTMLDivElement>) => {
    e.preventDefault();
    const el = editorRef.current;
    if (!el) return;
    const pasted = normalizeFormulaInputText(e.clipboardData.getData('text/plain'));
    const offsets = getSelectionOffsets(el) || { start: value.length, end: value.length };
    const next = `${value.slice(0, offsets.start)}${pasted}${value.slice(offsets.end)}`;
    const nextCaret = offsets.start + pasted.length;
    pendingCaretRef.current = nextCaret;
    onCursorChange?.(nextCaret);
    onChange(next);
  };

  const handleCopyOrCut = (e: React.ClipboardEvent<HTMLDivElement>, isCut: boolean) => {
    const el = editorRef.current;
    if (!el) return;
    const offsets = getSelectionOffsets(el);
    if (!offsets || offsets.start === offsets.end) return;
    e.preventDefault();
    const selectedText = normalizeFormulaInputText(value.slice(offsets.start, offsets.end));
    e.clipboardData.setData('text/plain', selectedText);
    if (isCut) {
      const next = `${value.slice(0, offsets.start)}${value.slice(offsets.end)}`;
      pendingCaretRef.current = offsets.start;
      onCursorChange?.(offsets.start);
      onChange(next);
    }
  };

  const handleKeyDown = (e: React.KeyboardEvent<HTMLDivElement>) => {
    if (isComposingRef.current) return;
    if (e.key === 'Enter') {
      e.preventDefault();
      onSubmit?.();
    } else if (e.key === 'Escape') {
      onEscape?.();
    }
  };

  const reportCursor = () => {
    const el = editorRef.current;
    if (!el) return;
    const offsets = getSelectionOffsets(el);
    if (offsets) {
      onCursorChange?.(offsets.end);
    }
  };

  return (
    <div dir="ltr" className="relative flex-1 min-w-0">
      {!value && placeholder && (
        <span
          aria-hidden="true"
          className="pointer-events-none select-none absolute inset-y-0 left-0 right-0 flex items-center overflow-hidden whitespace-nowrap font-mono text-slate-400 dark:text-slate-500 text-inherit px-0"
        >
          <span className="truncate">{placeholder}</span>
        </span>
      )}
      <div
        ref={editorRef}
        id={id}
        role="textbox"
        aria-label={ariaLabel}
        aria-multiline="false"
        aria-required={required || undefined}
        contentEditable
        suppressContentEditableWarning
        spellCheck={false}
        autoCorrect="off"
        autoCapitalize="off"
        dir="ltr"
        onInput={handleInput}
        onCompositionStart={handleCompositionStart}
        onCompositionEnd={handleCompositionEnd}
        onPaste={handlePaste}
        onCopy={(e) => handleCopyOrCut(e, false)}
        onCut={(e) => handleCopyOrCut(e, true)}
        onKeyDown={handleKeyDown}
        onKeyUp={reportCursor}
        onClick={reportCursor}
        className={`formula-ltr w-full min-w-0 whitespace-pre overflow-x-auto bg-transparent text-left text-slate-900 dark:text-white focus:outline-none min-h-[1.5em] ${className}`}
      />
    </div>
  );
});
