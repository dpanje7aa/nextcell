/**
 * Excel-like formula bar on CodeMirror 6: coloured reference tokens (matched
 * by outlines in the grids), Enter commits, Esc cancels.
 */
import { useEffect, useRef, useState } from 'react';
import { Compartment, EditorState, Prec, RangeSetBuilder } from '@codemirror/state';
import { Decoration, EditorView, keymap, placeholder, ViewPlugin, type DecorationSet, type ViewUpdate } from '@codemirror/view';
import { defaultKeymap, history, historyKeymap } from '@codemirror/commands';
import { tokenize } from '@shared/formulaLexer';
import type { CellData } from '@shared/ipc';
import { getState, setState, useReadOnly, useStore } from '../store';

const marks = new Map<string, Decoration>();
const mark = (cls: string) => {
  if (!marks.has(cls)) marks.set(cls, Decoration.mark({ class: cls }));
  return marks.get(cls)!;
};

function decorate(view: EditorView): DecorationSet {
  const b = new RangeSetBuilder<Decoration>();
  const text = view.state.doc.toString();
  if (!text.startsWith('=')) return b.finish();
  const defSheet = getState().selection?.sheet ?? '';
  const order: string[] = [];
  for (const t of tokenize(text)) {
    let cls: string | null = null;
    if (t.type === 'ref') {
      const key = `${(t.sheet ?? defSheet).toLowerCase()}!${t.range}`;
      let idx = order.indexOf(key);
      if (idx < 0) idx = order.push(key) - 1;
      cls = `tok-ref ref-c${idx % 8}`;
    } else if (t.type === 'func') cls = 'tok-func';
    else if (t.type === 'number') cls = 'tok-num';
    else if (t.type === 'string') cls = 'tok-str';
    else if (t.type === 'error') cls = 'tok-err';
    else if (t.type === 'op') cls = 'tok-op';
    if (cls && t.end > t.start) b.add(t.start, t.end, mark(cls));
  }
  return b.finish();
}

const refColours = ViewPlugin.fromClass(
  class {
    decorations: DecorationSet;
    constructor(view: EditorView) {
      this.decorations = decorate(view);
    }
    update(u: ViewUpdate) {
      if (u.docChanged || u.focusChanged) this.decorations = decorate(u.view);
    }
  },
  { decorations: (v) => v.decorations },
);

function inputOf(c: CellData | null): string {
  if (!c) return '';
  if (c.formula) return c.formula;
  if (c.type === 'empty' || c.value === null) return '';
  if (c.type === 'boolean') return c.value ? 'TRUE' : 'FALSE';
  return String(c.value);
}

/** Read-only while the workbook loads (formulas can still be read and selected). */
const editable = new Compartment();
const editableExt = (on: boolean) => [EditorState.readOnly.of(!on), EditorView.contentAttributes.of({ 'aria-readonly': on ? 'false' : 'true' })];

export function FormulaBar() {
  const host = useRef<HTMLDivElement>(null);
  const view = useRef<EditorView | null>(null);
  const ro = useReadOnly();
  const selection = useStore((s) => s.selection);
  const revision = useStore((s) => s.revision);
  const focusFormula = useStore((s) => s.focusFormula);
  const [cell, setCell] = useState<CellData | null>(null);
  const [dirty, setDirty] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const committed = useRef('');
  const actions = useRef({ commit: () => {}, cancel: () => {} });

  const setDoc = (text: string) => {
    const v = view.current;
    if (!v) return;
    v.dispatch({ changes: { from: 0, to: v.state.doc.length, insert: text } });
  };

  actions.current.commit = async () => {
    const v = view.current;
    const sel = getState().selection;
    if (!v || !sel) return;
    const text = v.state.doc.toString();
    setDirty(false);
    v.contentDOM.blur();
    if (text === committed.current || getState().workbook?.readOnly) return;
    try {
      await window.api.setCell(sel.sheet, sel.ref, text);
      setError(null);
    } catch (e) {
      setError((e as Error).message.replace(/^Error invoking remote method '[^']+': (Error: )?/, ''));
      setDoc(committed.current);
    }
  };
  actions.current.cancel = () => {
    setDoc(committed.current);
    setDirty(false);
    setState({ highlightSource: committed.current || null });
    view.current?.contentDOM.blur();
  };

  useEffect(() => {
    const v = new EditorView({
      parent: host.current!,
      state: EditorState.create({
        doc: '',
        extensions: [
          history(),
          Prec.highest(
            keymap.of([
              { key: 'Enter', run: () => (void actions.current.commit(), true) },
              { key: 'Escape', run: () => (actions.current.cancel(), true) },
            ]),
          ),
          keymap.of([...defaultKeymap, ...historyKeymap]),
          EditorState.transactionFilter.of((tr) => (tr.newDoc.lines > 1 ? [] : tr)),
          refColours,
          editable.of(editableExt(true)),
          placeholder('Select a cell to see or edit its formula'),
          EditorView.contentAttributes.of({ 'data-testid': 'formula-editor', 'aria-label': 'Formula' }),
          EditorView.updateListener.of((u) => {
            if (!u.docChanged) return;
            const text = u.state.doc.toString();
            if (u.transactions.some((t) => t.isUserEvent('input') || t.isUserEvent('delete') || t.isUserEvent('undo') || t.isUserEvent('redo'))) setDirty(true);
            setState({ highlightSource: text.startsWith('=') ? text : null });
          }),
        ],
      }),
    });
    view.current = v;
    return () => v.destroy();
  }, []);

  // Load the selected cell (and refresh after recalcs) unless mid-edit.
  useEffect(() => {
    let alive = true;
    if (!selection) {
      setCell(null);
      committed.current = '';
      setDoc('');
      return;
    }
    void window.api
      .getCell(selection.sheet, selection.ref)
      .then((c) => {
        if (!alive) return;
        setCell(c);
        const text = inputOf(c);
        if (!dirty || committed.current !== text) {
          committed.current = text;
          if (!dirty) setDoc(text);
        }
      })
      .catch(() => alive && setCell(null));
    return () => {
      alive = false;
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [selection?.sheet, selection?.ref, revision]);

  useEffect(() => {
    setDirty(false);
    setError(null);
  }, [selection?.sheet, selection?.ref]);

  useEffect(() => {
    view.current?.dispatch({ effects: editable.reconfigure(editableExt(!ro)) });
  }, [!!ro]);

  useEffect(() => {
    if (focusFormula && view.current) {
      view.current.focus();
      view.current.dispatch({ selection: { anchor: view.current.state.doc.length } });
    }
  }, [focusFormula]);

  return (
    <div className="formulabar">
      <div className="namebox" data-testid="namebox" title={selection ? `${selection.sheet}!${selection.ref}` : ''}>
        {selection ? `${selection.sheet}!${selection.ref}` : '—'}
      </div>
      <div className="fx">fx</div>
      <div className="fbar-editor" ref={host} />
      {ro && (
        <span className="fbar-readonly" data-testid="formula-readonly" title={ro.reason}>
          read-only
        </span>
      )}
      {error ? (
        <div className="fbar-hint" style={{ color: 'var(--neg)' }} data-testid="formula-error">
          {error}
        </div>
      ) : dirty ? (
        <div className="fbar-hint">Enter to apply · Esc to cancel</div>
      ) : cell?.arrayRange && !cell.formula ? (
        <div className="fbar-hint" data-testid="formula-array-hint" title={`This cell is part of the array formula in ${cell.arrayRange}; edit that formula's first cell instead.`}>
          = {cell.formatted || '(empty)'} · part of the array formula in {cell.arrayRange.split(':')[0]}
        </div>
      ) : cell ? (
        <div className="fbar-hint num" data-testid="formula-value">
          = {cell.formatted || '(empty)'}
          {cell.formatFallback ? <span title="This number format is not reproduced; the value is shown in General format."> · General format</span> : null}
        </div>
      ) : null}
      <div className="fbar-actions">
        <button className="iconbtn" title="Cancel (Esc)" disabled={!dirty} onClick={() => actions.current.cancel()} aria-label="Cancel edit">
          <svg width="12" height="12" viewBox="0 0 12 12"><path d="M3 3l6 6M9 3l-6 6" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" /></svg>
        </button>
        <button className="iconbtn" title="Apply (Enter)" disabled={!dirty} onClick={() => void actions.current.commit()} aria-label="Apply edit">
          <svg width="13" height="13" viewBox="0 0 13 13"><path d="M2.5 7l3 3 5-6.5" stroke="currentColor" strokeWidth="1.6" fill="none" strokeLinecap="round" strokeLinejoin="round" /></svg>
        </button>
      </div>
    </div>
  );
}
