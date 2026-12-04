/**
 * Edit a chart's data, like PowerPoint's Edit Data sheet: categories down, series across. The
 * chart kind can be changed for charts made in Pinax; a chart from the file keeps its kind and
 * formatting, and only its data, title, legend and labels change.
 */
import { useEffect, useId, useRef, useState } from 'react';
import { CHART_KINDS, chartProblem, type ChartData, type ChartKind } from './pptx/chart';

interface Props {
  /** The chart to edit, or null while closed. */
  data: ChartData | null;
  /** The kind can change (a chart made in Pinax). */
  kindEditable: boolean;
  onCancel(): void;
  onSave(next: ChartData): void;
}

const parse = (s: string): number | null => {
  const t = s.trim().replace(/,/g, '');
  if (!t) return null;
  const n = Number(t);
  return Number.isFinite(n) ? n : NaN;
};

export function ChartEditor({ data, kindEditable, onCancel, onSave }: Props) {
  const ref = useRef<HTMLDialogElement>(null);
  const uid = useId();
  const [d, setD] = useState<ChartData | null>(data);
  // The cells as typed, so "1." or "-" can be typed on the way to a number.
  const [text, setText] = useState<Record<string, string>>({});
  const [error, setError] = useState('');

  useEffect(() => {
    const dlg = ref.current;
    if (!dlg) return;
    if (data && !dlg.open) {
      setD(structuredClone(data));
      setText({});
      setError('');
      dlg.showModal();
    }
    if (!data && dlg.open) dlg.close();
  }, [data]);

  if (!d) return <dialog ref={ref} className="confirm px-chart-editor" />;
  const scatter = d.kind === 'scatter';
  const rows = scatter ? Math.max(1, ...d.series.map((s) => Math.max(s.values.length, s.x?.length ?? 0))) : d.categories.length;
  const set = (fn: (c: ChartData) => void) =>
    setD((prev) => {
      const c = structuredClone(prev!);
      fn(c);
      return c;
    });
  const cellVal = (key: string, v: number | null | undefined) => text[key] ?? (v === null || v === undefined ? '' : String(v));
  const onNum = (key: string, raw: string, put: (c: ChartData, v: number | null) => void) => {
    setText((t) => ({ ...t, [key]: raw }));
    const v = parse(raw);
    if (!Number.isNaN(v)) set((c) => put(c, v));
  };
  const bad = Object.entries(text).filter(([, v]) => Number.isNaN(parse(v)));

  const addRow = () =>
    set((c) => {
      if (scatter) {
        c.series.forEach((s) => {
          s.values.push(null);
          if (s.x) s.x.push(null);
        });
        if (c.series[0] && !c.series[0].x) c.series[0].x = [];
        return;
      }
      c.categories.push(`Category ${c.categories.length + 1}`);
      c.series.forEach((s) => s.values.push(null));
    });
  const removeRow = (i: number) =>
    set((c) => {
      c.categories.splice(i, 1);
      c.series.forEach((s) => {
        s.values.splice(i, 1);
        s.x?.splice(i, 1);
        if (s.pointColors) {
          const pc: Record<number, string> = {};
          for (const [k, v] of Object.entries(s.pointColors)) {
            const n = Number(k);
            if (n < i) pc[n] = v;
            else if (n > i) pc[n - 1] = v;
          }
          s.pointColors = pc;
        }
      });
    });
  const addSeries = () =>
    set((c) => {
      c.series.push({ name: `Series ${c.series.length + 1}`, values: new Array(rows).fill(null), color: null });
    });
  const removeSeries = (k: number) => set((c) => void c.series.splice(k, 1));

  const save = () => {
    if (bad.length) {
      setError('Some cells are not numbers. Fix the cells marked in red, or empty them.');
      return;
    }
    const problem = chartProblem(d);
    if (problem) {
      setError(problem);
      return;
    }
    onSave(d);
  };

  return (
    <dialog
      ref={ref}
      className="confirm px-chart-editor"
      aria-labelledby={`${uid}-title`}
      onCancel={(e) => {
        e.preventDefault();
        onCancel();
      }}
    >
      <h2 id={`${uid}-title`}>Edit chart data</h2>
      <div className="px-chart-editor__opts">
        <label>
          Title{' '}
          <input value={d.title ?? ''} onChange={(e) => set((c) => void (c.title = e.target.value || null))} placeholder="No title" />
        </label>
        <label>
          Kind{' '}
          <select
            value={d.kind}
            disabled={!kindEditable}
            title={kindEditable ? undefined : 'A chart from the file keeps its kind and formatting'}
            onChange={(e) =>
              set((c) => {
                const k = e.target.value as ChartKind;
                if ((k === 'scatter') !== (c.kind === 'scatter')) {
                  // Categories and x values are different things: carry the numbers over where they fit.
                  if (k === 'scatter') {
                    c.series.forEach((s) => (s.x = c.categories.map((cat, i) => (Number.isFinite(Number(cat)) ? Number(cat) : i + 1))));
                    c.categories = [];
                  } else {
                    const n = Math.max(...c.series.map((s) => s.values.length));
                    c.categories = Array.from({ length: n }, (_, i) => String(c.series[0]?.x?.[i] ?? i + 1));
                    c.series.forEach((s) => delete s.x);
                  }
                }
                c.kind = k;
              })
            }
          >
            {CHART_KINDS.map((k) => (
              <option key={k.kind} value={k.kind}>
                {k.label}
              </option>
            ))}
          </select>
        </label>
        {(d.kind === 'column' || d.kind === 'bar' || d.kind === 'line' || d.kind === 'area') && (
          <label>
            Layout{' '}
            <select value={d.grouping} disabled={!kindEditable} onChange={(e) => set((c) => void (c.grouping = e.target.value as ChartData['grouping']))}>
              <option value="clustered">{d.kind === 'line' || d.kind === 'area' ? 'Standard' : 'Clustered'}</option>
              <option value="stacked">Stacked</option>
              <option value="percentStacked">100% stacked</option>
            </select>
          </label>
        )}
        <label>
          <input type="checkbox" checked={!!d.legend} onChange={(e) => set((c) => void (c.legend = e.target.checked ? 'b' : null))} /> Legend
        </label>
        <label>
          <input type="checkbox" checked={d.labels} onChange={(e) => set((c) => void (c.labels = e.target.checked))} /> Data labels
        </label>
      </div>
      <div className="px-chart-editor__grid" role="region" aria-label="Chart data" tabIndex={0}>
        <table>
          <thead>
            <tr>
              <th>{scatter ? 'X values' : ''}</th>
              {d.series.map((s, k) => (
                <th key={k}>
                  <input aria-label={`Series ${k + 1} name`} value={s.name} onChange={(e) => set((c) => void (c.series[k].name = e.target.value))} />
                  <button type="button" className="px-chart-editor__x" aria-label={`Remove series ${s.name}`} disabled={d.series.length <= 1} onClick={() => removeSeries(k)}>
                    ×
                  </button>
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {Array.from({ length: rows }, (_, i) => (
              <tr key={i}>
                <th>
                  {scatter ? (
                    <input
                      aria-label={`X value ${i + 1}`}
                      className={Number.isNaN(parse(text[`x${i}`] ?? '0')) ? 'is-bad' : ''}
                      value={cellVal(`x${i}`, d.series[0]?.x?.[i])}
                      onChange={(e) =>
                        onNum(`x${i}`, e.target.value, (c, v) =>
                          c.series.forEach((s) => {
                            s.x ??= [];
                            s.x[i] = v;
                          }),
                        )
                      }
                    />
                  ) : (
                    <input aria-label={`Category ${i + 1} name`} value={d.categories[i] ?? ''} onChange={(e) => set((c) => void (c.categories[i] = e.target.value))} />
                  )}
                  <button type="button" className="px-chart-editor__x" aria-label={`Remove row ${i + 1}`} disabled={rows <= 1} onClick={() => removeRow(i)}>
                    ×
                  </button>
                </th>
                {d.series.map((s, k) => {
                  const key = `${k}:${i}`;
                  return (
                    <td key={k}>
                      <input
                        aria-label={`${s.name}, ${scatter ? `point ${i + 1}` : (d.categories[i] ?? '')}`}
                        inputMode="decimal"
                        className={Number.isNaN(parse(text[key] ?? '0')) ? 'is-bad' : ''}
                        value={cellVal(key, s.values[i])}
                        onChange={(e) => onNum(key, e.target.value, (c, v) => void (c.series[k].values[i] = v))}
                      />
                    </td>
                  );
                })}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <div className="px-chart-editor__more">
        <button type="button" className="btn btn--outline" onClick={addRow}>
          Add {scatter ? 'point' : 'category'}
        </button>
        <button type="button" className="btn btn--outline" onClick={addSeries} disabled={(d.kind === 'pie' || d.kind === 'doughnut') && d.series.length >= 1}>
          Add series
        </button>
      </div>
      {error && (
        <p className="px-chart-editor__error" role="alert">
          {error}
        </p>
      )}
      <div className="confirm__actions">
        <button type="button" className="btn btn--outline" onClick={onCancel}>
          Cancel
        </button>
        <button type="button" className="btn btn--pptx" onClick={save}>
          Apply
        </button>
      </div>
    </dialog>
  );
}
