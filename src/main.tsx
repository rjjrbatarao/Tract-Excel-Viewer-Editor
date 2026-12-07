import React, { useEffect, useRef, useState } from 'react';
import { createRoot } from 'react-dom/client';
import { createUniver, LocaleType, mergeLocales, type IWorkbookData } from '@univerjs/presets';
import { UniverSheetsCorePreset } from '@univerjs/preset-sheets-core';
import enUS from '@univerjs/preset-sheets-core/locales/en-US';
import LuckyExcel from '@mertdeveci55/univer-import-export';
import XlsxPopulate from 'xlsx-populate/browser/xlsx-populate-no-encryption.min.js';
import '@univerjs/preset-sheets-core/lib/index.css';
import './style.css';
import { basicSnapshot } from './importFallback';

const MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
async function snapshotOf(blob: Blob, name: string): Promise<IWorkbookData> {
  let snapshot: IWorkbookData | undefined;
  try {
    await LuckyExcel.transformExcelToUniver(new File([blob], name, { type: MIME }), data => { snapshot = data; });
    if (!snapshot?.sheetOrder?.length) throw new Error('Converter returned no worksheets.');
  } catch (error) {
    console.warn('Full-format preview conversion failed; using basic preview.', error);
    return basicSnapshot(blob, name);
  }
  if (!snapshot || !snapshot.sheetOrder?.length) throw new Error('No worksheets could be read from this file.');
  snapshot.locale = LocaleType.EN_US;
  return snapshot;
}
function Viewer({ snapshot }: { snapshot: IWorkbookData }) {
  const host = useRef<HTMLDivElement>(null);
  useEffect(() => {
    if (!host.current) return;
    const container = document.createElement('div');
    container.style.height = '100%';
    host.current.append(container);
    const { univer, univerAPI } = createUniver({
      locale: LocaleType.EN_US,
      locales: { [LocaleType.EN_US]: mergeLocales(enUS) },
      presets: [UniverSheetsCorePreset({ container, header: false, toolbar: false })],
    });
    univerAPI.createWorkbook(snapshot).setEditable(false);
    return () => { queueMicrotask(() => { univer.dispose(); container.remove(); }); };
  }, [snapshot]);
  return <div className="sheet-host" ref={host} />;
}
async function sampleWorkbook() {
  const book = await XlsxPopulate.fromBlankAsync();
  const sheet = book.sheet(0).name('Project budget');
  sheet.range('A1:F1').merged(true).value('STUDIO NORTH  /  PROJECT BUDGET').style({ bold: true, fontSize: 16, fontColor: 'FFFFFF', fill: '183F35' });
  sheet.range('A2:F2').merged(true).value('Website redesign · Q1 2027 · All amounts in USD').style({ fontColor: '697D75' });
  sheet.range('A4:F4').value([['Category', 'Description', 'Quantity', 'Unit cost', 'Total', 'Status']]).style({ bold: true, fill: 'E5EDE8', fontColor: '244E40' });
  const rows = [ ['Strategy', 'Discovery & research', 1, 2400, null, 'Approved'], ['Design', 'Brand direction', 1, 1800, null, 'Approved'], ['Design', 'UI design / page', 8, 350, null, 'In progress'], ['Development', 'Frontend development', 40, 85, null, 'Planned'], ['Development', 'CMS integration', 12, 85, null, 'Planned'], ['Content', 'Copywriting / page', 8, 120, null, 'In progress'], ['Quality', 'Testing & accessibility', 10, 75, null, 'Planned'] ];
  sheet.range('A5:F11').value(rows).style({ fontColor: '344C42', fontSize: 11 });
  rows.forEach((_, i) => { sheet.cell(`E${i+5}`).formula(`C${i+5}*D${i+5}`); if (i % 2 === 0) sheet.range(`A${i+5}:F${i+5}`).style('fill','F5F8F6'); });
  sheet.range('A13:D13').merged(true).value('TOTAL PROJECT BUDGET');
  sheet.cell('E13').formula('SUM(E5:E11)');
  sheet.range('A13:F13').style({ bold: true, fill: 'E5EDE8' });
  sheet.range('D5:E13').style('numberFormat', '"$"#,##0.00');
  for (let row = 1; row <= 13; row++) sheet.row(row).height(row === 1 ? 48 : 32);
  sheet.column('A').width(20); sheet.column('B').width(29); sheet.column('C').width(13); sheet.column('D').width(16); sheet.column('E').width(18); sheet.column('F').width(19);
  book.addSheet('Notes').cell('A1').value('Try updating Project budget!D5 to 2800 using the cell editor.');
  return book;
}
function App() {
  const [book, setBook] = useState<any>(null);
  const [snapshot, setSnapshot] = useState<IWorkbookData | null>(null);
  const [name, setName] = useState('');
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState('');
  const [notice, setNotice] = useState('');
  const [sheet, setSheet] = useState('');
  const [cell, setCell] = useState('D5');
  const [kind, setKind] = useState('number');
  const [value, setValue] = useState('2800');
  const [edits, setEdits] = useState<string[]>([]);
  const [drag, setDrag] = useState(false);
  const fileInput = useRef<HTMLInputElement>(null);
  const lock = useRef(false);
  async function task(fn: () => Promise<void>) {
    if (lock.current) return;
    lock.current = true; setBusy(true); setError(''); setNotice('');
    try { await fn(); } catch (e) { setError(e instanceof Error ? e.message : 'Unable to process this workbook.'); }
    finally { lock.current = false; setBusy(false); }
  }
  async function install(next: any, filename: string) {
    const blob = await next.outputAsync({ type: 'blob' });
    const data = await snapshotOf(blob, filename);
    setBook(next); setSnapshot(data); setName(filename); setSheet(next.sheets()[0].name()); setEdits([]);
  }
  function open(file?: File) {
    if (!file) return;
    if (book && !window.confirm('Open another workbook? Download your changes first if you want to keep them.')) return;
    void task(async () => {
      if (!/\.xlsx$/i.test(file.name)) throw new Error('Please select an .xlsx file. Legacy .xls and macro-enabled files are not supported.');
      if (file.size > 25 * 1024 * 1024) throw new Error('Please use a workbook smaller than 25 MB.');
      const next = await XlsxPopulate.fromDataAsync(await file.arrayBuffer());
      await install(next, file.name);
      setNotice('Workbook opened locally. Your file never leaves this browser.');
    });
  }
  function demo() {
    if (book && !window.confirm('Replace this workbook with the example? Download your changes first.')) return;
    void task(async () => { await install(await sampleWorkbook(), 'Project budget.xlsx'); setNotice('Example ready. Try changing D5 to 2800.'); });
  }
  function apply(e: React.FormEvent) {
    e.preventDefault();
    void task(async () => {
      const address = cell.trim().toUpperCase();
      const match = /^([A-Z]{1,3})([1-9]\d*)$/.exec(address);
      const col = match?.[1].split('').reduce((n,c) => n*26+c.charCodeAt(0)-64,0) ?? 0;
      if (!match || col > 16384 || Number(match[2]) > 1048576) throw new Error('Enter a valid cell address, such as A1 or D5 (up to XFD1048576).');
      if (kind === 'number' && (value.trim() === '' || !Number.isFinite(Number(value)))) throw new Error('Enter a valid finite number.');
      if (kind === 'formula' && !value.replace(/^=/,'').trim()) throw new Error('Enter a formula, such as =SUM(A1:A5).');
      // Work on a copy: failed conversions never mutate the current workbook.
      const next = await XlsxPopulate.fromDataAsync(await book.outputAsync({ type: 'arraybuffer' }));
      const target = next.sheet(sheet).cell(address);
      if (kind === 'formula') target.formula(value.replace(/^=/, ''));
      else { target.formula(undefined); target.value(kind === 'clear' ? undefined : kind === 'number' ? Number(value) : kind === 'boolean' ? value === 'true' : value); }
      const data = await snapshotOf(await next.outputAsync({ type: 'blob' }), name);
      setBook(next); setSnapshot(data); setCell(address);
      setEdits(items => [`${sheet}!${address} → ${kind === 'clear' ? '(cleared)' : value}`, ...items]);
      setNotice(`${sheet}!${address} updated successfully.`);
    });
  }
  function download() { void task(async () => {
    const blob = await book.outputAsync({ type: 'blob' });
    const url = URL.createObjectURL(blob); const a = document.createElement('a');
    a.href=url; a.download=name.replace(/\.xlsx$/i,'')+'-edited.xlsx'; a.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000); setNotice('Download prepared. Your original file is unchanged.');
  }); }
  return <div className="app">
    <header><a className="brand" href="./"><span className="brand-icon">▦</span>tract<span className="brand-dot">.</span></a><span className="header-divider"/><span className="product">Excel workspace</span><span className="privacy"><i/>100% in your browser</span><a className="docs" href="https://github.com/dtjohnson/xlsx-populate" target="_blank" rel="noreferrer">Built with open source ↗</a></header>
    <main>
      <div className="heading"><div><div className="eyebrow">YOUR FILES. YOUR WORKSPACE.</div><h1>A clearer view of your spreadsheets<span>.</span></h1><p>Open an Excel file, make precise cell updates, and keep your data private.</p></div><div className="heading-mark">▦</div></div>
      <div className="workspace-title"><h2>Workbook workspace</h2><span className="pill">LOCAL SESSION</span><div className="actions"><button className="text-button" onClick={demo} disabled={busy}>↗ Try an example</button><button className="primary" onClick={()=>fileInput.current?.click()} disabled={busy}>↑ Open workbook</button></div></div>
      <input ref={fileInput} type="file" accept=".xlsx" hidden onChange={e=>{open(e.target.files?.[0]);e.target.value='';}} />
      <div className="workspace" onDragOver={e=>{e.preventDefault();setDrag(true);}} onDragLeave={()=>setDrag(false)} onDrop={e=>{e.preventDefault();setDrag(false);open(e.dataTransfer.files[0]);}}>
        {drag && <div className="drop-overlay">Drop your .xlsx workbook here</div>}
        <section className="viewer-pane"><div className="file-bar"><span className="file-icon">X</span><div><strong>{name || 'No workbook open'}</strong><small>{book ? `${book.sheets().length} worksheets · ${edits.length} cell updates` : 'Your next great spreadsheet starts here'}</small></div><span className="view-badge">◉ READ-ONLY PREVIEW</span></div>
          {snapshot ? <Viewer snapshot={snapshot}/> : <div className="empty"><div className="empty-art"><span>▦</span><i>.xlsx</i></div><h2>A little clarity, cell by cell.</h2><p>Drag your Excel workbook here, or open a file<br/>to explore every sheet and update its values.</p><button className="primary" disabled={busy} onClick={()=>fileInput.current?.click()}>↑ Choose an Excel file</button><small>.xlsx files up to 25 MB · No upload required</small><div className="or"><span/>or get a feel for the workspace<span/></div><button className="example" onClick={demo} disabled={busy}><span>▤</span><div><strong>Project budget.xlsx</strong><small>Explore a ready-to-use example</small></div><b>↗</b></button></div>}
          <div className="viewer-footer"><span><i/> {busy ? 'Processing locally…' : snapshot ? 'Ready to explore' : 'Waiting for a workbook'}</span><span>{snapshot?.id.startsWith('fallback-') ? 'Basic preview · formatting may differ' : 'Powered by Univer'}</span></div></section>
        <aside><div className="editor-title"><span>⌘</span><h2>Cell editor</h2><span className="mini-pill">PROGRAMMATIC</span></div><p className="aside-intro">Small changes. Precise control.<br/>Update a cell without touching the rest.</p>
          <form onSubmit={apply}><fieldset disabled={!book || busy}><label>Worksheet<select value={sheet} onChange={e=>setSheet(e.target.value)}>{!book && <option>Select a worksheet</option>}{book?.sheets().map((s:any)=><option key={s.name()}>{s.name()}</option>)}</select></label><div className="form-row"><label>Cell address<input value={cell} onChange={e=>setCell(e.target.value)} placeholder="e.g. A1"/></label><label>Value type<select value={kind} onChange={e=>{setKind(e.target.value);if(e.target.value==='boolean')setValue('true');}}><option value="number">Number</option><option value="text">Text</option><option value="boolean">Boolean</option><option value="formula">Formula</option><option value="clear">Clear cell</option></select></label></div><label>New value{kind==='boolean'?<select value={value} onChange={e=>setValue(e.target.value)}><option value="true">true</option><option value="false">false</option></select>:<textarea disabled={!book||busy||kind==='clear'} value={value} onChange={e=>setValue(e.target.value)} placeholder="Enter the new cell value" rows={3}/>}</label><div className="hint">ⓘ {kind==='formula'?'Excel recalculates formulas when opened.':'Formatting is preserved. Only the value changes.'}</div><button className="apply" type="submit">↳ Apply cell update</button></fieldset></form>
          <div className="history"><div className="section-label">SESSION UPDATES <span>{edits.length.toString().padStart(2,'0')}</span></div>{edits.length ? <ul>{edits.slice(0,5).map((edit,i)=><li key={i}><span>✓</span>{edit}</li>)}</ul> : <p>Your cell updates will appear here.<br/>Every change stays in this session.</p>}</div><div className="download-box"><button onClick={download} disabled={!book||busy}>↓ Download .xlsx</button><p>Save a new copy. Keep your original.</p></div>
        </aside>
        {busy && <div className="busy-overlay"><span className="spinner"/>Processing workbook locally…</div>}
      </div>
      {(error || notice) && <div role={error?'alert':'status'} className={`message ${error?'error':''}`}>{error?'!':'✓'} {error||notice}</div>}
      <div className="bottom-notes"><span>♧ <b>Private by design.</b> Your files never leave your device.</span><span>Univer for viewing <i>·</i> xlsx-populate for editing</span></div>
    </main><footer><span>TRACT / A SIMPLER SPREADSHEET WORKFLOW</span><span>No accounts. No servers. Just your data.</span></footer>
  </div>;
}
createRoot(document.getElementById('root')!).render(<React.StrictMode><App/></React.StrictMode>);
