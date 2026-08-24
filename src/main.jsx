import React, { useMemo, useRef, useState } from 'react';
import { createRoot } from 'react-dom/client';
import * as XLSX from 'xlsx';
import JSZip from 'jszip';
import { Download, FileSpreadsheet, ImagePlus, Plus, Trash2, Upload, Sparkles, ChevronLeft, ChevronRight } from 'lucide-react';
import './styles.css';

const backgrounds = [
  { name: '典雅蓝金', url: '/backgrounds/classic-blue.svg' },
  { name: '玫瑰金', url: '/backgrounds/rose-gold.svg' },
  { name: '森系荣誉', url: '/backgrounds/forest.svg' },
];
const initialTexts = [
  { id: 'title', value: '荣 誉 证 书', x: 50, y: 21, size: 46, color: '#173d70', font: 'serif', weight: 700 },
  { id: 'body', value: '兹授予 {{姓名}} {{奖项}}', x: 50, y: 47, size: 25, color: '#252525', font: 'serif', weight: 400 },
  { id: 'date', value: '颁发日期：{{颁发日期}}', x: 69, y: 76, size: 16, color: '#4b4b4b', font: 'sans-serif', weight: 400 },
  { id: 'org', value: '{{单位}}', x: 69, y: 83, size: 16, color: '#4b4b4b', font: 'sans-serif', weight: 400 },
];

function vars(value) { return [...value.matchAll(/{{\s*([^}]+?)\s*}}/g)].map(x => x[1]); }
function renderValue(value, row) { return value.replace(/{{\s*([^}]+?)\s*}}/g, (_, key) => row?.[key] ?? `{{${key}}}`); }

function App() {
  const [bg, setBg] = useState(backgrounds[0].url);
  const [texts, setTexts] = useState(initialTexts);
  const [selected, setSelected] = useState('title');
  const [rows, setRows] = useState([]);
  const [rowIndex, setRowIndex] = useState(0);
  const stage = useRef(null);
  const drag = useRef(null);
  const active = texts.find(t => t.id === selected);
  const fields = useMemo(() => [...new Set(texts.flatMap(t => vars(t.value)))], [texts]);
  const currentRow = rows[rowIndex];
  const update = (patch) => setTexts(prev => prev.map(t => t.id === selected ? { ...t, ...patch } : t));
  const addText = () => { const id = crypto.randomUUID(); setTexts(v => [...v, { id, value: '新文字', x: 50, y: 55, size: 22, color: '#222222', font: 'sans-serif', weight: 400 }]); setSelected(id); };
  const handlePointerDown = (e, id) => { e.stopPropagation(); setSelected(id); const t = texts.find(v => v.id === id); drag.current = { id, x: e.clientX, y: e.clientY, left: t.x, top: t.y }; e.currentTarget.setPointerCapture?.(e.pointerId); };
  const move = e => { if (!drag.current || !stage.current) return; const r = stage.current.getBoundingClientRect(), d = drag.current; setTexts(v => v.map(t => t.id !== d.id ? t : { ...t, x: Math.max(3, Math.min(97, d.left + (e.clientX - d.x) / r.width * 100)), y: Math.max(4, Math.min(95, d.top + (e.clientY - d.y) / r.height * 100)) })); };
  const uploadBg = e => { const file = e.target.files?.[0]; if (file) setBg(URL.createObjectURL(file)); };
  const importExcel = e => { const file = e.target.files?.[0]; if (!file) return; const reader = new FileReader(); reader.onload = ev => { const wb = XLSX.read(ev.target.result, { type: 'array' }); const data = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: '' }); setRows(data); setRowIndex(0); }; reader.readAsArrayBuffer(file); };
  const downloadTemplate = () => { const wb = XLSX.utils.book_new(); const ws = XLSX.utils.json_to_sheet([{ 姓名: '陈思远', 奖项: '年度卓越贡献奖', 颁发日期: '2026年08月', 单位: '星河科技有限公司' }]); XLSX.utils.book_append_sheet(wb, ws, '奖状数据'); XLSX.writeFile(wb, '奖状数据模板.xlsx'); };
  const makeSvg = (row) => { const escape = v => String(v).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&apos;' }[c])); const items = texts.map(t => `<text x="${t.x}%" y="${t.y}%" text-anchor="middle" dominant-baseline="middle" fill="${t.color}" font-family="${t.font}" font-size="${t.size}" font-weight="${t.weight}">${escape(renderValue(t.value, row))}</text>`).join(''); return `<svg xmlns="http://www.w3.org/2000/svg" width="1600" height="1131"><image href="${bg}" width="1600" height="1131" preserveAspectRatio="none"/>${items}</svg>`; };
  const downloadOne = async (row = currentRow, name = row?.姓名 || '奖状') => { const blob = new Blob([makeSvg(row)], { type: 'image/svg+xml;charset=utf-8' }); const url = URL.createObjectURL(blob), a = document.createElement('a'); a.href = url; a.download = `${name}-奖状.svg`; a.click(); URL.revokeObjectURL(url); };
  const downloadAll = async () => { if (!rows.length) return downloadOne(); const zip = new JSZip(); rows.forEach((r, i) => zip.file(`${String(i + 1).padStart(2, '0')}-${r.姓名 || '奖状'}.svg`, makeSvg(r))); const url = URL.createObjectURL(await zip.generateAsync({ type: 'blob' })); const a = document.createElement('a'); a.href = url; a.download = '奖状合集.zip'; a.click(); URL.revokeObjectURL(url); };
  return <div className="app">
    <header><div className="brand"><span className="brand-mark"><Sparkles size={19}/></span><span>荣誉奖状生成器</span></div><div className="header-note">制作一份值得珍藏的荣誉</div><button className="outline" onClick={downloadTemplate}><FileSpreadsheet size={17}/>下载 Excel 模板</button><label className="primary"><Upload size={17}/>导入数据<input type="file" accept=".xlsx,.xls,.csv" onChange={importExcel}/></label></header>
    <main><aside className="left-panel"><section><div className="section-title"><span>背景图库</span><small>{backgrounds.length} 个模板</small></div><div className="backgrounds">{backgrounds.map(b => <button key={b.url} className={bg === b.url ? 'bg active' : 'bg'} onClick={() => setBg(b.url)}><img src={b.url}/><span>{b.name}</span></button>)}</div><label className="upload-card"><ImagePlus size={22}/><b>上传自定义背景</b><small>支持 JPG、PNG、SVG</small><input type="file" accept="image/*" onChange={uploadBg}/></label></section>
    <section className="help"><b>使用小贴士</b><p>点击文字即可编辑，直接拖动可调整位置。</p><p>用 <code>{{'{{字段名}}'}}</code> 插入 Excel 中的内容。</p></section></aside>
    <section className="workspace"><div className="workspace-top"><div><h1>奖状设计</h1><p>{rows.length ? `已导入 ${rows.length} 条数据，可逐张预览` : '选择背景，添加文字，开始设计'}</p></div><div className="actions"><button className="outline" onClick={() => downloadOne()}><Download size={17}/>下载当前</button><button className="primary" onClick={downloadAll}><Download size={17}/>{rows.length ? '打包下载' : '下载奖状'}</button></div></div>
      <div className="canvas-wrap"><div className="stage" ref={stage} onPointerMove={move} onPointerUp={() => drag.current = null} style={{ backgroundImage: `url("${bg}")` }}>{texts.map(t => <button key={t.id} className={'text-item ' + (selected === t.id ? 'selected' : '')} onPointerDown={e => handlePointerDown(e, t.id)} style={{ left: `${t.x}%`, top: `${t.y}%`, fontSize: `${t.size / 16}rem`, color: t.color, fontFamily: t.font, fontWeight: t.weight }}>{renderValue(t.value, currentRow)}</button>)}</div></div>
      {rows.length > 0 && <div className="pager"><button onClick={() => setRowIndex(i => Math.max(0, i - 1))} disabled={!rowIndex}><ChevronLeft size={18}/></button><span>第 <b>{rowIndex + 1}</b> / {rows.length} 张 · {currentRow?.姓名 || '未命名'}</span><button onClick={() => setRowIndex(i => Math.min(rows.length - 1, i + 1))} disabled={rowIndex === rows.length - 1}><ChevronRight size={18}/></button></div>}
    </section>
    <aside className="right-panel"><div className="section-title"><span>文字设置</span>{active && <button className="icon danger" title="删除文字" onClick={() => { setTexts(v => v.filter(t => t.id !== selected)); setSelected(texts.find(t => t.id !== selected)?.id); }}><Trash2 size={16}/></button>}</div>{active ? <div className="form"><label>文字内容<textarea value={active.value} onChange={e => update({ value: e.target.value })}/></label><div className="field-list">可用字段：{fields.length ? fields.map(v => <button key={v} onClick={() => update({ value: active.value + `{{${v}}}` })}>{'{{' + v + '}}'}</button>) : '—'}</div><div className="two"><label>字体<select value={active.font} onChange={e => update({ font: e.target.value })}><option value="serif">宋体 / 衬线</option><option value="sans-serif">无衬线</option><option value="cursive">手写体</option></select></label><label>字号 <div className="range-row"><input type="range" min="12" max="80" value={active.size} onChange={e => update({ size: +e.target.value })}/><output>{active.size}</output></div></label></div><div className="two"><label>颜色<input className="color" type="color" value={active.color} onChange={e => update({ color: e.target.value })}/></label><label>字重<select value={active.weight} onChange={e => update({ weight: +e.target.value })}><option value="400">常规</option><option value="600">半粗</option><option value="700">加粗</option></select></label></div></div> : <div className="empty">选择画布内的文字进行编辑</div>}<button className="add-text" onClick={addText}><Plus size={18}/>添加文字</button></aside>
    </main></div>;
}
createRoot(document.getElementById('root')).render(<App/>);
