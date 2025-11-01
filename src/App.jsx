
// Laundry CRM - ready app (src/App.jsx)
// Note: Uses Tailwind via CDN (index.html) for styling. Save this file as src/App.jsx.

import React, { useEffect, useState, useRef } from 'react';
import * as XLSX from 'xlsx';
import { jsPDF } from 'jspdf';

// Default bedding / price list
const DEFAULT_PRICE_LIST = [
  {code: 'BS-S', name: 'SINGLE BEDSHEET', price: 18},
  {code: 'BS-D', name: 'DOUBLE BEDSHEET', price: 25},
  {code: 'DV-S', name: 'SINGLE DUVET COVER', price: 20},
  {code: 'DV-D', name: 'DOUBLE DUVET COVER', price: 40},
  {code: 'PC', name: 'PILLOW COVER', price: 10},
  {code: 'BT', name: 'BATH TOWEL', price: 15},
  {code: 'BM', name: 'BATH MAT', price: 8},
  {code: 'PT', name: 'POOL TOWEL', price: 10},
  {code: 'HT', name: 'HAND TOWEL', price: 9},
  {code: 'FT', name: 'FACE TOWEL', price: 12},
  {code: 'BL-S', name: 'BLANKET (SINGLE)', price: 20},
  {code: 'BL-D', name: 'BLANKET (DOUBLE)', price: 35},
];

export default function App(){
  const [clients, setClients] = useState([]);
  const [form, setForm] = useState({id:'', name:'', contact:'', email:'', address:''});
  const [selectedClientId, setSelectedClientId] = useState('');
  const [entryForm, setEntryForm] = useState({itemCode: '', qty:1, customPrice:'', stain:false, photo:null});
  const fileInputRef = useRef();
  // --- Admin auth ---
  const [adminLoggedIn, setAdminLoggedIn] = useState(false);
  const [loginForm, setLoginForm] = useState({username:'', password:''});
  const ADMIN_CREDENTIALS = {username: 'Rainbow', password: 'R@in'};

  // price editor modal state when creating new hotel
  const [editingPricesClientId, setEditingPricesClientId] = useState(null);
  const [tempPrices, setTempPrices] = useState([]);

  // Delete a specific entry for a client
  function deleteEntry(clientId, entryId){
    if(!confirm('Delete this entry?')) return;
    setClients(cs => cs.map(c => c.id===clientId ? {...c, entries: c.entries.filter(en => en.id!==entryId)} : c));
  }

  // Send daily summary via WhatsApp (today)
  function sendDailySummaryWhatsApp(clientId){
    const client = clients.find(c=>c.id===clientId); if(!client) return alert('Client not found');
    const now = new Date();
    const start = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 0,0,0);
    const end = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 23,59,59);
    const dayEntries = client.entries.filter(en=>{ const d=new Date(en.datetime); return d>=start && d<=end; });
    const total = dayEntries.reduce((s,e)=> s + (Number(e.amount)||0), 0);
    const byItem = {}; dayEntries.forEach(e=>{ byItem[e.itemCode] = (byItem[e.itemCode]||0) + e.amount; });
    const lines = [];
    lines.push(`Daily Laundry Statement for ${client.name}`);
    lines.push(`Date: ${start.toLocaleDateString()}`);
    lines.push('');
    lines.push('Item-wise totals:');
    Object.keys(byItem).forEach(code=>{ const p = client.price_list.find(x=>x.code===code); lines.push(`${p ? p.name : code}: ₹${byItem[code].toFixed(2)}`); });
    lines.push('');
    lines.push(`TOTAL TODAY: ₹${total.toFixed(2)}`);
    lines.push('Note: Photos for stained items captured. Reply to request photos if needed.');
    const msg = encodeURIComponent(lines.join('\n'));
    window.open(`https://web.whatsapp.com/send?text=${msg}`, '_blank');
  }

  // handle paste events to capture images from clipboard into entryForm.photo
  useEffect(()=>{
    function onPaste(e){
      if(!adminLoggedIn) return;
      const items = e.clipboardData && e.clipboardData.items;
      if(!items) return;
      for(let i=0;i<items.length;i++){
        const it = items[i];
        if(it.type.indexOf('image')!==-1){
          const file = it.getAsFile();
          if(file){
            setEntryForm(prev => ({...prev, photo: file}));
            if(fileInputRef.current) fileInputRef.current.value = null;
            showToast('Image pasted');
            break;
          }
        }
      }
    }
    window.addEventListener('paste', onPaste);
    return ()=> window.removeEventListener('paste', onPaste);
  },[adminLoggedIn]);


// --- UI Theme & SFX helpers ---
// play a short chime using WebAudio
function playSfx(type='click'){
  try{
    const ctx = new (window.AudioContext || window.webkitAudioContext)();
    const o = ctx.createOscillator();
    const g = ctx.createGain();
    o.type = type==='tap' ? 'sine' : 'triangle';
    o.frequency.value = type==='success' ? 880 : 520;
    g.gain.value = 0.02;
    o.connect(g); g.connect(ctx.destination);
    o.start();
    setTimeout(()=>{ o.stop(); ctx.close(); }, 120);
  }catch(e){ /* ignore */ }
}

// small helper to show a toast (visual feedback)
const [toast, setToast] = React.useState('');
function showToast(msg, ms=1800){ setToast(msg); setTimeout(()=>setToast(''), ms); }

  useEffect(()=>{
    const saved = localStorage.getItem('laundry_crm_v2');
    if(saved) setClients(JSON.parse(saved));
  },[]);
  useEffect(()=>{ localStorage.setItem('laundry_crm_v2', JSON.stringify(clients)); },[clients]);

  function downloadBlob(blob, filename){
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url; a.download = filename || 'download';
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(()=> URL.revokeObjectURL(url), 1000);
  }

  function createClient(){
    if(!form.name) return alert('Please enter hotel name');
    const id = Date.now().toString();
    const newClient = {
      id, name: form.name, contact: form.contact, email: form.email, address: form.address,
      price_list: DEFAULT_PRICE_LIST.map(p=>({...p})), entries: []
    };
    setClients(c=>[newClient,...c]);
    setForm({id:'', name:'', contact:'', email:'', address:''});
    setSelectedClientId(id);
    alert('Hotel created — price list initialized. Use Export to create Excel backup.');
  }

  function deleteClient(id){
    if(!confirm('Delete this hotel?')) return;
    setClients(c=>c.filter(x=>x.id!==id));
    if(selectedClientId===id) setSelectedClientId('');
  }

  async function addEntry(e){
    e?.preventDefault();
    if(!selectedClientId) return alert('Select a hotel');
    const client = clients.find(c=>c.id===selectedClientId);
    if(!client) return;
    const item = client.price_list.find(p=>p.code===entryForm.itemCode);
    const unitPrice = entryForm.customPrice ? Number(entryForm.customPrice) : (item ? item.price : 0);
    const qty = Number(entryForm.qty) || 0;
    const amount = unitPrice * qty;
    const id = Date.now().toString();
    const datetime = new Date().toISOString();

    let photoDataUrl = null;
    if(entryForm.photo){
      photoDataUrl = await new Promise((res)=>{
        const r = new FileReader();
        r.onload = ev => res(ev.target.result);
        r.readAsDataURL(entryForm.photo);
      });
    }

    const entry = {id, datetime, itemCode: entryForm.itemCode, qty, unitPrice, amount, stain: !!entryForm.stain, photo: photoDataUrl};
    setClients(clients.map(c=> c.id===client.id ? {...c, entries: [entry, ...c.entries]} : c));
    setEntryForm({itemCode:'', qty:1, customPrice:'', stain:false, photo:null});
    if(fileInputRef.current) fileInputRef.current.value = null;
  }

  function getSelectedClient(){ return clients.find(c=>c.id===selectedClientId); }

  function exportClientExcel(clientId){
    const client = clients.find(c=>c.id===clientId); if(!client) return alert('Client not found');
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(client.price_list), 'price_list');
    const entriesForSheet = client.entries.map(e=>({
      datetime: e.datetime, itemCode: e.itemCode, qty: Number(e.qty)||0, unitPrice: e.unitPrice, amount: e.amount, stain: e.stain, photoIncluded: !!e.photo
    }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(entriesForSheet), 'entries');
    const wbout = XLSX.write(wb,{bookType:'xlsx', type:'array'});
    const blob = new Blob([wbout],{type:'application/octet-stream'});
    downloadBlob(blob, `${client.name.replace(/\s+/g,'_')}_data.xlsx`);
  }

  function sendMonthlySummaryWhatsApp(clientId){
    const client = clients.find(c=>c.id===clientId); if(!client) return alert('Client not found');
    const now = new Date();
    const start = new Date(now.getFullYear(), now.getMonth()-1, 1);
    const end = new Date(now.getFullYear(), now.getMonth(), 0, 23,59,59);
    const monthEntries = client.entries.filter(en=>{ const d = new Date(en.datetime); return d >= start && d <= end;});
    const total = monthEntries.reduce((s,e)=> s + (Number(e.amount)||0), 0);
    const byItem = {};
    monthEntries.forEach(e=>{ byItem[e.itemCode] = (byItem[e.itemCode]||0) + e.amount; });
    const lines = [];
    lines.push(`Monthly Laundry Statement for ${client.name}`);
    lines.push(`Period: ${start.toLocaleDateString()} - ${end.toLocaleDateString()}`);
    lines.push('');
    lines.push('Item-wise totals:');
    Object.keys(byItem).forEach(code=>{ const p = client.price_list.find(x=>x.code===code); lines.push(`${p ? p.name : code}: ₹${byItem[code].toFixed(2)}`); });
    lines.push('');
    lines.push(`TOTAL DUE: ₹${total.toFixed(2)}`);
    lines.push('Note: Photos for stained items have been captured. Reply to request photos/confirm charges.');
    const msg = encodeURIComponent(lines.join('\\n'));
    window.open(`https://web.whatsapp.com/send?text=${msg}`, '_blank');
  }

  function computeDayWise(clientId, days=30){
    const client = clients.find(c=>c.id===clientId); if(!client) return [];
    const res = {}; const now = new Date();
    for(let i=0;i<days;i++){ const d = new Date(now.getFullYear(), now.getMonth(), now.getDate()-i); res[d.toISOString().slice(0,10)] = 0; }
    client.entries.forEach(en=>{ const k = en.datetime.slice(0,10); if(res[k] !== undefined) res[k] += en.amount; });
    return Object.keys(res).map(k=>({date:k, amount: res[k]})).sort((a,b)=> b.date.localeCompare(a.date));
  }

  const selectedClient = getSelectedClient();
  const dayWise = selectedClient ? computeDayWise(selectedClient.id, 30) : [];

  return (
    <div className="min-h-screen bg-gray-100 p-6">
      <div className="max-w-7xl mx-auto bg-white rounded-xl shadow p-6 grid grid-cols-4 gap-6">
        <aside className="col-span-1">
          <h2 className="text-lg font-bold mb-3">Hotels</h2>
          <div className="space-y-2">
            <input className="w-full p-2 border rounded" placeholder="Hotel name" value={form.name} onChange={e=>setForm({...form, name:e.target.value})} />
            <input className="w-full p-2 border rounded" placeholder="Contact" value={form.contact} onChange={e=>setForm({...form, contact:e.target.value})} />
            <input className="w-full p-2 border rounded" placeholder="Email" value={form.email} onChange={e=>setForm({...form, email:e.target.value})} />
            <input className="w-full p-2 border rounded" placeholder="Address" value={form.address} onChange={e=>setForm({...form, address:e.target.value})} />
            <div className="flex gap-2">
              <button className="flex-1 p-2 bg-indigo-600 text-white rounded" onClick={createClient}>Create Hotel</button>
              <button className="p-2 border rounded" onClick={()=>setForm({id:'', name:'', contact:'', email:'', address:''})}>Clear</button>
            </div>
          </div>

          <div className="mt-4">
            <h3 className="font-semibold">Saved Hotels</h3>
            <div className="max-h-64 overflow-auto mt-2 space-y-2">
              {clients.map(c=> (
                <div key={c.id} className={`p-2 border rounded flex justify-between items-center ${selectedClientId===c.id? 'bg-indigo-50':''}`}>
                  <div>
                    <div className="font-medium">{c.name}</div>
                    <div className="text-xs text-gray-500">{c.contact}</div>
                  </div>
                  <div className="flex gap-1">
                    <button className="p-1 text-xs border rounded" onClick={()=>setSelectedClientId(c.id)}>Open</button>
                    <button className="p-1 text-xs border rounded" onClick={()=>exportClientExcel(c.id)}>Export</button>
                    <button className="p-1 text-xs border rounded" onClick={()=>deleteClient(c.id)}>Del</button>
                  </div>
                </div>
              ))}
            </div>
          </div>
        </aside>

        <main className="col-span-2">
          <div className="flex justify-between items-center">
            <h2 className="text-lg font-bold">Day-wise Entry</h2>
            <div className="text-sm text-gray-600">Selected: {selectedClient ? selectedClient.name : '—'}</div>
          </div>

          {!selectedClient ? (
            <div className="p-4 text-sm text-gray-600">Create/select hotel to add day-wise entries.</div>
          ) : (
            <div className="mt-3 space-y-3">
              <form className="grid grid-cols-12 gap-2 items-end" onSubmit={addEntry}>
                <div className="col-span-5">
                  <label className="text-xs">Item</label>
                  <select className="w-full p-2 border rounded" value={entryForm.itemCode} onChange={e=>setEntryForm({...entryForm, itemCode: e.target.value})}>
                    <option value="">-- select item --</option>
                    {selectedClient.price_list.map(p=> <option key={p.code} value={p.code}>{p.name} — ₹{p.price}</option>)}
                  </select>
                </div>
                <div className="col-span-2">
                  <label className="text-xs">Qty</label>
                  <input type="number" className="w-full p-2 border rounded" value={entryForm.qty} onChange={e=>setEntryForm({...entryForm, qty: e.target.value})} />
                </div>
                <div className="col-span-3">
                  <label className="text-xs">Custom price (stain/special)</label>
                  <input className="w-full p-2 border rounded" placeholder="₹" value={entryForm.customPrice} onChange={e=>setEntryForm({...entryForm, customPrice: e.target.value})} />
                </div>
                <div className="col-span-2">
                  <label className="text-xs block">Stain?</label>
                  <div className="flex items-center gap-2">
                    <input type="checkbox" checked={entryForm.stain} onChange={e=>setEntryForm({...entryForm, stain: e.target.checked})} />
                    <label className="text-xs">Yes</label>
                  </div>
                </div>

                <div className="col-span-12">
                  <label className="text-xs">Photo (capture stained item)</label>
                  <input ref={fileInputRef} accept="image/*" type="file" className="w-full" onChange={e=>setEntryForm({...entryForm, photo: e.target.files && e.target.files[0]})} />
                </div>

                <div className="col-span-12 text-right">
                  <button className="p-2 bg-indigo-600 text-white rounded">Add Entry</button>
                </div>
              </form>

              <div className="mt-4">
                <h3 className="font-semibold">Recent entries</h3>
                <div className="max-h-48 overflow-auto mt-2 space-y-2">
                  {selectedClient.entries.map(en=> (
                    <div key={en.id} className="p-2 border rounded grid grid-cols-12 gap-2 items-center">
                      <div className="col-span-4">
                        <div className="font-medium">{(selectedClient.price_list.find(p=>p.code===en.itemCode)||{name:en.itemCode}).name}</div>
                        <div className="text-xs text-gray-500">{new Date(en.datetime).toLocaleString()}</div>
                      </div>
                      <div className="col-span-2">Qty: {en.qty}</div>
                      <div className="col-span-2">Rate: ₹{en.unitPrice}</div>
                      <div className="col-span-2">Amt: ₹{en.amount.toFixed(2)}</div>
                      <div className="col-span-1">{en.stain ? 'Stain' : ''}</div>
                      <div className="col-span-1 text-right">
                        {en.photo ? <a className="text-xs underline" href={en.photo} target="_blank" rel="noreferrer">View</a> : null}
                      </div>
                    </div>
                  ))}
                </div>
              </div>
            </div>
          )}
        </main>

        <aside className="col-span-1">
          <h3 className="text-lg font-bold">Actions & Dashboard</h3>

          <div className="mt-3 space-y-3">
            <div className="p-2 border rounded">
              <div className="font-medium">Monthly Actions</div>
              <div className="text-sm text-gray-600 mt-2">Send monthly summary via WhatsApp (opens WhatsApp Web). Photos must be attached manually.</div>
              <div className="flex gap-2 mt-2">
                <button className="flex-1 p-2 border rounded" onClick={()=> selectedClient ? sendDailySummaryWhatsApp(selectedClient.id) : alert('Select a hotel')}>Send Daily Summary</button>
                <button className="flex-1 p-2 border rounded" onClick={()=> selectedClient ? sendMonthlySummaryWhatsApp(selectedClient.id) : alert('Select a hotel')}>Send Monthly Summary</button>
                <button className="flex-1 p-2 border rounded" onClick={()=> selectedClient ? exportClientExcel(selectedClient.id) : alert('Select a hotel')}>Export Excel</button>
              </div>
            </div>

            <div className="p-2 border rounded">
              <div className="font-medium">Dashboard (Last 30 days)</div>
              <div className="mt-2 max-h-56 overflow-auto text-sm">
                {selectedClient ? (
                  <table className="w-full text-sm">
                    <thead>
                      <tr className="text-left"><th>Date</th><th className="text-right">Amount</th></tr>
                    </thead>
                    <tbody>
                      {dayWise.map(r=> (
                        <tr key={r.date}><td>{r.date}</td><td className="text-right">₹{r.amount.toFixed(2)}</td></tr>
                      ))}
                    </tbody>
                  </table>
                ) : (
                  <div className="text-xs text-gray-500">Select a hotel to view day-wise earnings</div>
                )}
              </div>
            </div>

            <div className="p-2 border rounded">
              <div className="font-medium">Quick Notes</div>
              <ul className="text-sm mt-2 list-disc pl-5">
                <li>Each hotel gets the same default bedding price list when created.</li>
                <li>Entries record exact date/time automatically; export creates an Excel with 'entries' + 'price_list'.</li>
                <li>WhatsApp opens with a clean monthly text summary — attach photos manually if you need to send them.</li>
                <li>Future: server-side storage and WhatsApp Business Cloud API can be integrated to attach photos programmatically.</li>
              </ul>
            </div>
          </div>
        </aside>
      </div>
          {toast ? (<div className="fixed right-6 bottom-6 bg-white p-3 rounded-lg shadow-lg border-l-4 border-yellow-300">{toast}</div>) : null}

    </div>
  );
}
