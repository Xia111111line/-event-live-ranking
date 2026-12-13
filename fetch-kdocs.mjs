import {spawn} from 'node:child_process';
import {existsSync} from 'node:fs';
import {mkdtemp, rm, writeFile} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import path from 'node:path';
import {fileURLToPath} from 'node:url';

const directory = path.dirname(fileURLToPath(import.meta.url));
const sourceUrl = 'https://www.kdocs.cn/l/cu0psifHt1de?f=201';
const port = 9249;
const delay = ms => new Promise(resolve => setTimeout(resolve, ms));

const browser = process.env.CHROME_PATH || (process.platform === 'win32'
  ? [
      'C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe',
      'C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe',
    ].find(existsSync)
  : 'google-chrome');
if (!browser) throw new Error('没有找到 Chrome 或 Edge');

const profile = await mkdtemp(path.join(tmpdir(), 'kdocs-ranking-'));
const chrome = spawn(browser, [
  '--headless=new', '--no-first-run', '--no-default-browser-check',
  '--disable-gpu', '--no-sandbox', '--remote-allow-origins=*',
  `--remote-debugging-port=${port}`, `--user-data-dir=${profile}`, sourceUrl,
], {stdio:'ignore', windowsHide:true});

let socket;
try {
  let page;
  for (let attempt=0; attempt<100; attempt++) {
    try {
      const pages=await (await fetch(`http://127.0.0.1:${port}/json`)).json();
      page=pages.find(item=>item.type==='page' && item.url.includes('cu0psifHt1de'));
      if (page) break;
    } catch { /* Browser is starting. */ }
    await delay(400);
  }
  if (!page) throw new Error('金山文档未能在浏览器中打开');
  socket=new WebSocket(page.webSocketDebuggerUrl);
  await new Promise((resolve,reject)=>{socket.onopen=resolve;socket.onerror=reject;});
  let nextId=1;
  const pending=new Map();
  socket.onmessage=event=>{
    const message=JSON.parse(event.data);
    if(message.id && pending.has(message.id)) {
      pending.get(message.id)(message); pending.delete(message.id);
    }
  };
  async function evaluate(expression) {
    const id=nextId++;
    const answer=new Promise(resolve=>pending.set(id,resolve));
    socket.send(JSON.stringify({id,method:'Runtime.evaluate',params:{expression,awaitPromise:true,returnByValue:true}}));
    const result=await Promise.race([answer,delay(20000).then(()=>({error:{message:'读取超时'}}))]);
    pending.delete(id);
    if(result.error) throw new Error(result.error.message);
    if(result.result?.exceptionDetails) throw new Error(result.result.exceptionDetails.text);
    return result.result?.result?.value;
  }
  const expression=`(async()=>{
    if(!window.WPSOpenApi?.EtApplication) throw new Error('表格尚未加载');
    const app=await WPSOpenApi.EtApplication();
    const sheet=await (await (await app.ActiveWorkbook).Worksheets).Item(1);
    const count=Math.min(1000,await (await (await sheet.UsedRange).Rows).Count);
    const rows=await (await sheet.Range('A1:K'+count)).Value2;
    return rows.map((r,i)=>({sourceRow:i+1,number:i,name:String(r[0]??'').trim(),matchTime:String(r[5]??'').trim(),linksText:String(r[6]??'').trim(),timeText:String(r[7]??'').trim(),clip:String(r[8]??'').trim(),note:String(r[9]??'').trim(),passesText:String(r[10]??'').trim()})).filter(r=>r.sourceRow>1&&r.name);
  })()`;
  let rows;
  for(let attempt=0;attempt<35;attempt++) {
    try {rows=await evaluate(expression);if(Array.isArray(rows)) break;} catch { /* Wait for spreadsheet initialization. */ }
    await delay(2000);
  }
  if(!Array.isArray(rows) || rows.length<1) throw new Error('没有取得表格数据');

  const parsePasses=text=>/^\d+$/.test(String(text).trim())?Number(text):null;
  function parseSeconds(text) {
    const value = String(text).trim();
    // A round count before the time is not a second result, e.g. "15回合 2960" or "15 2609".
    const roundAndTime = value.match(/^(?:\d+\s*回合|\d{1,2})[ \t]+(\d{3,5})$/);
    if (roundAndTime) return Number(roundAndTime[1]);

    const results = value.split(/\s*[/／、,，;；]\s*|\s+/);
    if (!results.every(result => /^\d+(?:\.\d+)?$/.test(result))) return null;
    const times = results.map(Number);
    return times.every(Number.isFinite) ? Math.max(...times) : null;
  }
  const links=text=>[...String(text).matchAll(/https?:\/\/.*?(?=https?:\/\/|\s|$)/g)].map(match=>match[0].replace(/[，。；,;]+$/,''));
  const items=rows.map(row=>({...row,passes:parsePasses(row.passesText),seconds:parseSeconds(row.timeText),links:links(row.linksText),rank:null}));
  const ranked=items.filter(row=>row.passes!==null&&row.seconds!==null)
    .sort((a,b)=>b.passes-a.passes||a.seconds-b.seconds||a.number-b.number);
  ranked.forEach((row,index)=>{
    const previous=ranked[index-1];
    row.rank=previous&&previous.passes===row.passes&&previous.seconds===row.seconds?previous.rank:index+1;
  });
  const data={ranked,original:items,total:items.length,rankedCount:ranked.length,updatedAt:new Date().toISOString(),sourceUrl};
  await writeFile(path.join(directory,'docs','data.json'),JSON.stringify(data),'utf8');
  console.log(`已更新：${data.total} 支队伍，${data.rankedCount} 支有名次`);
} finally {
  socket?.close();
  chrome.kill();
  await delay(600);
  await rm(profile,{recursive:true,force:true});
}

