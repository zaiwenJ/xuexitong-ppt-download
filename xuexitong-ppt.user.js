// ==UserScript==
// @name         学习通课件保存｜原版 PPT 优先
// @namespace    local.chaoxing.slides
// @version      1.0.4
// @description  用学习通提供的下载按钮保存原件，或将当前课件已加载的预览页导出为图片版 PPTX 和 PDF。支持指定页码。
// @match        https://*.chaoxing.com/screen/*
// @match        https://*.chaoxing.com/*/screen/*
// @match        https://*.chaoxing.com/ananas/modules/ppt/*
// @match        https://*.chaoxing.com/ananas/modules/pdf/*
// @match        https://*.chaoxing.com/*mycourse/stu*
// @match        https://*.chaoxing.com/*mycourse/tea*
// @match        https://*.chaoxing.com/*nodedetailcontroller/*
// @match        https://*.chaoxing.com/*knowledge/cards*
// @match        https://mooc1.chaoxing.com/ueditorupload/read*
// @grant        GM_openInTab
// @grant        window.close
// @grant        GM_setValue
// @grant        GM_getValue
// @grant        GM_deleteValue
// @grant        GM_addValueChangeListener
// @grant        GM_removeValueChangeListener
// @run-at       document-idle
// @grant        GM_xmlhttpRequest
// @connect      chaoxing.com
// @connect      cldisk.com
// @license      MIT
// ==/UserScript==

(() => {
'use strict';

// 只处理用户选择的单份资料。原件走站点原生按钮，图片版保留本地导出。
const MB = 1048576;
const mime = {
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  ppt: 'application/vnd.ms-powerpoint',
  pdf: 'application/pdf'
};
const allowedSite = u => u.protocol === 'https:' && !u.username && !u.password &&
  !u.port && /(^|\.)chaoxing\.com$/i.test(u.hostname);
const idPattern = /^[a-f\d]{32}$/i;

// 预览地址中的 file_ 前缀和问号后的临时参数均不属于文件 ID。
function parseId(raw) {
  const s = String(raw || '').trim();
  const bare = /^(?:file_|objectid=)?([a-f\d]{32})(?:[?#&].*)?$/i.exec(s);
  if (bare) return bare[1];
  try {
    const url = new URL(s);
    if (!allowedSite(url)) return '';
    const pathId=/(?:^|\/)file_([a-f\d]{32})(?:\/|$)/i.exec(url.pathname)?.[1];
    const ids=new Set(pathId?[pathId.toLowerCase()]:[]);
    for (const [k,v] of url.searchParams) {
      if (/^objectid$/i.test(k) && idPattern.test(v)) ids.add(v.toLowerCase());
    }
    return ids.size===1 ? Array.from(ids)[0] : '';
  } catch { return ''; }
}

function cleanBase(raw) {
  return String(raw || '').split(/[\\/]/).pop().replace(/[\x00-\x1f\u202a-\u202e\u2066-\u2069<>:"|?*]/g, '')
    .replace(/\.(pptx?|pdf)$/i,'').trim().slice(0,100).replace(/[. ]+$/g,'')
    .replace(/^(con|prn|aux|nul|com\d|lpt\d)(?=\.|$)/i, '_$1');
}
// 仅用于预览图片。课件链接与下载按钮仍使用各自原有的域名检查。
function allowedImage(u) {
  return allowedSite(u) || (u.protocol==='https:' && !u.port && !u.username && !u.password &&
    /^[sd]\d+\.cldisk\.com$/i.test(u.hostname));
}
function getBytes(el, src, signal) {
  const target=new URL(src);
  if (!allowedImage(target)) throw Error('暂不支持来自 '+target.hostname+' 的预览图。');
  if (el.tagName!=='IMG' || !el.isConnected || !el.complete || !el.naturalWidth ||
      el.currentSrc!==src || !el.getClientRects().length)
    throw Error('预览图已变化，请重新加载课件。');
  if (typeof GM_xmlhttpRequest!=='function') throw Error('请用篡改猴安装完整脚本，再刷新章节。');
  return new Promise((resolve, reject) => {
    let task, done = false;
    const finish = (fn, value) => {
      if (done) return;
      done = true;
      clearTimeout(timer);
      signal.removeEventListener('abort', cancel);
      fn(value);
    };
    const fail = msg => finish(reject, Error(msg));
    const cancel = () => { fail('已停止。'); task?.abort(); };
    const timer = setTimeout(() => { fail('响应超时，请稍后重试。'); task?.abort(); }, 30000);
    if (signal.aborted) return cancel();
    signal.addEventListener('abort',cancel,{once:true});
    const maxSize = 35 * MB;
    // 每次点击只处理一份课件，不读取 Cookie，也不修改请求身份或来源。
    const options = {
      method:'GET', url:target.href, responseType:'arraybuffer',
      onprogress(e) {
        if (done) return;
        if (Math.max(e.loaded || 0,e.total || 0) > maxSize) {
          fail('文件过大，请使用课程资料区的下载功能。'); task?.abort();
        }
      },
      onload(r) {
        if (done) return;
        try {
          if (r.status === 401) return fail('学习通要求登录，请登录后刷新章节。');
          if (r.status === 403) return fail('图片站点拒绝读取（HTTP 403），已停止。');
          if (r.status !== 200) return fail('平台未提供完整文件（HTTP ' + r.status + '）。');
          const finalUrl = new URL(r.finalUrl || target.href);
          if (!allowedImage(finalUrl))
            return fail('下载转向未识别的文件站点，已停止。');
          if (!r.response?.byteLength || r.response.byteLength > maxSize) return fail('文件为空或过大，未保存。');
          const type=(/^content-type:\s*([^;\s]+)/im.exec(r.responseHeaders||'')?.[1]||'').toLowerCase();
          if (/^(?:text\/|application\/(?:json|xml|xhtml)|image\/svg)/.test(type))
            return fail('站点返回的是网页或提示信息，请确认登录状态并刷新课件。');
          const bytes=new Uint8Array(r.response);
          const start=String.fromCharCode(...bytes.subarray(0,128)).trimStart();
          if (start.startsWith('<') || start.startsWith('{'))
            return fail('收到网页或提示信息，未收到预览图。请刷新章节后重试。');
          finish(resolve,new Blob([bytes],{type:type.startsWith('image/')?type:''}));
        } catch { fail('无法读取平台返回的文件。'); }
      },
      onerror:() => fail('无法连接 '+target.hostname+'，请检查网络和篡改猴的站点授权。'),
      ontimeout:() => fail('连接超时，请稍后重试。'), onabort:() => fail('已停止。')
    };
    try { task=GM_xmlhttpRequest(options); }
    catch { fail('无法请求预览图，请检查篡改猴对 '+target.hostname+' 的授权。'); }
  });
}


// 只处理本次点击所在的课件预览。既不扫描章节目录，也不保存课件 ID 对照表。
const readerBase='https://mooc1.chaoxing.com/ueditorupload/read';
const atReader=location.origin==='https://mooc1.chaoxing.com' && location.pathname==='/ueditorupload/read';
function readerLink(raw,id) {
  try {
    const u=new URL(raw);
    if (u.origin!=='https://mooc1.chaoxing.com' || u.username || u.password ||
        u.pathname!=='/ueditorupload/read' || !/^\?objectId=[a-f0-9]{32}$/i.test(u.search) ||
        parseId(u.href)!==id || !idPattern.test(id)) return '';
    u.hash='';
    return u.href;
  } catch {return '';}
}
function currentReader(source) {
  if (!source || !idPattern.test(source.id)) throw Error('没有识别到当前课件，请等待预览加载后重试。');
  if (source.restricted) throw Error('当前课件标记为不可下载，未发起原件下载。');
  const u=new URL(readerBase);
  u.searchParams.set('objectId',source.id);
  return u.href;
}
function visible(a) {
  if (!a || a.hidden || a.disabled || a.getAttribute('aria-disabled')==='true' ||
      a.closest?.('[hidden],[inert],[aria-hidden="true"],[aria-disabled="true"],[disabled],.disabled')) return false;
  const r=a.getBoundingClientRect(), s=getComputedStyle(a);
  return r.width>0 && r.height>0 && s.display!=='none' &&
    s.visibility!=='hidden' && s.visibility!=='collapse' && s.opacity!=='0' && s.pointerEvents!=='none';
}
function currentButton() {
  const found=Array.from(document.querySelectorAll('.header a.btnDown[href]')).filter(visible);
  if(found.length!==1) return null;
  const a=found[0];
  const label=(a.innerText||a.textContent||a.title||'').replace(/\s/g,'');
  if(!/^(下载|下载原件|下载文件|下载课件|Download)$/i.test(label)) return null;
  try {
    const url=new URL(a.href);
    if (url.protocol!=='https:' || url.port || url.username || url.password ||
        !/^d\d+\.cldisk\.com$/i.test(url.hostname) || !/^\/download\/[^/]/i.test(url.pathname)) return null;
  } catch {return null;}
  return a;
}
const newTicket=()=>Array.from(crypto.getRandomValues(new Uint8Array(16)),x=>x.toString(16).padStart(2,'0')).join('');
const ticketKey=nonce=>'cx104:action:'+nonce;
// 只从点击原生按钮时开始计时，给浏览器留出接收请求的时间。
const CLOSE_DELAY_MS=800;

// 调用方式为一次真实的用户点击配一个短期请求。只通知后台标签页点击原有按钮，不传递下载链接。
function backgroundDownload(url,id,signal,progress,current) {
  if(!readerLink(url,id)) throw Error('无法确认原件浏览页与当前课件一致。');
  if(typeof GM_openInTab!=='function' || typeof GM_addValueChangeListener!=='function')
    throw Error('请在篡改猴保存完整的 1.0.4 脚本并刷新章节。');
  return new Promise((resolve,reject)=>{
    const nonce=newTicket(),key=ticketKey(nonce);
    const payload={id,expires:Date.now()+35000,state:'pending'};
    let tab,listener,timeout,cleanTimer,watch,finished=false,disposed=false,closing=false;
    function dispose(){
      if(disposed) return;
      disposed=true;
      clearTimeout(timeout); clearTimeout(cleanTimer); clearInterval(watch);
      signal.removeEventListener('abort',abort);
      if(listener!=null) GM_removeValueChangeListener(listener);
      GM_deleteValue(key);
    }
    function fail(msg){
      if(finished) return;
      finished=true; dispose(); reject(Error(msg));
    }
    function abort(){fail('已取消，未再发送下载指令。');}
    function receive(msg) {
      if(disposed || !msg || msg.id!==id || msg.expires!==payload.expires) return;
      if(msg.state==='clicked' || msg.state==='release') {
        if(!finished) {
          finished=true; clearTimeout(timeout); clearInterval(watch);
          signal.removeEventListener('abort',abort);
          cleanTimer=setTimeout(dispose,10000);
          resolve('已点击“下载”，临时页将自动关闭。按 Ctrl+J 查看进度。');
        }
        // 只关本次打开的标签页。过期的通知不能关闭用户后来打开的页面。
        if(msg.state!=='release' || closing || !tab || tab.closed ||
           Date.now()-msg.sentAt>1000 || GM_getValue(key,null)?.state!=='release') return;
        closing=true;
        try { tab.close(); } catch { /* 浏览页会自行再尝试关闭，不重复点击下载。 */ }
        return;
      }
      if(finished) return;
      if(signal.aborted || !current()) return fail('当前章节已经变更，操作已取消。');
      if(msg.state==='ready') {
        if(GM_getValue(key,null)?.state!=='ready') return;
        progress('原件页已就绪，正在点击网页的下载按钮…','正在点击…');
        GM_setValue(key,{...payload,state:'go'});
      } else if(msg.state==='failed') {
        fail(msg.message||'未能点击下载，请查看后台浏览页。');
      }
    }
    if(signal.aborted) return abort();
    try {
      signal.addEventListener('abort',abort,{once:true});
      listener=GM_addValueChangeListener(key,(_key,_before,after)=>receive(after));
      GM_setValue(key,payload);
      progress('正在后台打开学习通浏览页…','正在打开…');
      tab=GM_openInTab(url+'#cx-save='+nonce,{active:false,setParent:false});
      if(!tab) return fail('篡改猴未能打开后台页，请检查脚本权限。');
      tab.onclose=()=>finished?dispose():fail('后台页已关闭，未确认点击下载。');
      watch=setInterval(()=>{
        if(!current()) return fail('课件已切换，已取消。');
        const last=GM_getValue(key,null);
        if(last && last.state!=='pending') receive(last);
      },500);
      timeout=setTimeout(()=>fail('未收到后台页的确认。请查看新标签页是否要求登录，或是否显示了下载按钮。'),35000);
    } catch(e) {fail('无法启动后台下载。请确认已保存 1.0.4 版，并允许篡改猴打开标签页。');}
  });
}

function onReader() {
  if(window!==window.top) return;
  const id=parseId(location.href), page=readerLink(location.href,id);
  if(!page) return;
  const match=/^#cx-save=([a-f0-9]{32})$/.exec(location.hash);
  // 用户正常打开的浏览页永远不会自动点击。
  if(!match) return;
  const key=ticketKey(match[1]), first=GM_getValue(key,null);
  if(!first || first.state!=='pending' || first.id!==id || !(first.expires>Date.now()) ||
      first.expires>Date.now()+36000) return;
  // 刷新、复制标签或后退时不重新触发。
  try {history.replaceState(history.state,'',page);} catch {}
  const originalHref=location.href;
  let observer,listener,clock,limit,closeTimer,ready=false,done=false,left=false;
  function valid(){
    const x=GM_getValue(key,null);
    return !!x && x.id===id && x.expires===first.expires && x.expires>Date.now() &&
      readerLink(location.href,id)===page;
  }
  function clear(){
    done=true;
    if(observer) observer.disconnect();
    clearInterval(clock); clearTimeout(limit);
    if(listener!=null) GM_removeValueChangeListener(listener);
  }
  function fail(message){
    if(done) return;
    clear();
    if(valid()) GM_setValue(key,{...first,state:'failed',message});
  }
  function blocked(){
    if(document.querySelector('input[type="password"]')) return '浏览页要求登录，脚本没有点击下载。';
    const prompt=String(document.body?.innerText||'').slice(0,2048);
    if(/无下载权限|没有下载权限|禁止下载|不允许下载|无权下载|拒绝访问|未开放下载|access denied|403 forbidden/i.test(prompt))
      return '学习通提示当前文件不允许下载，已停止。';
    if(/下载失败|下载异常|下载出错|下载链接已失效|download failed/i.test(prompt))
      return '学习通提示下载失败，请查看浏览页。';
    return '';
  }
  function stillHere(state){
    const task=GM_getValue(key,null);
    return !left && !window.closed && location.href===originalHref &&
      task?.id===id && task.expires===first.expires && task.state===state && !blocked();
  }
  function release(){
    if(!stillHere('clicked')) return;
    GM_setValue(key,{...first,state:'release',sentAt:Date.now()});
    // 如果用户已切换章节，原来的预览框可能已销毁。仅临时浏览页可自行关闭。
    closeTimer=setTimeout(()=>{
      if(!stillHere('release')) return;
      GM_deleteValue(key);
      try { window.close(); } catch { /* 关闭失败也不再点击下载。 */ }
    },600);
  }
  function attempt(){
    if(done) return;
    if(!valid()) return clear();
    const now=GM_getValue(key,null);
    if(!now || !['pending','ready','go'].includes(now.state)) return clear();
    const reason=blocked();
    if(reason) return fail(reason);
    const a=currentButton();
    if(!a) return;
    if(now.state==='pending' && !ready) {
      ready=true; GM_setValue(key,{...first,state:'ready'}); return;
    }
    if(!ready || now.state!=='go') return;
    clear();
    if(!valid()) return;
    // 在目标网页原位点击一次。保留原始 href、事件和浏览器登录状态。
    try {
      GM_setValue(key,{...first,state:'acting'});
      a.click();
      GM_setValue(key,{...first,state:'clicked'});
    } catch {
      GM_setValue(key,{...first,state:'failed',message:'无法点击学习通按钮，请查看后台标签页。'});
      return;
    }
    if(!left) closeTimer=setTimeout(release,CLOSE_DELAY_MS);
  }
  listener=GM_addValueChangeListener(key,()=>attempt());
  observer=new MutationObserver(attempt);
  observer.observe(document.body,{childList:true,subtree:true,attributes:true,attributeFilter:['href','style','class','hidden','aria-disabled']});
  clock=setInterval(attempt,450);
  limit=setTimeout(()=>fail('原件页没有可用的“下载”按钮，未执行下载。可查看后台标签页。'),15000);
  window.addEventListener('pagehide',()=>{
    left=true;
    clearTimeout(closeTimer);
    clear();
  },{once:true});
  attempt();
}
if(atReader) {onReader();return;}


// 生成图片版演示文稿。每页独立嵌入一张 JPEG，不包含外部链接或宏。
function makePptx(pages) {
  if (!pages.length || pages.length > 21000) throw Error('页数超出范围，请分段导出。');
  const encoder = new TextEncoder(), parts = [], directory = [];
  const crcTable = Uint32Array.from({length: 256}, (_, n) => {
    for (let i = 0; i < 8; i++) n = (n >>> 1) ^ ((n & 1) ? 0xedb88320 : 0);
    return n;
  });
  let offset = 0, dirSize = 0;
  // ZIP Store。图片已经压缩，直接写入，避免再次压缩占用内存。
  function add(path, data) {
    const name = encoder.encode(path);
    if (typeof data === 'string') data = encoder.encode('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + data);
    const n = data.byteLength;
    if (offset + n + dirSize + 98 + 2 * name.length > 0xffffffff) throw Error('文件过大，请分段导出。');
    let crc = -1;
    for (let i = 0; i < n; i++) crc = (crc >>> 8) ^ crcTable[(crc ^ data[i]) & 255];
    const local = new DataView(new ArrayBuffer(30));
    local.setUint32(0, 0x04034b50, true);
    local.setUint16(4, 20, true);
    local.setUint16(12, 33, true);
    local.setUint32(14, ~crc, true);
    local.setUint32(18, n, true);
    local.setUint32(22, n, true);
    local.setUint16(26, name.length, true);
    const central = new DataView(new ArrayBuffer(46 + name.length));
    central.setUint32(0, 0x02014b50, true);
    central.setUint16(4, 20, true);
    new Uint8Array(central.buffer).set(new Uint8Array(local.buffer, 4), 6);
    central.setUint32(42, offset, true);
    new Uint8Array(central.buffer).set(name, 46);
    parts.push(local.buffer, name, data);
    directory.push(central.buffer);
    offset += 30 + name.length + n;
    dirSize += central.byteLength;
  }
  const ns = 'http://schemas.openxmlformats.org/';
  const rel = ns + 'officeDocument/2006/relationships';
  const xml = `xmlns:a="${ns}drawingml/2006/main" xmlns:p="${ns}presentationml/2006/main" xmlns:r="${rel}"`;
  const types = [];
  function part(path, kind, body) {
    const type = kind === 'theme' ? 'theme+xml' : 'presentationml.' + kind + '+xml';
    types.push(`<Override PartName="/ppt/${path}.xml" ContentType="application/vnd.openxmlformats-officedocument.${type}"/>`);
    add('ppt/' + path + '.xml', body);
  }
  function relations(path, links) {
    const items = links.map(([type, target], i) =>
      `<Relationship Id="rId${i+1}" Type="${rel}/${type}" Target="${target}"/>`).join('');
    add(path + '.rels', `<Relationships xmlns="${ns}package/2006/relationships">${items}</Relationships>`);
  }
  const ratio = pages[0].w / pages[0].h;
  const short = Math.min(6858000, 51206400 / Math.max(ratio, 1 / ratio));
  const W = Math.max(914400, Math.round(short * Math.max(1, ratio)));
  const H = Math.max(914400, Math.round(short * Math.max(1, 1 / ratio)));
  const group = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>';
  const common = (pic = '') => `<p:cSld><p:spTree>${group}${pic}</p:spTree></p:cSld>`;
  const inherit = '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>';
  relations('_rels/', [['officeDocument', 'ppt/presentation.xml']]);
  relations('ppt/_rels/presentation.xml', [['slideMaster', 'slideMasters/slideMaster1.xml'],
    ...pages.map((_, i) => ['slide', 'slides/slide' + (i+1) + '.xml'])]);
  const ids = pages.map((_, i) => `<p:sldId id="${256+i}" r:id="rId${2+i}"/>`).join('');
  part('presentation', 'presentation.main', `<p:presentation ${xml}>
    <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
    <p:sldIdLst>${ids}</p:sldIdLst><p:sldSz cx="${W}" cy="${H}" type="custom"/>
    <p:notesSz cx="6858000" cy="914400"/></p:presentation>`);
  relations('ppt/slideMasters/_rels/slideMaster1.xml', [['slideLayout', '../slideLayouts/slideLayout1.xml'], ['theme', '../theme/theme1.xml']]);
  part('slideMasters/slideMaster1', 'slideMaster', `<p:sldMaster ${xml}>${common()}
    <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
    <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>`);
  relations('ppt/slideLayouts/_rels/slideLayout1.xml', [['slideMaster', '../slideMasters/slideMaster1.xml']]);
  part('slideLayouts/slideLayout1', 'slideLayout', `<p:sldLayout ${xml} type="blank" preserve="1">${common()}${inherit}</p:sldLayout>`);
  const colors = ['111827','FFFFFF','253D64','EEF2F6','2454A1','23785C','F1A854','7E5CB5','D35755','4A8AAC','165CAA','773A90'];
  const scheme = 'dk1 lt1 dk2 lt2 accent1 accent2 accent3 accent4 accent5 accent6 hlink folHlink'.split(' ')
    .map((k, i) => `<a:${k}><a:srgbClr val="${colors[i]}"/></a:${k}>`).join('');
  const fonts = ['majorFont','minorFont'].map(k => `<a:${k}><a:latin typeface="Arial"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface="Arial"/></a:${k}>`).join('');
  const fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
  part('theme/theme1', 'theme', `<a:theme ${xml} name="Slides"><a:themeElements>
    <a:clrScheme name="Slides">${scheme}</a:clrScheme><a:fontScheme name="Slides">${fonts}</a:fontScheme>
    <a:fmtScheme name="Slides"><a:fillStyleLst>${fill.repeat(3)}</a:fillStyleLst>
    <a:lnStyleLst>${[9525,19050,28575].map(w => `<a:ln w="${w}">${fill}</a:ln>`).join('')}</a:lnStyleLst>
    <a:effectStyleLst>${'<a:effectStyle><a:effectLst/></a:effectStyle>'.repeat(3)}</a:effectStyleLst>
    <a:bgFillStyleLst>${fill.repeat(3)}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`);
  pages.forEach(({bytes, w, h}, i) => {
    const n = i + 1, scale = Math.min(W / w, H / h);
    const cx = Math.round(w * scale), cy = Math.round(h * scale);
    const x = Math.round((W - cx) / 2), y = Math.round((H - cy) / 2);
    const pic = `<p:pic><p:nvPicPr><p:cNvPr id="2" name="Page ${n}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>
      <p:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
      <p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>
      <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
    part('slides/slide' + n, 'slide', `<p:sld ${xml}>${common(pic)}${inherit}</p:sld>`);
    relations('ppt/slides/_rels/slide' + n + '.xml', [['slideLayout','../slideLayouts/slideLayout1.xml'],['image','../media/image' + n + '.jpg']]);
    add('ppt/media/image' + n + '.jpg', bytes);
  });
  add('[Content_Types].xml', `<Types xmlns="${ns}package/2006/content-types">
    <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
    <Default Extension="xml" ContentType="application/xml"/><Default Extension="jpg" ContentType="image/jpeg"/>
    ${types.join('')}</Types>`);
  const end = new DataView(new ArrayBuffer(22));
  end.setUint32(0, 0x06054b50, true);
  end.setUint16(8, directory.length, true);
  end.setUint16(10, directory.length, true);
  end.setUint32(12, dirSize, true);
  end.setUint32(16, offset, true);
  return new Blob([...parts, ...directory, end.buffer], {
    type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
  });
}


// 按页面容器计数，保留尚未加载的位置，防止导出中间缺页却不提示。
function pageList() {
  const anchors = Array.from(document.querySelectorAll('li[id="anchor"]'));
  const contents = node => node.matches('img,canvas') ? [node] : Array.from(node.querySelectorAll('img,canvas'));
  const isPage = el => {
    const image = el.tagName === 'IMG';
    const w = image ? el.naturalWidth : el.width, h = image ? el.naturalHeight : el.height;
    return w >= 240 && h >= 150 && (!image || (el.complete && el.currentSrc)) &&
      el.getClientRects().length > 0 && getComputedStyle(el).visibility !== 'hidden';
  };
  const best = parent => contents(parent).filter(isPage).sort((a,b) =>
    (b.naturalWidth || b.width) - (a.naturalWidth || a.width))[0] || null;
  if (anchors.length) return anchors.map(best);
  // 新版阅读器的容器名称为 anchor1、anchor2 等。保留空位，防止漏页。
  const numbered = Array.from(document.querySelectorAll('li[id^="anchor"]'))
    .filter(el=>/^anchor\d+$/.test(el.id));
  if (numbered.length) {
    const ids=numbered.map(el=>Number(el.id.slice(6)));
    const first=ids.includes(0)?0:1, max=Math.max(...ids);
    if(max<10000 && new Set(ids).size===ids.length) {
      const pages=Array(max-first+1).fill(null);
      numbered.forEach((el,i)=>{pages[ids[i]-first]=best(el);});
      return pages;
    }
    return numbered.map(best);
  }
  const imgs = Array.from(document.querySelectorAll('img.documentImg'));
  if (imgs.length) {
    const indexes = imgs.map(img => Number(img.getAttribute('index')));
    const low = Math.min(...indexes), high = Math.max(...indexes);
    if ((low === 0 || low === 1) && high < 10000 && indexes.every(Number.isInteger) &&
        new Set(indexes).size === imgs.length && imgs.every(img => img.hasAttribute('index'))) {
      const result = Array(high-low+1).fill(null);
      imgs.forEach((el, i) => { result[indexes[i]-low] = best(el); });
      return result;
    }
    return imgs.map(best);
  }
  if (!isViewer()) return [];
  const pages = Array.from(document.querySelectorAll('.textLayer ~ canvas, .page[data-page-number], .page[data-page-index]'));
  if (pages.length) return pages.map(best);
  return Array.from(document.querySelectorAll('img,canvas')).filter(el =>
    isPage(el) && el.getBoundingClientRect().width >= Math.min(300, innerWidth * 0.55));
}
function rangeOf(text, count) {
  const raw = text.trim();
  if (!count) throw Error('这里还没有识别到预览页。请在课件预览框内打开面板。');
  if (!raw) return [1,count];
  const m = /^(\d+)(?:\s*[-—–~至]\s*(\d+))?$/.exec(raw);
  if (!m || +m[1] < 1 || +(m[2] || m[1]) > count || +(m[2] || m[1]) < +m[1])
    throw Error('请输入 1 至 ' + count + ' 之间的单页或连续范围，例如 1-5。');
  return [+m[1],+(m[2] || m[1])];
}
function check(signal) {
  if (signal.aborted) throw Error('已停止。');
}
// 每次绘制都新建画布。失败的跨域画布不能继续用于下一次编码。
async function paintJpeg(image,w,h,signal) {
  check(signal);
  const canvas=document.createElement('canvas');
  try {
    canvas.width=w; canvas.height=h;
    const ctx=canvas.getContext('2d',{alpha:false});
    if(!ctx) throw Error('无法创建画布，请关闭部分标签页后重试。');
    ctx.fillStyle='#fff';
    ctx.fillRect(0,0,w,h);
    ctx.drawImage(image,0,0,w,h);
    const blob=await new Promise(resolve=>canvas.toBlob(resolve,'image/jpeg',0.955));
    check(signal);
    if(!blob?.size || (blob.type && blob.type!=='image/jpeg')) throw Error('浏览器无法编码此页。');
    const bytes=new Uint8Array(await blob.arrayBuffer());
    check(signal);
    return {bytes,w,h};
  } finally { canvas.width=canvas.height=1; }
}
async function decodePreview(blob,signal) {
  check(signal);
  if(typeof createImageBitmap==='function') {
    try {
      const image=await createImageBitmap(blob);
      return {image,width:image.width,height:image.height,free:()=>image.close()};
    } catch { check(signal); }
  }
  const error='预览图解码失败，请刷新章节后重试。';
  if(typeof Image!=='function') throw Error(error);
  const url=URL.createObjectURL(blob);
  try {
    const image=new Image();
    image.src=url;
    await image.decode();
    check(signal);
    return {image,width:image.naturalWidth,height:image.naturalHeight,free:()=>URL.revokeObjectURL(url)};
  } catch {
    URL.revokeObjectURL(url);
    check(signal);
    throw Error(error);
  }
}
async function jpeg(el,signal) {
  const isImg=el.tagName==='IMG', src=el.currentSrc;
  const w=isImg?el.naturalWidth:el.width, h=isImg?el.naturalHeight:el.height;
  const scale=Math.min(1,4096/Math.max(w,h));
  const width=Math.max(1,Math.round(w*scale)),height=Math.max(1,Math.round(h*scale));
  try { return await paintJpeg(el,width,height,signal); }
  catch(e) {
    check(signal);
    if(!isImg || !src) throw Error('该画布无法导出，请刷新后重试。');
    if(!/^https:\/\//i.test(src)) throw Error('此预览图无法直接读取，请刷新后重试。');
  }
  // 只重读这一页已经展示的地址，不构造新的图片地址，不修改签名或来源。
  const blob=await getBytes(el,src,signal);
  const decoded=await decodePreview(blob,signal);
  try {
    check(signal);
    if(!el.isConnected || el.currentSrc!==src) throw Error('课件预览已经变化，请重新打开面板。');
    if(!(decoded.width>=240 && decoded.height>=150) ||
       Math.abs(decoded.width/decoded.height-w/h)>0.04)
      throw Error('读取到的图片与预览尺寸不符，请刷新课件。');
    return await paintJpeg(decoded.image,width,height,signal);
  } finally { decoded.free(); }
}

// 写入逐页 JPEG，横竖版按每页比例保留。
function makePdf(pages) {
  const chunks = [], offsets = [], enc = new TextEncoder();
  let size = 0;
  const write = part => {
    if (typeof part === 'string') part = enc.encode(part);
    chunks.push(part);
    size += part.byteLength;
  };
  const start = n => { offsets[n] = size; write(n + ' 0 obj\n'); };
  const end = () => write('\nendobj\n');
  write('%PDF-1.4\n%âãÏÓ\n');
  start(1); write('<< /Type /Catalog /Pages 2 0 R >>'); end();
  start(2);
  write('<< /Type /Pages /Count '+pages.length+' /Kids [ '+pages.map((_,i) => (3+i*3)+' 0 R').join(' ')+' ] >>');
  end();
  pages.forEach(({w,h,bytes},i) => {
    const n=3+3*i, width=w*0.75, height=h*0.75;
    const draw='q\n'+width+' 0 0 '+height+' 0 0 cm\n/Image1 Do\nQ\n';
    start(n);
    write('<< /Type /Page /Parent 2 0 R /MediaBox [0 0 '+width+' '+height+'] /Resources << /XObject << /Image1 '+
      (n+1)+' 0 R >> >> /Contents '+(n+2)+' 0 R >>'); end();
    start(n+1);
    write('<< /Type /XObject /Subtype /Image /Width '+w+' /Height '+h+
      ' /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length '+bytes.length+' >>\nstream\n');
    write(bytes); write('\nendstream'); end();
    start(n+2); write('<< /Length '+draw.length+' >>\nstream\n'+draw+'endstream'); end();
  });
  const xref=size;
  write('xref\n0 '+offsets.length+'\n0000000000 65535 f \n');
  offsets.slice(1).forEach(off => write(String(off).padStart(10,'0')+' 00000 n \n'));
  write('trailer\n<< /Size '+offsets.length+' /Root 1 0 R >>\nstartxref\n'+xref+'\n%%EOF\n');
  return new Blob(chunks,{type:mime.pdf});
}



function isViewer() {
  return /\/screen\//i.test(location.pathname) ||
    !!document.querySelector('li[id^="anchor"],img.documentImg,.page[data-page-number] canvas');
}
function meta() {
  const own = parseId(location.href);
  let data;
  try {
    const frame = window.frameElement;
    if (frame) data = JSON.parse(frame.getAttribute('data') || '{}');
  } catch { /* 跨域时只使用当前预览页提供的信息 */ }
  const frameId=parseId(data?.objectid || data?.objectId).toLowerCase();
  const conflict=own && frameId && own.toLowerCase()!==frameId;
  const restricted=[data?.canDownload,data?.allowDownload,data?.downloadable].some(
    value=>/^(false|0|no)$/i.test(String(value))) ||
    /^(true|1|yes)$/i.test(String(data?.disableDownload)) ||
    !!document.querySelector('[data-allow-download="false"],[data-can-download="false"]');
  const name = cleanBase(data?.name || data?.filename || data?.fileName ||
    document.querySelector('meta[property="og:title"]')?.content || document.title);
  return {
    id: conflict?'':(own || frameId), restricted,
    name: !name || /^(超星|泛雅|学习通|预览|文档预览|课件预览|在线预览|文档阅读|超星云盘|云盘|文件预览|学习页面)$/.test(name) ||
      /^(?:file_)?[a-f0-9]{32}$/i.test(name) ? '课程课件' : name
  };
}

function mount() {
  const host = document.createElement('div');
  host.id = 'cx-slides-save';
  host.style.cssText = 'all:initial!important;position:fixed!important;right:18px!important;top:12px!important;z-index:2147483645!important;display:block!important;';
  const root = host.attachShadow({mode:'closed'});
  const el = (name, parent, text, cls) => {
    const node = document.createElement(name);
    if (text) node.textContent = text;
    if (cls) node.className = cls;
    parent.appendChild(node);
    return node;
  };
  el('style',root,`
    * { box-sizing:border-box; font:13px/1.55 "Microsoft YaHei","PingFang SC",sans-serif; }
    [hidden] {display:none!important}
    button,a {cursor:pointer} button,input {border-radius:8px;outline-offset:3px;}
    button {padding:8px 11px;font-weight:600;background:#edf4ff;border:0;color:#194676}
    button:hover {filter:brightness(.96)}
    button:disabled {cursor:wait;opacity:.65}
    button:focus-visible,a:focus-visible,input:focus-visible {outline:2px solid #348bdf}
    .main,.tab {color:#fff;background:#1559a3}
    .pill {display:flex;align-items:stretch;justify-content:flex-end;width:max-content;margin-left:auto;
      box-shadow:0 2px 8px #0e335435;border:1px solid #ffffff75;border-radius:20px;overflow:hidden;background:#1559a3}
    .tab {padding:6px 12px 6px 15px;font-size:13px;border:0;border-radius:0;min-height:34px}
    .pill button:focus-visible {outline-offset:-3px;outline-color:white}
    .arrow {min-width:31px;padding:4px 9px 5px 8px;font-size:15px;border-left:1px solid #ffffff59}
    .notice {margin:6px 0 0 auto;background:#fff;box-shadow:0 2px 10px #17395829;border-radius:8px;
      color:#164670;max-width:min(255px,calc(100vw - 36px));padding:7px 11px;overflow-wrap:anywhere}
    .box {background:#fff;color:#142c43;border:1px solid #d7e3ef;box-shadow:0 9px 32px #15365730;
      width:min(312px,calc(100vw - 30px));max-height:calc(100vh - 26px);overflow:auto;
      padding:16px;border-radius:14px;text-align:left;overscroll-behavior:contain}
    .row {display:flex;align-items:center;justify-content:space-between;gap:8px}
    strong {font-size:16px;font-weight:700} .close {background:#fff;color:#4d6681;font-size:20px;padding:0 6px}
    label {display:block;margin-top:9px;color:#3c5870;font-weight:600;font-size:12px}
    input {padding:7px 9px;width:100%;border:1px solid #ccdae7;display:block;margin-top:4px;background:#fff;color:#1a334a}
    .main {width:100%;margin-top:12px;font-size:14px}
    .sub {margin-top:14px;padding-top:12px;border-top:1px solid #e1e9f1}
    .sub b {font-weight:600} .sub button {flex:1} .sub .row:last-child {margin-top:9px}
    .note,small {color:#526981;font-size:12px;line-height:1.6;overflow-wrap:anywhere}
    .note {margin-top:9px} .ok {color:#09663f} .bad {color:#a43b1b}
    a {color:#0c559b;font-weight:600;text-decoration:underline;overflow-wrap:anywhere}
    .stop {margin-top:6px;background:#fff1ed;color:#963b1d}
  `);
  const pill = el('div',root,null,'pill');
  const tab = el('button',pill,'保存课件','tab');
  tab.title='一键下载当前课件原件';
  const arrow = el('button',pill,'▾','tab arrow');
  arrow.title='更多保存选项';
  arrow.setAttribute('aria-label','更多保存选项');
  const notice = el('div',root,null,'notice');
  notice.setAttribute('aria-live','polite'); notice.hidden=true;
  const box = el('section',root,null,'box');
  box.setAttribute('aria-label','保存学习通课件');
  box.hidden=true;
  const head = el('div',box,null,'row');
  el('strong',head,'保存课件 · 1.0.4');
  const close = el('button',head,'×','close');
  close.setAttribute('aria-label','收起面板');
  const field = (parent, text, hint) => {
    const label=el('label',parent,text), input=el('input',label);
    input.type='text'; input.autocomplete='off'; input.spellcheck=false; input.placeholder=hint;
    return input;
  };
  const ref = field(box,'当前课件 ID（自动识别）','等待课件加载');
  ref.readOnly=true;
  
  const download = el('button',box,'下载当前课件原件','main');
  const status = el('div',box,null,'note');
  status.setAttribute('role','status');
  const link = el('a',box);
  link.hidden=true;
  const stop = el('button',box,'停止','stop'); stop.hidden=true;
  const more = el('div',box,null,'sub');
  const row = el('div',more,null,'row');
  el('b',row,'用预览图另存');
  const count = el('small',row);
  const title=field(more,'图片版文件名（选填）','默认使用课件标题');
  title.maxLength=110;
  const range = field(more,'页码范围','留空保存全部，或输入 1-10');
  const buttons = el('div',more,null,'row');
  const slides = el('button',buttons,'图片版 PPTX');
  const pdf = el('button',buttons,'图片版 PDF');
  el('div',box,'仅保存获准使用的资料。图片版每页是一张图，不含原稿文字框、动画或备注。','note');
  document.body.appendChild(host);
  const say=(text,kind='') => { status.textContent=text; status.className='note '+kind; };
  let job=null, lastUrl='', timer=null, lastId='', fileTimer, hintTimer, nextClick=0;
  function hint(text) {
    clearTimeout(hintTimer);
    notice.textContent=text; notice.hidden=!box.hidden || !text;
    if (!notice.hidden) hintTimer=setTimeout(()=>{ notice.hidden=true; },3600);
  }
  function discard() {
    clearTimeout(fileTimer);
    if (lastUrl) URL.revokeObjectURL(lastUrl);
    lastUrl=''; link.hidden=true; link.removeAttribute('href');
  }
  function offer(blob,filename,auto) {
    discard();
    lastUrl=URL.createObjectURL(blob);
    link.href=lastUrl; link.download=filename;
    link.textContent=(auto ? '未开始下载？点此保存 ' : '另存原 PDF · ')+filename;
    link.hidden=false;
    if (auto) link.click();
    fileTimer=setTimeout(discard,300000);
  }
  function summary() {
    const list=pageList();
    more.hidden=!list.length;
    count.textContent='预览已加载 '+list.filter(Boolean).length+' / '+list.length+' 页';
  }
  function show() {
    const source=meta();
    if (box.hidden && !job && (lastId !== source.id || !status.textContent)) {
      discard();
      lastId=source.id; ref.value=source.id; title.value=''; range.value='';
      say(source.id?'已识别当前课件，原件沿用学习通文件名。':'未识别到文件 ID，请等课件加载完成再试。');
    }
    pill.hidden=true; box.hidden=false; hint('');
    summary();
    clearInterval(timer);
    timer=setInterval(summary,1200);
  }
  function hide() {
    clearInterval(timer); pill.hidden=false; box.hidden=true;
  }
  function bind(node,fn) {
    node.addEventListener('click',e => {
      if (!e.isTrusted) return;
      e.preventDefault(); e.stopPropagation(); fn();
    });
  }
  bind(arrow,show); bind(close,hide);
  bind(tab,()=>{
    if(job) return;
    const source=meta();
    if(source.id===lastId && Date.now()<nextClick) return;
    if(!source.id) { show(); return; }
    // 切换课件后不复用上一份课件的输入。
    if(lastId!==source.id) { title.value=''; range.value=''; }
    lastId=source.id; ref.value=source.id;
    hint(''); run('original',true);
  });
  box.addEventListener('keydown', e=>{ e.stopPropagation(); if (e.key==='Escape') hide(); });
  bind(stop,()=>job?.abort());
  async function run(which,quick=false) {
    if (job) return;
    discard();
    job=new AbortController();
    const signal=job.signal;
    const controls=[ref,title,range,download,slides,pdf,tab];
    controls.forEach(c=>{c.disabled=true;});
    stop.hidden=false;
    const progress=(msg,short) => { say(msg); tab.textContent=short || '正在保存…'; };
    try {
      const custom=quick?'':cleanBase(title.value), source=meta();
      if (which==='original') {
        const id=source.id;
        ref.value=id;
        lastId=id;
        const url=currentReader(source);
        const current=()=>{
          const now=meta();
          return host.isConnected && now.id===id && !now.restricted;
        };
        const answer=await backgroundDownload(url,id,signal,progress,current);
        check(signal);
        say(answer,'ok');
        nextClick=Date.now()+1800;
        hint(answer);
      } else {
        if(source.restricted) throw Error('当前课件标记为不可下载，未导出。');
        if (ref.value.trim() && ref.value!==source.id)
          throw Error('课件已切换，请重新打开保存菜单。');
        const list=pageList(), [a,b]=rangeOf(range.value,list.length);
        const chosen=list.slice(a-1,b);
        const missing=chosen.findIndex(x=>!x);
        if (missing!==-1) throw Error('第 '+(a+missing)+' 页还没加载。请在课件中滚动到该页，再重新导出。');
        const pages=[], initial=chosen.map(x=>x.currentSrc);
        const unchanged=(el,i)=>{
          const now=meta();
          if(!el.isConnected || initial[i]!==el.currentSrc || source.id!==now.id || now.restricted)
            throw Error('课件预览已经变化，请重新打开面板。');
        };
        let size=0;
        for (let i=0;i<chosen.length;i++) {
          check(signal);
          const n=a+i, el=chosen[i];
          const label='第 '+n+' 页 · '+(i+1)+' / '+chosen.length;
          progress('正在整理'+label,(i+1)+' / '+chosen.length);
          unchanged(el,i);
          try {
            const page=await jpeg(el,signal);
            unchanged(el,i);
            pages.push(page); size+=page.bytes.byteLength;
          } catch(e) {
            check(signal);
            throw Error('第 '+n+' 页保存失败。'+(e.message || '请重新加载后再试。'));
          }
          if (size > 320*MB) throw Error('图片体积较大，请按页码分段导出。');
        }
        check(signal);
        progress('正在生成 '+which.toUpperCase()+'…');
        await new Promise(resolve=>setTimeout(resolve,20));
        check(signal);
        unchanged(chosen[chosen.length-1],chosen.length-1);
        const result=which==='pdf'?makePdf(pages):makePptx(pages);
        const suffix=(a!==1 || b!==list.length)?'_'+a+'-'+b:'';
        offer(result,(custom || source.name)+'_图片版'+suffix+'.'+which,true);
        say('已生成图片版 '+which.toUpperCase()+'，共 '+pages.length+' 页。请核对预览总页数。','ok');
      }
    } catch(e) {
      say(signal.aborted?'已停止。':(e.message || '操作失败，请重新打开课件后再试。'),'bad');
      if (quick && !signal.aborted && box.hidden) show();
    }
    finally {
      job=null; controls.forEach(c=>{c.disabled=false;});
      stop.hidden=true; tab.textContent='保存课件';
    }
  }
  bind(download,()=>run('original')); bind(slides,()=>run('pptx')); bind(pdf,()=>run('pdf'));
  window.addEventListener('pagehide',()=>{ job?.abort(); discard(); hide(); });
  return show;
}

// 直接在课件预览子框架内运行，不访问其他章节。
let openPanel;
function ensurePanel() {
  if (!openPanel) openPanel=mount();
  return openPanel;
}
function detectViewer() {
  if (openPanel) return true;
  if (isViewer() || (/\/ananas\/modules\/(?:ppt|pdf)\//i.test(location.pathname) &&
      !document.querySelector('iframe') && parseId(location.href))) {
    ensurePanel(); return true;
  }
  return false;
}
if (!detectViewer()) {
  const observer=new MutationObserver(()=>{ if (detectViewer()) observer.disconnect(); });
  observer.observe(document.body,{childList:true,subtree:true});
  setTimeout(()=>observer.disconnect(),60000);
}
})();

