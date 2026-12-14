(() => {
  'use strict';
  const style = document.createElement('style');
  style.textContent = `
    #receipt-launch{position:fixed;bottom:22px;right:22px;z-index:2147483000;border:0;border-radius:30px;padding:13px 20px;background:#1956b8;color:white;font:600 15px system-ui,sans-serif;box-shadow:0 5px 22px #0003;cursor:pointer}
    #receipt-shade{position:fixed;inset:0;background:#0008;z-index:2147483001;display:none;align-items:center;justify-content:center;padding:16px;box-sizing:border-box}
    #receipt-shade[data-open="true"]{display:flex}
    #receipt-modal{width:min(980px,100%);max-height:92vh;display:flex;flex-direction:column;background:white;color:#1b2533;border-radius:15px;box-shadow:0 14px 60px #0005;font:14px system-ui,'Malgun Gothic',sans-serif;overflow:hidden}
    #receipt-modal *{box-sizing:border-box}
    #receipt-modal header{padding:16px 20px;border-bottom:1px solid #e6e9ee;display:flex;align-items:center;gap:10px;flex-wrap:wrap}
    #receipt-modal h2{font-size:19px;margin:0;flex:1}
    #receipt-modal button{cursor:pointer;border-radius:7px;padding:8px 12px;border:1px solid #cbd5e1;background:white;color:#1b2533;font-weight:600}
    #receipt-modal button:disabled{opacity:.45;cursor:wait}
    #receipt-modal .close{font-size:22px;border:0;padding:3px 10px}
    #receipt-controls{display:flex;gap:12px;padding:13px 20px;align-items:center;flex-wrap:wrap}
    #receipt-search{flex:1;min-width:170px;padding:10px;border:1px solid #cbd5e1;border-radius:7px;font:inherit}
    #receipt-filter{padding:10px;border-radius:7px;border:1px solid #cbd5e1;background:#fff}
    #receipt-msg{min-height:23px;padding:0 20px;color:#475569}
    #receipt-scroll{overflow:auto;padding:0 16px 20px}
    #receipt-table{border-collapse:collapse;width:100%;font-size:13px;white-space:nowrap}
    #receipt-table th,#receipt-table td{padding:10px 8px;text-align:left;border-bottom:1px solid #e8edf3}
    #receipt-table th{position:sticky;top:0;background:#f3f6fb;z-index:1}
    #receipt-table td.name{white-space:normal;min-width:170px}
    #receipt-table .done{color:#13653b;font-weight:700}
    #receipt-table .pending{color:#9a5400;font-weight:700}
    #receipt-table button.mark{background:#17633e;color:white;border-color:#17633e}
    #receipt-table button.undo{background:#fff;color:#8e2930;border-color:#d5a3a5}
    @media(max-width:600px){#receipt-launch{right:12px;bottom:12px}#receipt-modal{max-height:94vh}#receipt-scroll{padding:0 10px 12px}}
  `;
  document.head.append(style);
  const launcher = document.createElement('button');
  launcher.id = 'receipt-launch'; launcher.type = 'button'; launcher.textContent = '📦 수령 관리';
  launcher.setAttribute('aria-label','주문 수령 상태 관리');
  const shade = document.createElement('div'); shade.id = 'receipt-shade'; shade.setAttribute('role','presentation');
  shade.innerHTML = `<section id="receipt-modal" role="dialog" aria-modal="true" aria-labelledby="receipt-title">
    <header><h2 id="receipt-title">📦 시약 수령 관리</h2><button type="button" id="receipt-refresh">새로고침</button><button type="button" id="receipt-close" class="close" aria-label="닫기">×</button></header>
    <div id="receipt-controls"><input id="receipt-search" type="search" placeholder="시약명, 공급사, 코드 검색" aria-label="주문 검색"><select id="receipt-filter" aria-label="수령 상태 필터"><option value="all">전체</option><option value="pending">미수령</option><option value="done">수령 완료</option></select></div>
    <div id="receipt-msg" aria-live="polite"></div>
    <div id="receipt-scroll"><table id="receipt-table"><thead><tr><th>주문일</th><th>시약</th><th>규격</th><th>수량</th><th>공급사</th><th>상태</th><th>변경</th></tr></thead><tbody id="receipt-body"></tbody></table></div>
  </section>`;
  document.body.append(launcher, shade);
  const $ = id => document.getElementById(id);
  let records = [], busy = false;
  const msg = text => { $('receipt-msg').textContent = text; };
  const cell = (tr, content, className='') => { const td = document.createElement('td');td.textContent=String(content??'');if(className)td.className=className;tr.append(td);return td; };
  function render(){
    const q = $('receipt-search').value.trim().toLowerCase(), filter = $('receipt-filter').value;
    const list = records.filter(r => (filter==='all'||(filter==='done' ? r.received : !r.received)) && [r.name,r.supplier,r.code,r.date,r.size].some(v=>String(v||'').toLowerCase().includes(q)));
    const tbody = $('receipt-body');tbody.replaceChildren();
    for(const r of list){
      const tr=document.createElement('tr');
      cell(tr,r.date);cell(tr,r.name,'name');cell(tr,r.size);cell(tr,r.qty);cell(tr,r.supplier);
      cell(tr,r.received?'수령 완료 (O)':'미수령',r.received?'done':'pending');
      const td=document.createElement('td'), b=document.createElement('button');
      b.type='button';b.textContent=r.received?'↩ 수령 취소':'✓ 수령 완료';b.className=r.received?'undo':'mark';b.disabled=busy;
      b.addEventListener('click',()=>toggle(r));td.append(b);tr.append(td);tbody.append(tr);
    }
    msg(`표시 ${list.length}건 / 최근 주문 ${records.length}건 · 버튼을 누르면 엑셀 N열 수령여부가 즉시 저장됩니다.`);
    if(!list.length){const tr=document.createElement('tr');const td=cell(tr,'표시할 주문이 없습니다.');td.colSpan=7;tbody.append(tr);}
  }
  async function load(){
    msg('엑셀에서 주문 목록을 가져오는 중…');
    try{
      const res=await fetch('/api/receipts',{cache:'no-store'}), data=await res.json();
      if(!res.ok)throw Error(data.error||`조회 실패 (${res.status})`);
      records=data.rows||[];render();
    }catch(e){msg(`조회 오류: ${e.message}`);}
  }
  async function toggle(r){
    if(busy)return;
    const next=!r.received;
    if(!window.confirm(`${r.name} (${r.size})\n${r.date} / ${r.supplier}\n\n${next?'수령 완료(O)로 표시':'수령 완료(O) 표시를 취소'}할까요?`))return;
    busy=true;render();msg('엑셀에 저장하는 중…');
    try{
      const response=await fetch('/api/receipt',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({row:r.row,code:r.code,received:next})});
      const result=await response.json();
      if(!response.ok)throw Error(result.error||`변경 실패 (${response.status})`);
      await load();
    }catch(e){msg(`수정 오류: ${e.message}`);window.alert(`수령 상태를 변경하지 못했어요.\n${e.message}`);}
    finally{busy=false;for(const b of $('receipt-body').querySelectorAll('button'))b.disabled=false;}
  }
  launcher.addEventListener('click',()=>{shade.dataset.open='true';load();});
  $('receipt-close').addEventListener('click',()=>{shade.dataset.open='false';});
  $('receipt-refresh').addEventListener('click',load);
  $('receipt-search').addEventListener('input',render);
  $('receipt-filter').addEventListener('change',render);
  shade.addEventListener('click',e=>{if(e.target===shade)shade.dataset.open='false';});
  document.addEventListener('keydown',e=>{if(e.key==='Escape')shade.dataset.open='false';});
})();
