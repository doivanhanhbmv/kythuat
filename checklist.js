/* ===== Checklist kiểm tra hằng ngày (2 lần/ngày) + báo cáo Excel theo tháng ===== */
let ckItems=[], ckLogs=[], ckHistoryLoaded=false, cfgRows=[], cfgDevice=null, viewingLog=null, formDevice=null, formSlot=1;
const SLOT_NAME={1:"Lần 1",2:"Lần 2"};
const KIND_NAME={check:"Đạt / Không đạt",number:"Nhập số",text:"Ghi chú chữ"};
const TEMPLATES={
  "Điện":[["Đèn báo / màn hình hiển thị bình thường","check"],["Điện áp","number","V"],["Dòng tải","number","A"],["Nhiệt độ thiết bị","number","°C"],["Không có tiếng ồn, mùi lạ","check"]],
  "IT":[["Nguồn điện ổn định","check"],["Đèn trạng thái / kết nối mạng bình thường","check"],["Nhiệt độ thiết bị","number","°C"],["Dịch vụ / ứng dụng hoạt động","check"]],
  "Hệ thống lạnh":[["Nhiệt độ cấp","number","°C"],["Nhiệt độ hồi","number","°C"],["Áp suất","number","bar"],["Dòng máy nén","number","A"],["Không rò rỉ nước / gas","check"]],
  "Khu bay":[["Ngoại quan thiết bị sạch, nguyên vẹn","check"],["Hoạt động đúng chức năng","check"],["Ghi chú bổ sung","text"]],
  "Thiết bị khác":[["Ngoại quan thiết bị","check"],["Hoạt động bình thường","check"]]
};
const numOrNull=v=>(v===null||v===undefined||v==="")?null:Number(v);
const fmtDate=s=>{const [y,m,d]=String(s).split("-");return `${d}/${m}/${y}`;};
const rangeText=it=>{const a=numOrNull(it.min_val??it.min),b=numOrNull(it.max_val??it.max);return a!==null&&b!==null?`${a} – ${b}`:a!==null?`≥ ${a}`:b!==null?`≤ ${b}`:"";};

/* ---------- Khung checklist trong chi tiết thiết bị ---------- */
function checklistSectionHTML(){
  return `<div class="check-section"><div class="photo-head"><h3>Checklist kiểm tra hôm nay</h3>${isMaster()?'<button class="secondary" id="ckConfigBtn" type="button">⚙ Cấu hình checklist</button>':""}</div>
  <p class="muted">Mỗi thiết bị kiểm tra 2 lần/ngày (Lần 1 và Lần 2). Ngày mới tính từ 00:00.</p>
  <div id="checklistSlots" class="slot-grid"><p class="muted">Đang tải checklist...</p></div>
  <button class="text-btn" id="ckHistoryBtn" type="button">Xem lịch sử checklist ▾</button><div id="checklistHistory" class="hidden"></div></div>`;
}
async function loadChecklist(d){
  ckHistoryLoaded=false;
  const [a,b]=await Promise.all([
    client.from("checklist_items").select("*").eq("device_id",d.id).order("sort_order"),
    client.from("checklist_logs").select("*").eq("device_id",d.id).eq("log_date",vnToday()).order("slot")]);
  if(String(selectedId)!==String(d.id))return;
  if(a.error||b.error){$("checklistSlots").innerHTML=`<p class="error">${safe((a.error||b.error).message)} (đã chạy checklist.sql chưa?)</p>`;return;}
  ckItems=a.data||[];ckLogs=b.data||[];
  if($("ckConfigBtn"))$("ckConfigBtn").onclick=()=>openConfig(d);
  $("ckHistoryBtn").onclick=()=>toggleHistory(d);
  renderSlots(d);
}
function renderSlots(d){
  const el=$("checklistSlots");
  if(!ckItems.length&&!ckLogs.length){el.innerHTML=`<p class="muted">Thiết bị này chưa có checklist. ${isMaster()?"Bấm “Cấu hình checklist” để tạo.":"Liên hệ Master để cấu hình."}</p>`;return;}
  el.innerHTML=[1,2].map(s=>{
    const l=ckLogs.find(x=>x.slot===s);
    if(l)return `<div class="slot done${l.overall==="Đạt"?"":" bad"}"><b>${SLOT_NAME[s]} · ${l.overall==="Đạt"?"✔ Đạt":"✖ Không đạt"}</b><span class="muted">${fmtTime(l.performed_at)} · ${safe(l.performer_name)}</span><button class="secondary" data-ck-view="${l.id}" type="button">Xem phiếu</button></div>`;
    return `<div class="slot todo"><b>${SLOT_NAME[s]} · Chưa kiểm tra</b><span class="muted">${ckItems.length} hạng mục</span>${ckItems.length?`<button class="primary" data-ck-fill="${s}" type="button">Điền checklist</button>`:""}</div>`;
  }).join("");
  el.querySelectorAll("[data-ck-fill]").forEach(b=>b.onclick=()=>openCheckForm(d,+b.dataset.ckFill));
  el.querySelectorAll("[data-ck-view]").forEach(b=>b.onclick=()=>openLogView(d,ckLogs.find(x=>x.id===b.dataset.ckView)));
}
async function toggleHistory(d){
  const box=$("checklistHistory");
  if(!box.classList.contains("hidden")){box.classList.add("hidden");$("ckHistoryBtn").textContent="Xem lịch sử checklist ▾";return;}
  box.classList.remove("hidden");$("ckHistoryBtn").textContent="Ẩn lịch sử checklist ▴";
  if(ckHistoryLoaded)return;box.innerHTML="<p class='muted'>Đang tải...</p>";
  const {data,error}=await client.from("checklist_logs").select("*").eq("device_id",d.id).order("log_date",{ascending:false}).order("slot",{ascending:false}).limit(62);
  if(error){box.innerHTML=`<p class="error">${safe(error.message)}</p>`;return;}
  ckHistoryLoaded=true;
  box.innerHTML=(data||[]).map(l=>`<button type="button" class="ck-hist" data-id="${l.id}"><span>${fmtDate(l.log_date)} · ${SLOT_NAME[l.slot]}</span><span>${safe(l.performer_name)}</span><span class="pill ${l.overall==="Đạt"?"normal":"fault"}">${l.overall}</span></button>`).join("")||"<p class='muted'>Chưa có phiếu nào.</p>";
  box.querySelectorAll(".ck-hist").forEach(b=>b.onclick=()=>openLogView(d,data.find(x=>x.id===b.dataset.id)));
}

/* ---------- Điền checklist ---------- */
function openCheckForm(d,slot){
  formDevice=d;formSlot=slot;
  $("ckTitle").textContent=`Checklist ${SLOT_NAME[slot]} · ${d.name}`;
  $("ckSub").textContent=`${d.code} · ${fmtDate(vnToday())}`;
  $("ckFields").innerHTML=ckItems.map((it,i)=>{
    const r=rangeText(it);
    if(it.kind==="check")return `<fieldset class="ck-row"><legend>${safe(it.label)}</legend><label class="ck-opt"><input type="radio" name="ck_${i}" value="Đạt" required> Đạt</label><label class="ck-opt"><input type="radio" name="ck_${i}" value="Không đạt"> Không đạt</label></fieldset>`;
    if(it.kind==="number")return `<div class="ck-row"><label for="ck_${i}">${safe(it.label)}${it.unit?` (${safe(it.unit)})`:""}${r?` <small class="muted">Ngưỡng: ${r}</small>`:""}</label><input id="ck_${i}" name="ck_${i}" type="number" step="any" inputmode="decimal" required data-min="${it.min_val??""}" data-max="${it.max_val??""}"><small class="ck-warn hidden">Ngoài ngưỡng cho phép</small></div>`;
    return `<div class="ck-row"><label for="ck_${i}">${safe(it.label)}</label><input id="ck_${i}" name="ck_${i}" type="text"></div>`;
  }).join("");
  $("ckFields").querySelectorAll('input[type=number]').forEach(inp=>inp.oninput=()=>{
    const v=inp.value===""?null:Number(inp.value),mn=numOrNull(inp.dataset.min),mx=numOrNull(inp.dataset.max);
    const out=v!==null&&((mn!==null&&v<mn)||(mx!==null&&v>mx));
    inp.classList.toggle("out",out);inp.nextElementSibling.classList.toggle("hidden",!out);});
  $("ckName").value=profile.full_name||currentUser.email;$("ckNote").value="";
  $("checkDialog").showModal();
}
async function saveCheck(){
  const d=formDevice,form=$("checkForm"),fd=new FormData(form);
  const items=ckItems.map((it,i)=>{
    const raw=String(fd.get("ck_"+i)??"").trim(),base={label:it.label,kind:it.kind,unit:it.unit||"",min:numOrNull(it.min_val),max:numOrNull(it.max_val)};
    if(it.kind==="check")return {...base,value:raw,ok:raw==="Đạt"};
    if(it.kind==="number"){const n=Number(raw),out=(base.min!==null&&n<base.min)||(base.max!==null&&n>base.max);return {...base,value:n,ok:!out};}
    return {...base,value:raw,ok:null};
  });
  const overall=items.some(x=>x.ok===false)?"Không đạt":"Đạt";
  const btn=$("ckSubmit");btn.disabled=true;btn.textContent="Đang lưu...";
  const {error}=await client.from("checklist_logs").insert({device_id:d.id,slot:formSlot,performer_name:$("ckName").value.trim(),items,overall,note:$("ckNote").value.trim()});
  btn.disabled=false;btn.textContent="Lưu checklist";
  if(error){alert(error.code==="23505"?`${SLOT_NAME[formSlot]} hôm nay của thiết bị này đã được điền rồi.`:error.message);if(error.code==="23505"){$("checkDialog").close();loadChecklist(d);}return;}
  $("checkDialog").close();await loadChecklist(d);
  if(overall==="Không đạt"&&d.status==="Bình thường"&&confirm("Phiếu có hạng mục KHÔNG ĐẠT. Bạn có muốn báo hỏng thiết bị ngay không?"))openStatusDialog(d,"Hư hỏng");
}

/* ---------- Xem phiếu ---------- */
function openLogView(d,l){
  if(!l)return;viewingLog=l;
  $("lvTitle").textContent=`${SLOT_NAME[l.slot]} · ${fmtDate(l.log_date)} · ${l.overall}`;
  $("lvMeta").textContent=`${d.code} · ${d.name} — ${l.performer_name}, lúc ${fmtTime(l.performed_at)}`;
  $("lvBody").innerHTML=`<table class="lv-table"><tbody>${(l.items||[]).map(it=>`<tr class="${it.ok===false?"bad":""}"><td>${safe(it.label)}</td><td>${safe(it.value)}${it.kind==="number"&&it.unit?" "+safe(it.unit):""}</td><td>${it.ok===false?"✖ Không đạt":it.ok?"✔":""}</td></tr>`).join("")}</tbody></table>${l.note?`<p><b>Ghi chú:</b> ${safe(l.note)}</p>`:""}`;
  $("lvDelete").classList.toggle("hidden",!isMaster());
  $("logViewDialog").showModal();
}
async function deleteLog(){
  if(!viewingLog||!confirm("Xóa phiếu checklist này? Hành động không thể hoàn tác."))return;
  const {error}=await client.from("checklist_logs").delete().eq("id",viewingLog.id);
  if(error)return alert(error.message);
  $("logViewDialog").close();if(selectedId)loadChecklist(devices.find(x=>String(x.id)===String(selectedId)));
}

/* ---------- Master cấu hình checklist ---------- */
function openConfig(d){
  cfgDevice=d;$("cfgTitle").textContent=`Cấu hình checklist · ${d.name}`;
  cfgRows=ckItems.map(it=>({label:it.label,kind:it.kind,unit:it.unit||"",min:it.min_val??"",max:it.max_val??""}));
  if(!cfgRows.length)cfgRows=[{label:"",kind:"check",unit:"",min:"",max:""}];
  renderCfg();$("cfgDialog").showModal();
}
function renderCfg(){
  $("cfgRows").innerHTML=cfgRows.map((r,i)=>{const n=r.kind==="number";return `<div class="cfg-row" data-i="${i}">
    <input data-f="label" placeholder="Tên hạng mục kiểm tra" value="${safe(r.label)}">
    <select data-f="kind">${Object.entries(KIND_NAME).map(([k,v])=>`<option value="${k}"${r.kind===k?" selected":""}>${v}</option>`).join("")}</select>
    <input data-f="unit" placeholder="Đơn vị" value="${safe(r.unit)}"${n?"":" disabled"}>
    <input data-f="min" type="number" step="any" placeholder="Tối thiểu" value="${safe(r.min)}"${n?"":" disabled"}>
    <input data-f="max" type="number" step="any" placeholder="Tối đa" value="${safe(r.max)}"${n?"":" disabled"}>
    <button type="button" class="cfg-del" data-del="${i}" aria-label="Xóa dòng" title="Xóa dòng">✕</button></div>`;}).join("");
}
function bindConfig(){
  $("cfgRows").addEventListener("input",e=>{const row=e.target.closest(".cfg-row");if(!row||!e.target.dataset.f)return;cfgRows[+row.dataset.i][e.target.dataset.f]=e.target.value;});
  $("cfgRows").addEventListener("change",e=>{if(e.target.dataset.f==="kind"){renderCfg();}});
  $("cfgRows").addEventListener("click",e=>{const b=e.target.closest("[data-del]");if(!b)return;cfgRows.splice(+b.dataset.del,1);renderCfg();});
  $("cfgAdd").onclick=()=>{cfgRows.push({label:"",kind:"check",unit:"",min:"",max:""});renderCfg();$("cfgRows").lastElementChild.querySelector("input").focus();};
  $("cfgTemplate").onclick=()=>{
    const t=TEMPLATES[cfgDevice.category]||TEMPLATES["Thiết bị khác"],has=cfgRows.some(r=>r.label.trim());
    if(has&&!confirm("Thay các dòng hiện tại bằng mẫu theo danh mục?"))return;
    cfgRows=t.map(([label,kind,unit])=>({label,kind,unit:unit||"",min:"",max:""}));renderCfg();};
  $("cfgCancel").onclick=()=>$("cfgDialog").close();
  $("cfgForm").onsubmit=async e=>{e.preventDefault();
    const items=cfgRows.filter(r=>r.label.trim()).map(r=>({label:r.label.trim(),kind:r.kind,unit:r.kind==="number"?r.unit.trim():"",min:r.kind==="number"?String(r.min):"",max:r.kind==="number"?String(r.max):""}));
    for(const it of items){if(it.min!==""&&it.max!==""&&Number(it.min)>Number(it.max))return alert(`“${it.label}”: ngưỡng tối thiểu lớn hơn tối đa.`);}
    const b=$("cfgSave");b.disabled=true;b.textContent="Đang lưu...";
    const {error}=await client.rpc("save_checklist",{_device:cfgDevice.id,_items:items});
    b.disabled=false;b.textContent="Lưu checklist";
    if(error)return alert(error.message);
    $("cfgDialog").close();loadChecklist(cfgDevice);};
  $("checkForm").onsubmit=e=>{e.preventDefault();saveCheck();};
  $("ckCancel").onclick=()=>$("checkDialog").close();
  $("lvClose").onclick=()=>$("logViewDialog").close();$("lvDelete").onclick=deleteLog;
}

/* ---------- Báo cáo Excel theo tháng (Master) ---------- */
async function fetchAll(make){const out=[];for(let a=0;;a+=1000){const {data,error}=await make(a,a+999);if(error)throw error;out.push(...(data||[]));if(!data||data.length<1000)break;}return out;}
const XL_HEAD=row=>row.eachCell(c=>{c.font={bold:true,color:{argb:"FFFFFFFF"}};c.fill={type:"pattern",pattern:"solid",fgColor:{argb:"FF142B45"}};c.alignment={vertical:"middle",horizontal:"center",wrapText:true};});
const XL_BOX=ws=>ws.eachRow(r=>r.eachCell(c=>{c.border={top:{style:"thin",color:{argb:"FFD5DEE8"}},left:{style:"thin",color:{argb:"FFD5DEE8"}},bottom:{style:"thin",color:{argb:"FFD5DEE8"}},right:{style:"thin",color:{argb:"FFD5DEE8"}}};}));
const XL_FILL=argb=>({type:"pattern",pattern:"solid",fgColor:{argb}});
async function exportMonth(ym){
  if(!window.ExcelJS)throw new Error("Chưa tải được thư viện Excel. Kiểm tra kết nối mạng rồi thử lại.");
  const [y,m]=ym.split("-").map(Number),days=new Date(y,m,0).getDate(),start=`${ym}-01`,end=`${ym}-${String(days).padStart(2,"0")}`;
  const today=vnToday(),cur=today.slice(0,7),elapsed=ym<cur?days:ym===cur?Number(today.slice(8)):0;
  const logs=await fetchAll((a,b)=>client.from("checklist_logs").select("*").gte("log_date",start).lte("log_date",end).order("log_date").order("slot").order("id").range(a,b));
  const itemRows=await fetchAll((a,b)=>client.from("checklist_items").select("device_id").order("id").range(a,b));
  const dev=new Map(devices.map(d=>[d.id,d])),withItems=new Set(itemRows.map(r=>r.device_id));
  const byDev=new Map();logs.forEach(l=>{if(!byDev.has(l.device_id))byDev.set(l.device_id,[]);byDev.get(l.device_id).push(l);});
  const catOrder=c=>{const i=CATEGORIES.indexOf(c);return i<0?99:i;};
  const list=[...new Set([...withItems,...byDev.keys()])].map(id=>dev.get(id)).filter(Boolean).sort((a,b)=>catOrder(a.category)-catOrder(b.category)||String(a.code).localeCompare(String(b.code),"vi",{numeric:true}));
  const wb=new ExcelJS.Workbook();wb.creator="Quản lý thiết bị nhà ga";wb.created=new Date();

  // 1) Tổng hợp
  const ws1=wb.addWorksheet("Tổng hợp",{views:[{state:"frozen",ySplit:1}]});
  ws1.columns=[{header:"Ngày",key:"d",width:12},{header:"Lần",key:"s",width:8},{header:"Giờ",key:"t",width:8},{header:"Danh mục",key:"c",width:16},{header:"Mã thiết bị",key:"code",width:14},{header:"Tên thiết bị",key:"n",width:32},{header:"Người thực hiện",key:"p",width:22},{header:"Kết quả",key:"r",width:12},{header:"Số mục không đạt",key:"f",width:12},{header:"Ghi chú",key:"note",width:40}];
  XL_HEAD(ws1.getRow(1));
  const sorted=[...logs].sort((a,b)=>a.log_date.localeCompare(b.log_date)||catOrder(dev.get(a.device_id)?.category)-catOrder(dev.get(b.device_id)?.category)||String(dev.get(a.device_id)?.code).localeCompare(String(dev.get(b.device_id)?.code),"vi",{numeric:true})||a.slot-b.slot);
  sorted.forEach(l=>{const d=dev.get(l.device_id)||{};const r=ws1.addRow({d:fmtDate(l.log_date),s:SLOT_NAME[l.slot],t:fmtTime(l.performed_at),c:d.category||"",code:d.code||"",n:d.name||"",p:l.performer_name,r:l.overall,f:(l.items||[]).filter(x=>x.ok===false).length,note:l.note});
    if(l.overall!=="Đạt"){r.getCell("r").fill=XL_FILL("FFFDE6E7");r.getCell("r").font={bold:true,color:{argb:"FFB4232B"}};}});
  ws1.autoFilter={from:"A1",to:"J1"};XL_BOX(ws1);ws1.getRow(1).height=30;

  // 2) Hoàn thành theo ngày
  const ws2=wb.addWorksheet("Hoàn thành",{views:[{state:"frozen",xSplit:3,ySplit:1}]});
  ws2.columns=[{header:"Mã thiết bị",width:14},{header:"Tên thiết bị",width:30},{header:"Danh mục",width:14},...Array.from({length:days},(_,i)=>({header:String(i+1),width:4.5})),{header:"Tổng phiếu",width:11},{header:"Cần thực hiện",width:13},{header:"Tỷ lệ",width:9}];
  XL_HEAD(ws2.getRow(1));ws2.getRow(1).height=30;
  list.forEach(d=>{
    const cnt=Array(days+1).fill(0);(byDev.get(d.id)||[]).forEach(l=>{cnt[Number(l.log_date.slice(8))]++;});
    const total=cnt.reduce((a,b)=>a+b,0),need=withItems.has(d.id)?elapsed*2:0;
    const r=ws2.addRow([d.code,d.name,d.category,...Array.from({length:days},(_,i)=>i+1<=elapsed?cnt[i+1]:null),total,need,need?total/need:null]);
    for(let i=1;i<=days;i++){const c=r.getCell(3+i);if(c.value===null)continue;c.alignment={horizontal:"center"};c.fill=XL_FILL(c.value>=2?"FFD9F2E3":c.value===1?"FFFFF2CC":"FFFDE6E7");}
    r.getCell(days+6).numFmt="0%";
  });
  XL_BOX(ws2);

  // 3) Mỗi thiết bị một sheet
  const used=new Set(["tổng hợp","hoàn thành"]);
  list.filter(d=>byDev.has(d.id)).forEach(d=>{
    let name=String(d.code).replace(/[\\/*?:\[\]]/g,"-").slice(0,28)||"TB",n=name,k=2;while(used.has(n.toLowerCase()))n=name.slice(0,26)+"~"+k++;used.add(n.toLowerCase());
    const dl=byDev.get(d.id),keys=[],head={};
    dl.forEach(l=>(l.items||[]).forEach(it=>{const key=it.label+"\u0001"+(it.unit||"");if(!(key in head)){head[key]=it.label+(it.unit?` (${it.unit})`:"");keys.push(key);}}));
    const ws=wb.addWorksheet(n,{views:[{state:"frozen",xSplit:3,ySplit:3}]});
    ws.addRow([`${d.code} · ${d.name} — ${d.category}`]).font={bold:true,size:13};
    ws.addRow([`Tháng ${String(m).padStart(2,"0")}/${y}`]);
    ws.addRow(["Ngày","Lần","Người thực hiện","Giờ","Kết quả",...keys.map(k=>head[k]),"Ghi chú"]);XL_HEAD(ws.getRow(3));ws.getRow(3).height=42;
    dl.forEach(l=>{const map={};(l.items||[]).forEach(it=>{map[it.label+"\u0001"+(it.unit||"")]=it;});
      const r=ws.addRow([fmtDate(l.log_date),SLOT_NAME[l.slot],l.performer_name,fmtTime(l.performed_at),l.overall,...keys.map(k=>map[k]?(map[k].kind==="number"?map[k].value:map[k].value):""),l.note]);
      if(l.overall!=="Đạt")r.getCell(5).font={bold:true,color:{argb:"FFB4232B"}};
      keys.forEach((k,i)=>{const c=r.getCell(6+i);c.alignment={horizontal:"center",wrapText:true};if(map[k]&&map[k].ok===false){c.fill=XL_FILL("FFFDE6E7");c.font={bold:true,color:{argb:"FFB4232B"}};}});});
    for(let i=0;i<6+keys.length;i++){ws.getColumn(i+1).width=i===0?12:i===1?8:i===2?22:i===3?8:i===4?11:i<5+keys.length?16:36;}
    ws.eachRow((r,i)=>{if(i>=3)r.eachCell(c=>{c.border={top:{style:"thin",color:{argb:"FFD5DEE8"}},left:{style:"thin",color:{argb:"FFD5DEE8"}},bottom:{style:"thin",color:{argb:"FFD5DEE8"}},right:{style:"thin",color:{argb:"FFD5DEE8"}}};});});
  });

  const buf=await wb.xlsx.writeBuffer();
  const url=URL.createObjectURL(new Blob([buf],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"}));
  const a=document.createElement("a");a.href=url;a.download=`Checklist_${ym}.xlsx`;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),10000);
  return {logs:logs.length,devices:byDev.size};
}
function bindReport(){
  $("reportNav").onclick=()=>{activeCategory=null;if(!$("reportMonth").value)$("reportMonth").value=vnToday().slice(0,7);$("reportMsg").textContent="";show("report","Báo cáo tháng");renderNav();};
  $("reportDownload").onclick=async()=>{
    const ym=$("reportMonth").value;if(!ym)return alert("Hãy chọn tháng.");
    const b=$("reportDownload"),msg=$("reportMsg");b.disabled=true;b.textContent="Đang tạo file...";msg.textContent="";
    try{const r=await exportMonth(ym);msg.textContent=r.logs?`Đã tải Checklist_${ym}.xlsx — ${r.logs} phiếu của ${r.devices} thiết bị.`:`Đã tải Checklist_${ym}.xlsx — tháng này chưa có phiếu nào.`;}
    catch(e){msg.textContent="Lỗi: "+(e.message||e);}
    finally{b.disabled=false;b.textContent="⬇ Tải file Excel (.xlsx)";}
  };
}
bindConfig();bindReport();
