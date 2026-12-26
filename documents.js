/* ===== Tài liệu thiết bị: Master tải lên/xóa, User xem & tải xuống ===== */
const DOC_BUCKET="device-docs",DOC_MAX=20*1024*1024;
let docRows=[];
function fmtSize(n){n=Number(n)||0;return n<1024?`${n} B`:n<1048576?`${(n/1024).toFixed(0)} KB`:`${(n/1048576).toFixed(1)} MB`;}
function docExt(name){const m=/\.([A-Za-z0-9]{1,8})$/.exec(name||"");return m?m[1].toLowerCase():"";}
function documentsSectionHTML(){
  return `<div class="docs-section"><div class="photo-head"><h3>Tài liệu thiết bị <span class="count" id="docCount"></span></h3>${isMaster()?'<div><button class="secondary" id="docUploadBtn" type="button">＋ Tải tài liệu lên</button><input id="docInput" type="file" multiple hidden></div>':""}</div>
  <p class="muted">${isMaster()?"Master có thể tải lên hoặc xóa tài liệu (tối đa 20 MB mỗi file). Tài khoản User chỉ xem và tải xuống.":"Bấm “Tải xuống” để lưu tài liệu về máy và xem."}</p>
  <div id="docList"><p class="muted">Đang tải danh sách...</p></div></div>`;
}
async function loadDocuments(d){
  const {data,error}=await client.from("device_documents").select("*").eq("device_id",d.id).order("created_at",{ascending:false});
  if(String(selectedId)!==String(d.id))return;
  const box=$("docList");if(!box)return;
  if(error){box.innerHTML=`<p class="error">${safe(error.message)} (đã chạy documents.sql chưa?)</p>`;return;}
  docRows=data||[];$("docCount").textContent=docRows.length?`(${docRows.length})`:"";
  box.innerHTML=docRows.map(r=>`<div class="doc-row"><span class="doc-ico">${safe((docExt(r.file_name)||"file").slice(0,4).toUpperCase())}</span><div class="doc-info"><b>${safe(r.file_name)}</b><small>${fmtSize(r.size_bytes)} · ${fmtDateTime(r.created_at)} · ${safe(r.uploader_name)}</small></div><div class="doc-actions"><button class="secondary" type="button" data-doc-dl="${r.id}">⬇ Tải xuống</button>${isMaster()?`<button class="cfg-del doc-del" type="button" data-doc-del="${r.id}" aria-label="Xóa tài liệu" title="Xóa tài liệu">🗑</button>`:""}</div></div>`).join("")||"<p class='muted'>Chưa có tài liệu nào.</p>";
  box.querySelectorAll("[data-doc-dl]").forEach(b=>b.onclick=()=>downloadDoc(docRows.find(x=>x.id===b.dataset.docDl),b));
  box.querySelectorAll("[data-doc-del]").forEach(b=>b.onclick=()=>deleteDoc(d,docRows.find(x=>x.id===b.dataset.docDel)));
  if(isMaster()&&$("docUploadBtn")){$("docUploadBtn").onclick=()=>$("docInput").click();$("docInput").onchange=e=>uploadDocs(d,e.target);}
}
async function downloadDoc(r,btn){
  if(!r)return;const old=btn.textContent;btn.disabled=true;btn.textContent="Đang tải...";
  try{
    const {data,error}=await client.storage.from(DOC_BUCKET).createSignedUrl(r.path,120,{download:r.file_name});
    if(error)throw error;
    const a=document.createElement("a");a.href=data.signedUrl;a.download=r.file_name;document.body.appendChild(a);a.click();a.remove();
  }catch(e){alert("Không tải xuống được: "+(e.message||e));}
  finally{setTimeout(()=>{btn.disabled=false;btn.textContent=old;},800);}
}
async function uploadDocs(d,input){
  const files=[...input.files];input.value="";if(!files.length)return;
  const btn=$("docUploadBtn");btn.disabled=true;let ok=0;
  try{
    for(const [i,f] of files.entries()){
      btn.textContent=`Đang tải ${i+1}/${files.length}...`;
      if(f.size>DOC_MAX){alert(`“${f.name}” lớn hơn 20 MB nên không được tải lên.`);continue;}
      const path=`${d.id}/${crypto.randomUUID()}${docExt(f.name)?"."+docExt(f.name):""}`;
      const {error:e1}=await client.storage.from(DOC_BUCKET).upload(path,f,{contentType:f.type||"application/octet-stream"});
      if(e1){alert(`Không tải được “${f.name}”: ${e1.message}`);break;}
      const {error:e2}=await client.from("device_documents").insert({device_id:d.id,file_name:f.name,path,size_bytes:f.size,mime:f.type||"",uploader_name:profile.full_name||currentUser.email});
      if(e2){await client.storage.from(DOC_BUCKET).remove([path]);alert(`Không lưu được “${f.name}”: ${e2.message}`);break;}
      ok++;
    }
  }finally{btn.disabled=false;btn.textContent="＋ Tải tài liệu lên";await loadDocuments(d);}
}
async function deleteDoc(d,r){
  if(!r||!confirm(`Xóa tài liệu “${r.file_name}”? Hành động không thể hoàn tác.`))return;
  const {data,error}=await client.storage.from(DOC_BUCKET).remove([r.path]);
  if(error)return alert("Không xóa được file: "+error.message);
  if(!(data||[]).length)console.warn("Không thấy file trong kho (có thể đã bị xóa trước đó).");
  const {error:e2}=await client.from("device_documents").delete().eq("id",r.id);
  if(e2)return alert(e2.message);
  await loadDocuments(d);
}
