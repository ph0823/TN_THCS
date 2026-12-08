/**
 * K6CK1TH - Teacher Workspace V7.
 * Create a SEPARATE Apps Script project. Do not replace the shared quiz backend.
 * Script properties: TEACHER_EMAILS = comma-separated authorised Google emails.
 * Deploy web app: execute as user accessing the web app, restrict access to owner
 * (Only myself) or authorised organisation accounts. Never allow anonymous access.
 * Each authorised account needs access to the spreadsheet.
 */
const BOOK_ID = "1J8uSI4a2Sda-byMn-SPw4447IFt2HNCq3MXWaPJtwj8";
const RESULT_TAB = "K6CK1TH";
const CLASSES = Array.from({length:9},(_,i)=>"6A"+(i+8));
function requireTeacher_(){
  const allowed=(PropertiesService.getScriptProperties().getProperty("TEACHER_EMAILS")||"").split(",").map(x=>x.trim().toLowerCase()).filter(Boolean);
  const email=String(Session.getActiveUser().getEmail()||"").trim().toLowerCase();
  if(!email||!allowed.includes(email))throw new Error("Tài khoản chưa được cấp quyền giáo viên.");
  return email;
}
function doGet(){
  try{requireTeacher_();return HtmlService.createHtmlOutput(PAGE_).setTitle("K6CK1TH – Giáo viên");}
  catch(e){return HtmlService.createHtmlOutput("<h2>Không có quyền truy cập</h2><p>Đăng nhập bằng tài khoản Google được cấp quyền.</p>");}
}
function getTeacherScores(cls,mode,size){
  requireTeacher_();
  cls=String(cls||"").toUpperCase();
  if(!CLASSES.includes(cls)||!["all","standard","basic"].includes(mode))throw new Error("Bộ lọc không hợp lệ.");
  let rosterSize=null;
  if(size!==""&&size!==null&&size!==undefined){
    rosterSize=Number(size);
    if(!Number.isInteger(rosterSize)||rosterSize<1||rosterSize>50)throw new Error("Sĩ số phải từ 1 đến 50.");
  }
  const sh=SpreadsheetApp.openById(BOOK_ID).getSheetByName(RESULT_TAB);
  if(!sh)throw new Error("Không tìm thấy K6CK1TH.");
  const data=sh.getLastRow()>0?sh.getRange(1,1,sh.getLastRow(),14).getValues():[];
  const result=summarize_(data,cls,mode,rosterSize);
  result.updatedAt=Utilities.formatDate(new Date(),"Asia/Ho_Chi_Minh","dd/MM/yyyy HH:mm:ss");
  return result;
}
function summarize_(data,cls,mode,size){
  const header=["ReceivedAt","RequestId","Topic","Class","STT","Name","Score10","CorrectCount","TotalQuestions","Mode","BankVersion","QuestionIds","DetailsJSON","ClientTimestamp"];
  if(!data.length||header.some((v,i)=>String(data[0][i])!==v))throw new Error("Cấu trúc bảng điểm không đúng.");
  const by={},seen=new Set();
  data.slice(1).forEach((r,i)=>{
    const id=String(r[1]||"").trim(),stt=Number(r[4]),name=String(r[5]||"").trim(),score=Number(r[6]),m=String(r[9]||"").trim().toLowerCase();
    if(!id||seen.has(id)||String(r[3]).trim().toUpperCase()!==cls||!Number.isInteger(stt)||stt<1||stt>50||!name||r[6]===""||r[6]===null||!Number.isFinite(score)||score<0||score>10)return;
    if(mode==="standard"&&!["chuẩn","standard"].includes(m))return;
    if(mode==="basic"&&!["cơ bản","basic"].includes(m))return;
    seen.add(id);
    const received=r[0] instanceof Date?r[0].getTime():Date.parse(r[0]);
    const ts=Number.isFinite(received)?received:0;
    const a=by[stt]||(by[stt]={stt,name,best:score,latest:score,attempts:0,pass:0,time:-1,row:-1,names:[]});
    a.attempts++;a.best=Math.max(a.best,score);if(score>=7)a.pass++;
    if(!a.names.some(n=>n.normalize("NFC").toLowerCase()===name.normalize("NFC").toLowerCase()))a.names.push(name);
    if(ts>a.time||(ts===a.time&&i>a.row)){a.time=ts;a.row=i;a.latest=score;a.name=name;}
  });
  const rows=Object.keys(by).map(k=>by[k]).sort((a,b)=>a.stt-b.stt).map(a=>({stt:a.stt,name:a.name,best:a.best,latest:a.latest,attempts:a.attempts,pass:a.pass,conflict:a.names.length>1,latestAt:a.time>0?new Date(a.time).toISOString():""}));
  const missing=size===null?null:Array.from({length:size},(_,i)=>i+1).filter(n=>!by[n]);
  return {rows,missing,done:rows.length,passed:rows.filter(a=>a.best>=7).length,attempts:rows.reduce((n,a)=>n+a.attempts,0),outOfRoster:size===null?[]:rows.filter(a=>a.stt>size).map(a=>a.stt)};
}
const PAGE_ = '<!doctype html><html lang="vi"><head><base target="_top"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><style>*{box-sizing:border-box}body{font:16px Arial,sans-serif;margin:0;background:#eef4f9;color:#172c42}header{padding:18px;background:#153e63;color:white}header h1{font-size:24px;margin:0}main{max-width:1200px;margin:auto;padding:16px}section{background:white;border:1px solid #d4e0eb;border-radius:12px;padding:16px;margin-bottom:12px}.row{display:flex;flex-wrap:wrap;align-items:end;gap:12px}label{display:block;font-size:14px;font-weight:bold;margin-bottom:4px}select,input,button{font:inherit;padding:10px;border:1px solid #a9bfce;border-radius:7px;background:white}button{background:#176b9d;color:white;cursor:pointer;border:0;font-weight:bold}button:disabled{opacity:.5}input{width:130px}.stats{display:flex;flex-wrap:wrap;gap:10px;margin-top:14px}.stat{flex:1;min-width:130px;background:#edf5fc;border-radius:8px;padding:12px}.stat b{font-size:26px;display:block;margin-top:5px}.scroll{overflow:auto;max-height:65vh}table{border-collapse:collapse;width:100%;min-width:780px}th,td{padding:10px;text-align:left;border-bottom:1px solid #dce7ef}th{position:sticky;top:0;background:#153e63;color:white}tr:nth-child(even){background:#f6f9fc}.good{color:#14734c;font-weight:bold}.warn{color:#a13b15}.small{font-size:14px;color:#536c80}#missing{line-height:1.6}</style></head><body><header><h1>BẢNG ĐIỂM THỰC HÀNH TIN 6</h1></header><main><section><form id="filters" class="row"><div><label for="cls">Lớp</label><select id="cls"></select></div><div><label for="mode">Chế độ</label><select id="mode"><option value="all">Tất cả</option><option value="standard">Chuẩn</option><option value="basic">Cơ bản</option></select></div><div><label for="size">Sĩ số thực tế</label><input id="size" type="number" min="1" max="50" step="1" placeholder="1–50"></div><button id="refresh" type="submit">Cập nhật</button><button id="export" type="button" disabled>Xuất CSV</button></form><p class="small">Chỉ nhập sĩ số khi STT liên tục từ 1 đến sĩ số.</p><div id="stats" class="stats"></div><p id="status" class="small" role="status"></p><div id="missing"></div></section><section class="scroll"><table><thead><tr><th>STT</th><th>Họ tên</th><th>Cao nhất</th><th>Gần nhất</th><th>Lượt làm</th><th>Lượt ≥ 7</th><th>Ghi chú</th></tr></thead><tbody id="rows"></tbody></table></section></main><script>"use strict";var $=function(id){return document.getElementById(id)},snapshot=null,busy=false,seq=0;for(var c=8;c<=16;c++)$("cls").add(new Option("6A"+c,"6A"+c));function el(tag,text,cls){var e=document.createElement(tag);e.textContent=text;if(cls)e.className=cls;return e}function clear(){snapshot=null;$("export").disabled=true;$("rows").textContent="";$("stats").textContent="";$("missing").textContent=""}function render(r){snapshot=r;$("export").disabled=false;$("status").textContent="Cập nhật: "+r.updatedAt;var stats=[["Đã làm",r.done],["Chưa làm",r.missing===null?"—":r.missing.length],["Đạt từ 7",r.passed],["Lượt nộp",r.attempts]];stats.forEach(function(a){var d=el("div",a[0],"stat");d.appendChild(el("b",a[1]));$("stats").appendChild(d)});$("missing").textContent=r.missing===null?"Nhập sĩ số để xác định STT chưa làm.":"STT chưa làm: "+(r.missing.length?r.missing.join(", "):"Không có");if(r.outOfRoster.length)$("missing").appendChild(el("p","STT ngoài sĩ số: "+r.outOfRoster.join(", "),"warn"));r.rows.forEach(function(a){var tr=document.createElement("tr");[a.stt,a.name,a.best.toFixed(2),a.latest.toFixed(2),a.attempts,a.pass,a.conflict?"Kiểm tra tên":""].forEach(function(v,i){tr.appendChild(el("td",v,i===2&&a.best>=7?"good":i===6&&a.conflict?"warn":""))});$("rows").appendChild(tr)});if(!r.rows.length){var tr=document.createElement("tr"),td=el("td","Chưa có bài nộp.");td.colSpan=7;tr.appendChild(td);$("rows").appendChild(tr)}}function refresh(){if(busy)return;clear();busy=true;var token=++seq,cls=$("cls").value,mode=$("mode").value,size=$("size").value;$("refresh").disabled=true;$("status").textContent="Đang tải điểm…";google.script.run.withSuccessHandler(function(r){if(token!==seq)return;busy=false;$("refresh").disabled=false;if(cls!==$("cls").value||mode!==$("mode").value||size!==$("size").value){refresh();return}render(r)}).withFailureHandler(function(){if(token!==seq)return;busy=false;$("refresh").disabled=false;clear();$("status").textContent="Không đọc được bảng điểm. Kiểm tra tài khoản và quyền truy cập."}).getTeacherScores(cls,mode,size)}$("filters").onsubmit=function(e){e.preventDefault();refresh()};["cls","mode","size"].forEach(function(id){$(id).onchange=function(){clear();refresh()}});function csv(v){var t=String(v==null?"":v);if(/^[=+@\\-\\t\\r]/.test(t))t="\\u0027"+t;return "\\u0022"+t.replace(/\\u0022/g,"\\u0022\\u0022")+"\\u0022"}$("export").onclick=function(){if(!snapshot)return;var rows=[["STT","Họ tên","Cao nhất","Gần nhất","Lượt làm","Lượt đạt 7","Ghi chú"]].concat(snapshot.rows.map(function(a){return [a.stt,a.name,a.best,a.latest,a.attempts,a.pass,a.conflict?"Kiểm tra tên":""]}));if(snapshot.missing)rows=rows.concat(snapshot.missing.map(function(n){return [n,"","","","","","Chưa làm"]}));var u=URL.createObjectURL(new Blob(["\\ufeff"+rows.map(function(a){return a.map(csv).join(",")}).join("\\r\\n")],{type:"text/csv;charset=utf-8"})),a=document.createElement("a");a.href=u;a.download="K6CK1TH_"+$("cls").value+".csv";document.body.appendChild(a);a.click();a.remove();setTimeout(function(){URL.revokeObjectURL(u)},1000)};refresh();setInterval(function(){if(!document.hidden&&!busy)refresh()},45000);</script></body></html>';
