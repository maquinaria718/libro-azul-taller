/* Libro Azul Taller · lógica compartida (datos, filtros, GitHub, escala 4K) */
"use strict";
const LA = (() => {
  const $ = id => document.getElementById(id);
  const ORDEN = [11,12,1,2,3,4,5,6,7,8,9,10];
  const MESES = {1:"Ene",2:"Feb",3:"Mar",4:"Abr",5:"May",6:"Jun",7:"Jul",8:"Ago",9:"Sep",10:"Oct",11:"Nov",12:"Dic"};
  // Nombres tal como están en la hoja Base / Libro Azul
  const DIM = {per:"Período",coord:"Coordinador/Jefe",clas:"Clasificacion Costo",rub:"Rubro Libro Azul",cat:"Categoria",obj:"Objeto",act:"Actividad S4",ceco:"Centro de coste",cta:"Clase de coste",den:"Denom.clase de coste",mat:"Material",dmat:"Descripción material"};
  // Columnas de montos -> encabezado del Libro Azul
  const MED = [["Val/Mon.so.CO","Real"],["Flexible $","Flexible"],["R - F","R - F"],["Plan Original USD","Original"],["R - O","R - O"]];
  const store = {get(k,d=""){try{return localStorage.getItem("la_"+k)??d}catch(e){return d}},set(k,v){try{localStorage.setItem("la_"+k,v)}catch(e){}}};
  const esc = s => String(s??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
  const money = n => (n<0?"-":"")+"$"+Math.round(Math.abs(n)).toLocaleString("en-US");
  const cls = n => n>0.5?"pos":(n<-0.5?"neg":"");
  const parseCsv = t => Papa.parse(String(t||"").replace(/^﻿/,""),{header:true,skipEmptyLines:true}).data;
  function toast(m,ms=2800){const t=$("toast");if(!t)return;t.textContent=m;t.classList.add("on");clearTimeout(t._h);t._h=setTimeout(()=>t.classList.remove("on"),ms)}

  /* ---------- escala automática (diseñado a 1920 px; 4K = 2x) ---------- */
  function escalar(){document.documentElement.style.zoom=Math.min(2.2,Math.max(1,window.innerWidth/1920))}
  window.addEventListener("resize",escalar);escalar();

  /* ---------- datos ---------- */
  let BASE=[], MEDIDAS=[], META={}, FILTROS={};
  let VER="";
  /* con cache=true usa la copia del navegador mientras no cambie meta.json (abre rápido al cambiar de hoja) */
  async function txt(url,cache){const u=cache&&VER?url+(url.includes("?")?"&":"?")+"v="+encodeURIComponent(VER):url+(url.includes("?")?"&":"?")+"t="+Date.now();const r=await fetch(u,cache&&VER?{}:{cache:"no-store"});if(!r.ok)throw new Error(url+" ("+r.status+")");return r.text()}
  async function cargar(){
    const m=await txt("data/meta.json").catch(()=>"{}");try{VER=JSON.parse(m).actualizado||""}catch(e){VER=""}
    const [b,f]=await Promise.all([txt("data/base.csv",true),txt("data/filtros_fijos.json",true).catch(()=>txt("data/filtros.json")).catch(()=>"{}")]);
    META=JSON.parse(m||"{}");FILTROS=JSON.parse(f||"{}");
    const rows=parseCsv(b);const hdr=rows.length?Object.keys(rows[0]):[];
    // medidas: las del Libro Azul + todas las "Real xx-yy USD" (las nuevas entran solas)
    const hist=hdr.filter(h=>/^Real \d\d-\d\d USD$/.test(h)).sort().reverse().map(h=>[h,"R "+h.slice(5,10)]);
    MEDIDAS=[...MED.filter(([c])=>hdr.includes(c)),...hist];
    BASE=rows.map(r=>{const o={};for(const [k,c] of Object.entries(DIM))o[k]=String(r[c]??"").trim();o.per=o.per===""?"":String(parseInt(o.per,10));o.v=MEDIDAS.map(([c])=>+r[c]||0);return o});
    pintarMeta();
    return {BASE,MEDIDAS,META,FILTROS};
  }
  function pintarMeta(){
    const u=$("upd");if(u)u.innerHTML=META.actualizado?`<b>${new Date(META.actualizado).toLocaleString("es-GT",{dateStyle:"medium",timeStyle:"short"})}</b>`:"";
    const c=$("corte");if(c)c.innerHTML=META.corte?esc(META.corte).replace(/(\d\d\/\d\d\/\d\d(\d\d)?)/g,"<b>$1</b>"):"";
    const d=$("demo");if(d){d.classList.toggle("on",!!META.ejemplo);d.textContent="Datos de ejemplo"}
  }
  // revisa cada 2 minutos si hay datos nuevos y recarga solo
  function vigilar(onNuevo){setInterval(async()=>{try{const m=JSON.parse(await txt("data/meta.json"));if(m.actualizado&&m.actualizado!==META.actualizado){await cargar();onNuevo&&onNuevo();toast("Datos actualizados")}}catch(e){}},120000)}

  /* ---------- filtros multi-selección (como el Libro Azul) ---------- */
  const ordenar=(k,vals)=>k==="per"?vals.sort((a,b)=>ORDEN.indexOf(+a)-ORDEN.indexOf(+b)):vals.sort((a,b)=>a.localeCompare(b,"es",{numeric:true}));
  const etiqueta=(k,v)=>k==="per"?(MESES[v]?`${v} · ${MESES[v]}`:v):(v===""?"(en blanco)":v);
  function crearFiltros(cont,claves,onChange,{defaults=null}={}){
    const st={};const box=$(cont);box.innerHTML="";
    claves.forEach(k=>{
      const vals=ordenar(k,[...new Set(BASE.map(r=>r[k]))]);
      st[k]={vals,sel:new Set(vals)};
      const d=document.createElement("div");d.className="flt";d.innerHTML=`<label>${esc(DIM[k])}</label><button type="button"><span></span></button><div class="pop"><input type="search" placeholder="Buscar…"><div class="tools"><a data-a="all">Seleccionar todo</a><a data-a="none">Ninguno</a></div><div class="list"></div><div class="ok"><button class="btn g sm" data-a="cancel">Cancelar</button><button class="btn o sm" data-a="ok">Aceptar</button></div></div>`;
      box.appendChild(d);st[k].el=d;
      const pop=d.querySelector(".pop"),list=d.querySelector(".list"),q=d.querySelector("input");
      const disp=()=>{const ok=new Set();for(const r of BASE){if(claves.every(j=>j===k||st[j].sel.has(r[j])))ok.add(r[k])}return st[k].vals.filter(v=>ok.has(v))};
      const pintarLista=()=>{const f=q.value.toLowerCase();st[k].disp=disp();list.innerHTML=st[k].disp.filter(v=>etiqueta(k,v).toLowerCase().includes(f)).map(v=>`<label><input type="checkbox" value="${esc(v)}" ${st[k].tmp.has(v)?"checked":""}>${esc(etiqueta(k,v))}</label>`).join("")};
      d.querySelector("button").onclick=e=>{e.stopPropagation();const abierto=pop.classList.contains("on");document.querySelectorAll(".pop.on").forEach(p=>p.classList.remove("on"));if(!abierto){st[k].tmp=new Set(st[k].sel);q.value="";pintarLista();pop.classList.add("on");q.focus()}};
      pop.onclick=e=>e.stopPropagation();
      q.oninput=pintarLista;
      q.onkeydown=e=>{if(e.key==="Enter"){e.preventDefault();pop.querySelector('[data-a="ok"]').click()}else if(e.key==="Escape"){pop.querySelector('[data-a="cancel"]').click()}};
      pop.onkeydown=e=>{if(e.key==="Enter"&&e.target!==q){e.preventDefault();pop.querySelector('[data-a="ok"]').click()}};
      list.onchange=e=>{const v=e.target.value;e.target.checked?st[k].tmp.add(v):st[k].tmp.delete(v)};
      pop.querySelector(".tools").onclick=e=>{const a=e.target.dataset.a;if(!a)return;const f=q.value.toLowerCase();(st[k].disp||st[k].vals).filter(v=>etiqueta(k,v).toLowerCase().includes(f)).forEach(v=>a==="all"?st[k].tmp.add(v):st[k].tmp.delete(v));pintarLista()};
      pop.querySelector(".ok").onclick=e=>{const a=e.target.dataset.a;if(!a)return;if(a==="ok"){if(!st[k].tmp.size)return toast("Selecciona al menos un elemento");const dv=st[k].disp||st[k].vals;if(!dv.every(v=>st[k].tmp.has(v))){const t=new Set(dv.filter(v=>st[k].tmp.has(v)));if(t.size)st[k].tmp=t}st[k].sel=st[k].tmp}pop.classList.remove("on");pintar(k);onChange()};
    });
    document.addEventListener("click",()=>document.querySelectorAll(".pop.on").forEach(p=>p.classList.remove("on")));
    function pintar(k){const s=st[k],n=s.sel.size;s.el.querySelector("button span").textContent=n===s.vals.length?"(Todos)":(n===1?etiqueta(k,[...s.sel][0]):"(Varios elementos)");s.el.classList.toggle("act",n!==s.vals.length)}
    const api={
      st,
      pasa:r=>claves.every(k=>st[k].sel.has(r[k])),
      todos:k=>st[k].sel.size===st[k].vals.length,vals:k=>st[k].vals.slice(),
      sel:k=>[...st[k].sel],
      aplicar(def){claves.forEach(k=>{const lista=def&&def[DIM[k]];st[k].sel=lista?new Set(st[k].vals.filter(v=>lista.includes(v))):new Set(st[k].vals);if(!st[k].sel.size)st[k].sel=new Set(st[k].vals);pintar(k)})},
      limpiar(){api.aplicar(null)}
    };
    api.aplicar(defaults);
    return api;
  }

  /* ---------- agregación ---------- */
  // periodos que ya tienen Real (acumulado al corte, como el Libro Azul)
  function perConReal(){const i=idx("Val/Mon.so.CO"),m=new Map();for(const r of BASE){if(r.per!=="")m.set(r.per,(m.get(r.per)||0)+Math.abs(r.v[i]||0))}return [...m].filter(([p,v])=>v>0.5).map(([p])=>p)}
  function agrupar(rows,keyFn){const m=new Map();for(const r of rows){const k=keyFn(r);let g=m.get(k);if(!g){g={k,ref:r,v:new Array(MEDIDAS.length).fill(0)};m.set(k,g)}for(let i=0;i<r.v.length;i++)g.v[i]+=r.v[i]}return [...m.values()]}
  const idx=col=>MEDIDAS.findIndex(([c])=>c===col);

  /* ---------- GitHub (solo para guardar comentarios) ---------- */
  function repo(){const h=location.hostname;if(h.endsWith(".github.io")){const o=h.split(".")[0];const r=location.pathname.split("/").filter(Boolean)[0]||o+".github.io";return {o,r}}const v=store.get("repo");if(v.includes("/")){const [o,r]=v.split("/");return {o,r}}return null}
  const b64e=s=>{const b=new TextEncoder().encode(s);let x="";for(let i=0;i<b.length;i+=0x8000)x+=String.fromCharCode.apply(null,b.subarray(i,i+0x8000));return btoa(x)};
  const b64d=s=>{const bin=atob(s.replace(/\n/g,""));const u=new Uint8Array(bin.length);for(let i=0;i<bin.length;i++)u[i]=bin.charCodeAt(i);return new TextDecoder().decode(u)};
  async function gh(path,opt={}){const R=repo();if(!R)throw new Error("Falta configurar el repositorio.");const h={"Accept":"application/vnd.github+json"};const tok=store.get("tok");if(tok)h.Authorization="Bearer "+tok;if(opt.body)h["Content-Type"]="application/json";
    const r=await fetch(`https://api.github.com/repos/${R.o}/${R.r}/contents/${path}`+(opt.method?"":"?t="+Date.now()),{method:opt.method||"GET",headers:h,body:opt.body?JSON.stringify(opt.body):undefined,cache:"no-store"});
    if(r.status===404&&!opt.method)return null;if(!r.ok){let m="";try{m=(await r.json()).message}catch(e){}throw Object.assign(new Error("GitHub "+r.status+": "+m),{status:r.status})}return r.json()}
  async function ghLeer(path){const j=await gh(path);if(!j)return {sha:null,text:""};if(j.content)return {sha:j.sha,text:b64d(j.content)};const r=await fetch(j.download_url+"?t="+Date.now());return {sha:j.sha,text:await r.text()}}
  const ghEscribir=(path,text,sha,msg)=>gh(path,{method:"PUT",body:{message:msg,content:b64e(text),sha:sha||undefined,branch:"main"}});

  function hashTxt(t){let h=7;for(let i=0;i<t.length;i++){h=(h*31+t.charCodeAt(i))%1000000007}return h.toString(36).toUpperCase()}
  /* ---- usuarios: el token va cifrado con la contraseña de cada persona (AES-GCM + PBKDF2) ---- */
  const B64=u=>btoa(String.fromCharCode(...new Uint8Array(u))),UB=t=>Uint8Array.from(atob(t),c=>c.charCodeAt(0));
  async function llave(pw,salt){const k=await crypto.subtle.importKey("raw",new TextEncoder().encode(pw),"PBKDF2",false,["deriveKey"]);return crypto.subtle.deriveKey({name:"PBKDF2",salt,iterations:250000,hash:"SHA-256"},k,{name:"AES-GCM",length:256},false,["encrypt","decrypt"])}
  async function cifrar(tok,pw){const salt=crypto.getRandomValues(new Uint8Array(16)),iv=crypto.getRandomValues(new Uint8Array(12));const ct=await crypto.subtle.encrypt({name:"AES-GCM",iv},await llave(pw,salt),new TextEncoder().encode(tok));return {salt:B64(salt),iv:B64(iv),ct:B64(ct)}}
  async function descifrar(u,pw){const pt=await crypto.subtle.decrypt({name:"AES-GCM",iv:UB(u.iv)},await llave(pw,UB(u.salt)),UB(u.ct));return new TextDecoder().decode(pt)}
  return {cifrar,descifrar,hashTxt,$,ORDEN,MESES,DIM,store,esc,money,cls,parseCsv,toast,cargar,vigilar,crearFiltros,agrupar,perConReal,idx,repo,gh,ghLeer,ghEscribir,txt,
    get BASE(){return BASE},get MEDIDAS(){return MEDIDAS},get META(){return META},get FILTROS(){return FILTROS}};
})();
