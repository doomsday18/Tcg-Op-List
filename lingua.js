/* Interruttore lingua EN / JP per "Le mie carte One Piece" */
(function(){
const K2="op-cards-v2";
let ROOT=null;
try{const s=localStorage.getItem(K2);if(s){const j=JSON.parse(s);if(j&&j.EN&&j.EN.series)ROOT={lang:j.lang==="JP"?"JP":"EN",EN:j.EN,JP:(j.JP&&j.JP.series)?j.JP:{series:{}}}}}catch(e){}
if(!ROOT)ROOT={lang:"EN",EN:D,JP:{series:{}}};
D=ROOT[ROOT.lang];
const sync=()=>{ROOT[ROOT.lang]=D};
const setAll=o=>{if(o&&o.EN){ROOT.EN=o.EN;ROOT.JP=o.JP||{series:{}};D=ROOT[ROOT.lang]}else{D=o;ROOT[ROOT.lang]=o}};

save=function(){sync();try{localStorage.setItem(K2,JSON.stringify(ROOT))}catch(e){}};
ensure=function(k,name,T){T=T||D;if(!T.series[k])T.series[k]={name:name||"",cards:{}};else if(name)T.series[k].name=name;return T.series[k]};
$("tu").onclick=()=>{const s=$("toast")._s;if(s){setAll(JSON.parse(s));save();render();toast("Azione annullata.")}};

/* UI: interruttore EN / JP */
const st=document.createElement("style");
st.textContent="#lg{max-width:180px;margin:0 0 10px}#lg button{color:var(--tx)}#lg button.on{color:#fff}";
document.head.appendChild(st);
const lg=document.createElement("div");lg.className="seg";lg.id="lg";
lg.innerHTML='<button data-l="EN">EN</button><button data-l="JP">JP</button>';
document.querySelector(".hero .tt").prepend(lg);
lg.onclick=e=>{const b=e.target.closest("button");if(b)setLang(b.dataset.l)};

function setLang(L){
  if(L===ROOT.lang)return;
  sync();
  if(L==="JP"&&!Object.keys(ROOT.JP.series).length){
    const e=ROOT.EN.series;
    Object.keys(e).forEach(k=>{
      const s={name:e[k].name||"",cards:{}};
      Object.keys(e[k].cards).forEach(c=>{if(/^[A-Z]{1,4}\d{2}-\d{3}$/.test(c))s.cards[c]=0});
      if(!Object.keys(s.cards).length)return;
      if(e[k].rar){s.rar={};Object.keys(s.cards).forEach(c=>{if(e[k].rar[c])s.rar[c]=e[k].rar[c]})}
      ROOT.JP.series[k]=s;
    });
  }
  ROOT.lang=L;D=ROOT[L];CS=null;flt="all";RF="all";$("toast").hidden=true;
  save();render();scrollTo(0,0);
}

const R0=render;
render=function(){
  R0();
  lg.querySelectorAll("button").forEach(b=>b.classList.toggle("on",b.dataset.l===ROOT.lang));
  sync();
  const q=L=>{let n=0;Object.values(ROOT[L].series).forEach(s=>Object.values(s.cards).forEach(v=>{if(v>0)n+=v}));return n};
  $("sub").textContent=ROOT.lang+" · "+$("sub").textContent;
  if($("stats").innerHTML)$("stats").innerHTML+="<div><b>"+(q("EN")+q("JP"))+"</b>EN + JP insieme (copie totali)</div>";
};

/* Import Excel con colonna "Lingua" (vuota = EN) */
$("file").onchange=async e=>{
  const f=e.target.files[0];if(!f)return;
  try{
    const wb=XLSX.read(await f.arrayBuffer(),{type:"array"});sync();
    const snap=JSON.stringify(ROOT);let n=0,nr=0;const series=new Set();
    const lgOf=r=>{const x=r.map(c=>String(c).trim().toUpperCase()).find(c=>c==="EN"||c==="JP");return ROOT[x||"EN"]};
    wb.SheetNames.forEach(sn=>{
      XLSX.utils.sheet_to_json(wb.Sheets[sn],{header:1,defval:""}).forEach(r=>{
        const T=lgOf(r);
        if(sn==="Serie"){const k=norm(r[0]);if(/^[A-Z]{1,4}\d{2}$/.test(k)&&r[1])ensure(k,String(r[1]).trim(),T);return}
        const i=r.findIndex(c=>RE.test(norm(c)));if(i<0)return;
        const code=norm(r[i]),m=code.match(RE);let v=r[i+1],rr=rnorm(v);const onlyR=!!rr;
        if(rr)v="";else rr=r.slice(i+2).map(rnorm).find(x=>x)||"";
        let q=1;
        if(v!==""&&v!==undefined){
          const x=Number(String(v).replace(",","."));
          if(!isNaN(x))q=Math.max(0,Math.floor(x));
          else q=/^(no|n|false|f|-|x?no)$/i.test(String(v).trim())?0:1;
        }
        const S=ensure(m[1],"",T);
        if(onlyR){if(!(code in S.cards))S.cards[code]=0}else S.cards[code]=q;
        if(rr){S.rar=S.rar||{};S.rar[code]=rr;nr++}
        series.add(m[1]);n++;
      });
    });
    save();render();
    if(n){view("col");toast("Importate "+n+" carte in "+series.size+" serie."+(nr?" Rarità lette: "+nr+".":""),snap)}
    else toast("Nessun codice carta trovato nel file.");
  }catch(err){toast("Non riesco a leggere il file. Usa .xlsx, .xls o .csv.")}
  e.target.value="";
};

/* Backup Excel con entrambe le lingue */
$("xl").onclick=async()=>{
  if(!DL||typeof XLSX==="undefined")return toast("Il salvataggio del file non è disponibile qui.");
  sync();
  const rows=[["Codice","Quantità","Serie","Rarità","Lingua"]],names=[["Serie","Nome","Lingua"]],D0=D;
  ["EN","JP"].forEach(L=>{
    D=ROOT[L];
    Object.keys(D.series).sort().forEach(k=>{
      names.push([k,D.series[k].name||"",L]);
      Object.keys(D.series[k].cards).sort().forEach(c=>rows.push([c,D.series[k].cards[c],k,rarOf(k,c),L]));
    });
  });
  D=D0;
  if(rows.length<2)return toast("Non ci sono carte da salvare.");
  try{
    const wb=XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(rows),"Carte");
    XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(names),"Serie");
    const buf=XLSX.write(wb,{bookType:"xlsx",type:"array"});
    await DL.save({filename:"carte-one-piece-"+new Date().toISOString().slice(0,10)+".xlsx",data:buf});
    toast("Backup Excel salvato.");
  }catch(err){toast(err&&err.code==="declined"?"Salvataggio annullato.":"Non riesco a creare il file Excel.")}
};

/* Backup testo (entrambe le lingue; i vecchi backup contano come EN) */
$("mk").onclick=()=>{sync();$("bk").value=JSON.stringify(ROOT);$("bk").select();toast("Backup creato: copia il testo.")};
$("rs").onclick=()=>{
  try{
    const d=JSON.parse($("bk").value);sync();const s=JSON.stringify(ROOT);
    if(d&&d.EN&&d.EN.series){ROOT.EN=d.EN;ROOT.JP=(d.JP&&d.JP.series)?d.JP:{series:{}}}
    else if(d&&typeof d.series==="object"){ROOT.EN=d;ROOT.lang="EN"}
    else throw 0;
    D=ROOT[ROOT.lang];save();render();view("col");toast("Collezione ripristinata.",s);
  }catch(e){toast("Backup non valido.")}
};

render();
})();
