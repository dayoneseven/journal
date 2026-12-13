/* Lecture des plannings Excel (.xlsm) du service : planning hebdo (activités / AST) et planning astreinte agents mobilisables */
(function(g){
const JOURS=['lundi','mardi','mercredi','jeudi','vendredi','samedi','dimanche'];
const norm=s=>String(s??'').normalize('NFD').replace(/[̀-ͯ]/g,'').replace(/[ \s]+/g,' ').trim().toUpperCase();
const clean=s=>String(s??'').replace(/[ ]/g,' ').replace(/\s*\n\s*/g,' · ').replace(/\s+/g,' ').trim();
const p2=n=>String(n).padStart(2,'0');
const ymd=d=>d.getFullYear()+'-'+p2(d.getMonth()+1)+'-'+p2(d.getDate());
function telFmt(v){
  if(typeof v==='number'){const s=String(Math.round(v));if(/^[1-9]\d{8}$/.test(s))v='0'+s;else return null}
  const s=String(v??'').replace(/[^\d]/g,'');
  if(!/^0[1-9]\d{8}$/.test(s))return null;
  if(!/^\s*\+?[\d .\-]+\s*$/.test(String(v)))return null;
  return s.replace(/(\d\d)(?=\d)/g,'$1 ');
}
function isoMonday(week,year){const j4=new Date(year,0,4);const d=(j4.getDay()+6)%7;const m=new Date(year,0,4-d);m.setDate(m.getDate()+(week-1)*7);return m}
function grid(ws){ // tableau 2D de valeurs (cellules fusionnées non recopiées)
  const X=g.XLSX;if(!ws||!ws['!ref'])return[];
  const r=X.utils.decode_range(ws['!ref']);const out=[];
  for(let R=0;R<=r.e.r;R++){const row=[];for(let C=0;C<=Math.min(r.e.c,60);C++){const c=ws[X.utils.encode_cell({r:R,c:C})];row.push(c?c.v:null)}out.push(row)}
  return out;
}
const txt=v=>(v===null||v===undefined||typeof v==='boolean')?'':clean(v);
function matcher(nom){
  const n=norm(nom);if(!n)return()=>false;
  const parts=n.split(' ').filter(Boolean);
  return v=>{if(typeof v!=='string')return false;const t=norm(v);if(!t)return false;const toks=t.split(/[ ,.\-]+/);return parts.every(p=>toks.includes(p))||t===n};
}
function dayIdx(v){const t=norm(v).toLowerCase();return JOURS.indexOf(t)}
function dateOf(v){if(typeof v==='number'&&v>40000&&v<70000)return new Date(1899,11,30+Math.floor(v));return null}

/* ---------- annuaire : toutes les paires « Nom | téléphone » ---------- */
function contacts(wb){
  const out={};
  for(const sn of wb.SheetNames){const G=grid(wb.Sheets[sn]);
    for(const row of G)for(let i=1;i<row.length;i++){const t=telFmt(row[i]);if(!t)continue;const n=row[i-1];
      if(typeof n!=='string')continue;const nm=clean(n);if(nm.length<4||!/[A-Za-zÀ-ÿ]{3}/.test(nm)||/astreinte|responsable|12h|semaine/i.test(nm))continue;
      if(!out[norm(nm)])out[norm(nm)]={nom:nm.replace(/\s+/g,' '),tel:t}}}
  return out;
}

/* ---------- planning hebdomadaire (feuilles par centre : ASTREINTES + ACTIVITES) ---------- */
function hebdo(wb,me,year){
  const res=[];
  for(const sn of wb.SheetNames){
    if(/^(origine|bord|bords|feuil\d*|ast)$/i.test(sn.trim()))continue;
    const G=grid(wb.Sheets[sn]);if(!G.length)continue;
    if(!G.some(r=>r.some(me)))continue;
    let hr=G.findIndex(r=>r.filter(v=>dayIdx(v)>=0).length>=3);if(hr<0)continue;
    let week=null;for(const r of G.slice(0,hr+1)){const i=r.findIndex(v=>/semaine/i.test(String(v??'')));if(i>=0){week=r.slice(i+1).find(v=>typeof v==='number');break}}
    const cols=[];G[hr].forEach((v,c)=>{const d=dayIdx(v);if(d>=0)cols.push({c,d})});
    cols.forEach((o,i)=>{o.w=Math.min(3,(cols[i+1]?cols[i+1].c:o.c+1)-o.c);
      let dt=null;for(let k=1;k<=2&&!dt;k++){dt=dateOf(G[hr+k]?.[o.c])}
      if(dt&&dt.getFullYear()>=year-1)o.date=ymd(dt);else if(week)o.date=ymd(new Date(isoMonday(week,year).getTime()+o.d*864e5))});
    const actRow=G.findIndex((r,i)=>i>hr&&/ACTIVITES/.test(norm(r[0])));
    let sect='',ri={};
    for(let R=hr+1;R<G.length;R++){
      const row=G[R];if(txt(row[0]))sect=txt(row[0]);
      const lab=txt(row[1]);
      if(actRow<0||R<actRow){
        if(/^RI$/i.test(lab)){cols.forEach(o=>{const v=txt(row[o.c]);if(v)ri.cur=v;if(ri.cur)ri[o.date]=ri.cur});continue}
        cols.forEach(o=>{if(me(row[o.c])&&o.date)res.push({qui:txt(row[o.c]),date:o.date,type:'Astreinte — '+lab,infos:[sn+(sect&&!/ASTREINTE|VH/.test(norm(sect))?' · '+sect:'')],ri:ri[o.date]||ri.cur||''})});
      }else if(R>actRow&&me(row[1])){
        cols.forEach(o=>{const a=txt(row[o.c]);if(!a||!o.date)return;const inf=[sn];
          if(o.w>=2&&txt(row[o.c+1]))inf.push('RD : '+txt(row[o.c+1]));if(o.w>=3&&txt(row[o.c+2]))inf.push('Véhicule : '+txt(row[o.c+2]));
          res.push({qui:txt(row[1]),date:o.date,type:a,infos:inf,ri:ri[o.date]||ri.cur||''})});
      }
    }
  }
  return res;
}

/* ---------- planning d'astreinte par équipes (feuilles semaine / week-end avec colonne « Agents ») ---------- */
const ROLE=/ASTREINTE|RESPONSABLE|\d+\s*H\s*-\s*\d+\s*H/;
const roleName=l=>{const n=norm(l);if(/INTERVENTION|\bRI\b/.test(n))return 'RI';if(/^ASTREINTE\b/.test(n))return 'Astreinte';return clean(l).replace(/\s*\(.*?\)\s*/g,' ').trim()};
function mobilisables(wb,me,year){
  const res=[],roles={};
  for(const sn of wb.SheetNames){
    if(/^(mobilisable|bord|bords)$/i.test(sn.trim()))continue;
    const G=grid(wb.Sheets[sn]);const we=/\bwe\b/i.test(sn);
    const heads=[];G.forEach((r,i)=>{if(r.filter(v=>dayIdx(v)>=0).length>=2)heads.push(i)});
    heads.forEach((hr,hi)=>{
      let week=null,lieu='';
      for(let R=hr;R>=(hi?heads[hi-1]+1:0);R--){const r=G[R];const i=r.findIndex(v=>/^\s*semaine\s*$/i.test(String(v??'')));if(i>=0&&week===null)week=r.slice(i+1).find(v=>typeof v==='number')??null;
        r.forEach(v=>{const t=txt(v);if(t&&!lieu&&!/PLANNING|SEMAINE|ATTENTION|RESPONSABLE/.test(norm(t))&&typeof v==='string'&&R<hr&&dayIdx(v)<0&&!/^\d+$/.test(t)&&t.length<40&&r.indexOf(v)<3)lieu=t.replace(/_/g,' ')})}
      if(!week)return;
      const mon=isoMonday(week,year);
      const blocks=[];G[hr].forEach((v,c)=>{const d=dayIdx(v);if(d>=0){let off=d;if(we&&d===0)off=7;blocks.push({c,date:ymd(new Date(mon.getTime()+off*864e5))})}});
      const end=hi+1<heads.length?heads[hi+1]:G.length;
      let sect='',vh='';const titre=txt(G.slice(0,hr).map(r=>r[0]).filter(v=>/PLANNING/i.test(String(v??''))).pop()||'').replace(/PLANNING ASTREINTE\s*-?\s*/i,'')||sn;
      for(let R=hr+1;R<end;R++){
        const row=G[R],a=txt(row[0]),b=txt(row[1]);const lab0=(a||b).replace(/_/g,' ');
        if(R===hr+1){if(a)sect=a.replace(/_/g,' ');continue}
        if(ROLE.test(norm(lab0))||/^12h/i.test(lab0)){const lab=roleName(lab0);
          blocks.forEach(o=>{const n=txt(row[o.c]);if(!n||n==='0')return;const t=telFmt(row[o.c+1]);
            const k=o.date+'|'+titre;(roles[k]=roles[k]||{})[lab]=n+(t?' — '+t:'');
            if(me(row[o.c]))res.push({qui:n,date:o.date,type:lab==='Astreinte'?'Astreinte (agent d\'astreinte)':'Astreinte — '+lab,infos:[titre+(lieu?' · '+lieu:'')],k})});
          continue;
        }
        if(a&&!/^\d+$/.test(a)){sect=a.replace(/_/g,' ');vh=''}
        if(b)vh=b;
        blocks.forEach(o=>{if(!me(row[o.c]))return;
          const pat=[row[o.c+1],row[o.c+2]].some(v=>v===true);
          const inf=[titre+(lieu&&norm(lieu)!==norm(sect)?' · '+lieu:'')];if(sect)inf.push('Secteur : '+sect);if(vh)inf.push('Véhicule : '+vh);if(pat)inf.push('✔ Patrouille');
          res.push({qui:txt(row[o.c]),date:o.date,type:'Mobilisable — salage / neige',infos:inf,k:o.date+'|'+titre,vh})});
      }
    });
  }
  // ajoute les personnes d'astreinte / RI du jour
  res.forEach(e=>{const r=roles[e.k];if(r)Object.entries(r).forEach(([l,v])=>e.infos.push(l+' : '+v))});
  // dédoublonnage (le vendredi est sur la feuille semaine et la feuille WE)
  const seen={};return res.filter(e=>{const key=e.qui+'|'+e.date+'|'+e.type+'|'+(e.vh||'')+'|'+e.k;if(seen[key]){if(e.infos.includes('✔ Patrouille')&&!seen[key].infos.includes('✔ Patrouille'))seen[key].infos.push('✔ Patrouille');return false}seen[key]=e;return true});
}

const NOTNAME=/^(ASTREINTE|AGENTS?|RI|VH|VEHICULES?|PATROUILLE|AILERONS?|LUNDI|MARDI|MERCREDI|JEUDI|VENDREDI|SAMEDI|DIMANCHE|SEMAINE|ACTIVITES|M|X|NON|OUI|REPOS|CONGES?|RTT|FORMATION|MALADIE)$/;
const anyName=v=>{if(typeof v!=='string')return false;const t=norm(v);return t.length>=3&&/^[A-Z][A-Z'\- ]+$/.test(t)&&!NOTNAME.test(t)&&/[A-Z]{3}/.test(t)};
const isRole=l=>/^[^:]{1,40} : /.test(l)&&!/^(RD|Véhicule|Secteur) : /.test(l);
g.JDB_import=function(wb,fileName,nom){
  const me=matcher(nom);
  const y=(String(fileName).match(/20\d\d/)||[])[0];const now=new Date();
  const year=y?+y:now.getFullYear();
  const names=wb.SheetNames.map(s=>norm(s));
  const kind=names.some(n=>/MOBILISABLE/.test(n))||wb.SheetNames.some(sn=>grid(wb.Sheets[sn]).some(r=>r.some(v=>/^AGENTS$/.test(norm(v)))))?'mob':'hebdo';
  const ann=contacts(wb);
  let list=kind==='mob'?mobilisables(wb,me,year):hebdo(wb,me,year);
  list=list.map(e=>{const inf=e.infos.slice();if(e.ri)inf.push('RI : '+e.ri);
    return{date:e.date,type:e.type,hd:'',hf:'',note:'',infos:inf,src:kind}});
  // regroupe les doublons (même jour, même mission, sur plusieurs feuilles)
  const s={};list=list.filter(e=>{const k=e.date+'|'+e.type+'|'+e.infos.slice(1).join();if(s[k]){if(!s[k].infos[0].includes(e.infos[0]))s[k].infos[0]+=' + '+e.infos[0];return false}s[k]=e;return true});
  list.sort((a,b)=>a.date.localeCompare(b.date));
  // toute l'équipe
  const all=kind==='mob'?mobilisables(wb,anyName,year):hebdo(wb,anyName,year);
  const jours={};const team=[];const seen={};
  all.forEach(e=>{const d=(jours[e.date]=jours[e.date]||[]);
    e.infos.filter(isRole).forEach(l=>{if(!d.includes(l))d.push(l)});
    if(e.ri&&!d.includes('RI : '+e.ri))d.push('RI : '+e.ri);
    const qui=clean(e.qui).replace(/\s+/g,' ');const k=qui+'|'+e.date+'|'+e.type+'|'+e.infos.filter(l=>!isRole(l)).slice(1).join();
    if(!qui||seen[k])return;seen[k]=1;team.push({date:e.date,qui,type:e.type,infos:e.infos.filter(l=>!isRole(l)),src:kind})});
  team.sort((a,b)=>a.date.localeCompare(b.date)||a.type.localeCompare(b.type)||a.qui.localeCompare(b.qui));
  return{kind,entries:list,contacts:ann,team,jours};
};
})(typeof window!=='undefined'?window:globalThis);
