const $=id=>document.getElementById(id);
const esc=v=>String(v??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const norm=v=>String(v??"").normalize("NFD").replace(/[\u0300-\u036f]/g,"").trim().toLowerCase();
const sg=n=>(n>=0?"+":"")+n;
const fmt=n=>n.toLocaleString("pt-BR");
const die=n=>1+Math.floor(Math.random()*n);
const kv=(a,b)=>`<div class="kv"><span>${esc(a)}</span><b>${esc(b)}</b></div>`;

/* ---------- explicações ---------- */
const HELP={
 topo:["Barra de cima","Mostra os pontos de vida, a Classe de Armadura (CA) e o deslocamento. Os três mudam sozinhos quando você liga Fúria, Investida ou Botas."],
 furia:["Botão Fúria","Liga a Fúria do bárbaro: aumenta força, vigor e vida, mas baixa a CA. Gasta um uso do dia. Ao desligar, os PV extras somem."],
 investida:["Botão Investida","Correr até o inimigo e atacar. Dá bônus de ataque e penalidade de CA. Vale só para o turno atual."],
 botas:["Botão Botas","Botas da Velocidade: um ataque extra no ataque total e bônus de ataque, CA, Reflexos e deslocamento."],
 atributos:["Atributos","O número grande é o valor. O pequeno é o modificador, calculado assim: (valor - 10) dividido por 2, arredondado para baixo."],
 testes:["Testes de resistência","Fortitude resiste a veneno e doença, Reflexos a explosões e armadilhas, Vontade a efeitos mentais. Role 1d20 e some o número."],
 pericias:["Perícias","Coisas que o personagem sabe fazer, como saltar ou intimidar. Role 1d20 e some o número."],
 turno:["Próximo turno e Novo dia","Próximo turno aplica a cura acelerada, gasta uma rodada da Fúria e das Botas e encerra a investida. Novo dia restaura vida e usos."],
 ataques:["Aba Ataques","Cada arma mostra os ataques, o dano e o crítico. O botão rola o d20 e o dano. Ataque total rola todos, e depois de se mover só vale na investida se o personagem tiver o bote."],
 poderoso:["Ataque Poderoso","Você troca chance de acertar por mais dano, só em armas corpo a corpo. Com Shock Trooper, na investida a penalidade sai da CA em vez do ataque."],
 critico:["Crítico","Se o d20 cair na ameaça (20, por exemplo), o painel rola a confirmação. Se a confirmação acertar a CA do alvo, vale o dano crítico."],
 dano:["Dano e cura","Digite o número e escolha. A redução de dano é descontada automaticamente, a menos que você marque magia ou energia."],
 cura:["Como se cura","Há três formas: a cura acelerada, que é automática a cada turno; itens como poções, que você usa na aba Dano e Cura; e magias de aliados, que você digita em Curar. Um bárbaro não tem habilidade que cure na hora."],
 seudano:["Seu dano","Mostra o menor e o maior dano de cada arma em um acerto normal, e de onde vem cada parte. Muda com Fúria e Ataque Poderoso. O crítico multiplica o resultado."],
 protecoes:["Proteções","CA é o número que o inimigo precisa alcançar. CA de toque vale contra ataques que ignoram armadura. Redução de dano é descontada de cada golpe físico."],
 itens:["Aba Itens","Lista o equipamento. Toque no item para ler a descrição. No fim aparecem o total gasto e a sobra."],
 habilidades:["Habilidades de classe","O que a classe dá conforme sobe de nível. As ativas têm botão para ligar. As passivas funcionam sozinhas: toque para ler."],
 talentos:["Talentos","Escolhas especiais feitas ao subir de nível. Toque para ver o que cada um faz e de onde vem."],
 planilha:["Como preencher a planilha","<ul><li><b>Personagem:</b> nome, atributos, vida, CA e testes, sem Fúria nem Botas.</li><li><b>Combate:</b> quanto Fúria, Botas, Investida e Ataque Poderoso mudam. Use 0 no que não tiver.</li><li><b>Ataques:</b> uma arma por linha. Dado no formato 1d12.</li><li><b>Habilidades:</b> o que a classe dá. Tipo Ativa ou Passiva.</li><li><b>Cura:</b> poções e outras curas. Dado como 3d8.</li><li><b>Perícias, Equipamento e Talentos:</b> uma linha para cada.</li></ul><p>Mude só as células amarelas. Não renomeie abas, colunas nem os nomes em Campo.</p>"]
};
const GROUPS=[["O topo da tela",["topo","furia","investida","botas"]],["Resumo",["atributos","testes","pericias","turno"]],["Ataques",["ataques","poderoso","critico"]],["Dano e Cura",["dano","cura","seudano","protecoes"]],["Itens e habilidades",["itens","habilidades","talentos"]],["Planilha",["planilha"]]];
function openHelp(k){
  $("dlgTitle").textContent=HELP[k][0];
  $("dlgBody").innerHTML=k==="planilha"?HELP[k][1]:`<p>${HELP[k][1]}</p>`;
  $("dlg").showModal();
}
$("helpAll").innerHTML=GROUPS.map(([t,ks])=>`<div><h3>${t}</h3>${ks.map(k=>`<details><summary>${HELP[k][0]}</summary>${k==="planilha"?HELP[k][1]:`<p>${HELP[k][1]}</p>`}</details>`).join("")}</div>`).join("");

/* ---------- leitura do Excel ---------- */
const cell=v=>{
  if(v&&typeof v==="object"){
    if(v.richText)return v.richText.map(t=>t.text).join("");
    if("result" in v)return v.result;
    if("text" in v)return cell(v.text);
    return "";
  }
  return v??"";
};
async function parse(buffer){
  const wb=new ExcelJS.Workbook();
  await wb.xlsx.load(buffer);
  const errors=[];
  const find=name=>wb.worksheets.find(w=>norm(w.name)===norm(name));
  function table(name,cols){
    const ws=find(name);
    if(!ws){errors.push(`Falta a aba "${name}".`);return[]}
    const head={};
    ws.getRow(1).eachCell((c,i)=>head[norm(cell(c.value))]=i);
    const miss=cols.filter(c=>!head[norm(c)]);
    if(miss.length){errors.push(`Aba "${name}": faltam as colunas ${miss.join(", ")}.`);return[]}
    const out=[];
    ws.eachRow((row,n)=>{
      if(n===1||out.length>=200)return;
      const o={_row:n};
      cols.forEach(c=>o[c]=cell(row.getCell(head[norm(c)]).value));
      if(String(o[cols[0]]).trim())out.push(o);
    });
    return out;
  }
  const num=(v,where)=>{
    const n=typeof v==="number"?v:Number(String(v).trim().replace(",","."));
    if(String(v).trim()===""||!Number.isFinite(n)){errors.push(`${where} precisa ser um número.`);return 0}
    return n;
  };
  function fields(name,texts,nums,bools){
    const rows=table(name,["Campo","Valor"]),map={},o={};
    rows.forEach(r=>map[norm(r.Campo)]=r.Valor);
    if(!rows.length)return o;
    [...texts,...nums,...bools].forEach(k=>{if(!(norm(k) in map))errors.push(`Aba "${name}": falta o campo "${k}".`)});
    texts.forEach(k=>o[k]=String(map[norm(k)]??""));
    nums.forEach(k=>{if(norm(k) in map)o[k]=num(map[norm(k)],`${name} › ${k}`)});
    bools.forEach(k=>o[k]=norm(map[norm(k)])==="sim");
    return o;
  }
  const P=fields("Personagem",["Nome","Raça","Classe","Sistema"],["Nível","Força","Destreza","Constituição","Inteligência","Sabedoria","Carisma","Pontos de vida","CA","CA de toque","Deslocamento","Redução de dano","Cura acelerada","Fortitude","Reflexos","Vontade","Riqueza total"],[]);
  const C=fields("Combate",["Fúria observação de Vontade"],["Fúria usos por dia","Fúria rodadas","Fúria PV extras","Fúria Força","Fúria Constituição","Fúria Fortitude","Fúria Vontade","Fúria CA","Botas rodadas","Botas ataque","Botas CA","Botas Reflexos","Botas deslocamento","Investida ataque","Investida CA","Ataque Poderoso máximo","Ataque Poderoso multiplicador","Leap Attack multiplicador"],["Botas ataque extra","Investida penalidade vai para a CA"]);
  const attacks=table("Ataques",["Nome","Tipo","Ataque","Quantidade","Dado","Dano","Fúria ataque","Fúria dano","Ameaça","Multiplicador","Observação"]).map(a=>{
    const w=`Ataques, linha ${a._row},`;
    const m=String(a.Dado).trim().match(/^(\d{1,2})d(\d{1,3})$/i);
    if(!m||+m[1]<1||+m[2]<2)errors.push(`${w} Dado deve ser algo como 1d12.`);
    return{name:String(a.Nome),melee:!norm(a.Tipo).startsWith("dist"),atk:num(a.Ataque,w+" Ataque"),
      count:Math.max(1,Math.min(8,Math.floor(num(a.Quantidade,w+" Quantidade")))),
      n:m?+m[1]:1,d:m?+m[2]:6,dmg:num(a.Dano,w+" Dano"),rAtk:num(a["Fúria ataque"],w+" Fúria ataque"),rDmg:num(a["Fúria dano"],w+" Fúria dano"),
      threat:num(a["Ameaça"],w+" Ameaça"),mult:Math.max(2,Math.min(10,num(a.Multiplicador,w+" Multiplicador"))),note:String(a["Observação"])};
  });
  const skills=table("Perícias",["Nome","Valor","Em Fúria"]).map(s=>{
    const v=num(s.Valor,`Perícias, linha ${s._row}, Valor`);
    return{name:String(s.Nome),v,r:String(s["Em Fúria"]).trim()===""?v:num(s["Em Fúria"],`Perícias, linha ${s._row}, Em Fúria`)};
  });
  const items=table("Equipamento",["Item","Preço","Descrição"]).map(i=>({name:String(i.Item),price:num(i["Preço"],`Equipamento, linha ${i._row}, Preço`),desc:String(i["Descrição"])}));
  const feats=table("Talentos",["Nome","Origem","Descrição"]).map(f=>({name:String(f.Nome),src:String(f.Origem),desc:String(f["Descrição"])}));
  const heals=!find("Cura")?[]:table("Cura",["Nome","Dado","Bônus","Usos","Renova a cada dia","Como funciona"]).map(h=>{
    const w=`Cura, linha ${h._row},`,txt=String(h.Dado).trim();
    const m=txt.match(/^(\d{1,2})d(\d{1,3})$/i);
    if(txt&&(!m||+m[1]<1||+m[2]<2))errors.push(`${w} Dado deve ser algo como 3d8, ou ficar vazio.`);
    return{name:String(h.Nome),n:m?+m[1]:0,d:m?+m[2]:0,bonus:num(h["Bônus"],w+" Bônus"),uses:Math.max(0,Math.floor(num(h.Usos,w+" Usos"))),daily:norm(h["Renova a cada dia"])==="sim",desc:String(h["Como funciona"])};
  });
  const abilities=!find("Habilidades")?[]:table("Habilidades",["Nome","Nível","Tipo","Descrição","Botão"]).map(h=>({name:String(h.Nome),level:String(h["Nível"]),active:norm(h.Tipo)==="ativa",desc:String(h["Descrição"]),btn:{furia:"tRage",investida:"tCharge",botas:"tBoots"}[norm(h["Botão"])]||""}));
  if(errors.length)throw errors;
  return{P,C,attacks,skills,items,feats,heals,abilities};
}

/* ---------- estado ---------- */
const KEY="painel-ficha-v2";
let D=null,S=null,fresh=0;
const newState=()=>({dmg:0,rage:false,charge:false,boots:false,uses:D.C["Fúria usos por dia"],rageLeft:0,bootLeft:D.C["Botas rodadas"],pa:0,leap:true,log:[],used:{},healMsg:""});
function save(){try{localStorage.setItem(KEY,JSON.stringify({D,S}))}catch(e){}}

function calc(){
  const P=D.P,C=D.C,r=S.rage,h=S.boots,c=S.charge,pa=S.pa;
  const R=k=>r?C["Fúria "+k]:0,H=k=>h?C["Botas "+k]:0;
  const max=P["Pontos de vida"]+R("PV extras");
  const toCa=c&&C["Investida penalidade vai para a CA"];
  const mod=R("CA")+H("CA")+(c?C["Investida CA"]:0)-(toCa?pa:0);
  return{max,hp:max-S.dmg,ac:P.CA+mod,touch:P["CA de toque"]+mod,spd:P["Deslocamento"]+H("deslocamento"),
    fort:P.Fortitude+R("Fortitude"),ref:P.Reflexos+H("Reflexos"),will:P.Vontade+R("Vontade"),
    weapons:D.attacks.map(a=>{
      const p=a.melee?pa:0;
      const top=a.atk+(S.rage?a.rAtk:0)+H("ataque")+(c&&a.melee?C["Investida ataque"]:0)-(toCa?0:p);
      const list=Array.from({length:a.count},(_,i)=>top-5*i);
      if(h&&C["Botas ataque extra"]&&a.count>1)list.unshift(top);
      const mult=c&&S.leap&&C["Leap Attack multiplicador"]>0?C["Leap Attack multiplicador"]:C["Ataque Poderoso multiplicador"];
      return{...a,list,bonus:a.dmg+(S.rage?a.rDmg:0)+p*mult};
    })};
}

/* ---------- desenho ---------- */
function setNum(id,text){
  const el=$(id);
  if(el.textContent&&el.textContent!==text){el.classList.remove("bump");void el.offsetWidth;el.classList.add("bump")}
  el.textContent=text;
}
function renderStatic(){
  const P=D.P,C=D.C,total=D.items.reduce((s,i)=>s+i.price,0);
  $("name").textContent=P.Nome;
  $("sub").textContent=`${P["Raça"]} · ${P.Classe} ${P["Nível"]} · ${P.Sistema}`;
  const det=(n,s,p)=>`<details><summary>${esc(n)}<span>${esc(s)}</span></summary><p>${esc(p)}</p></details>`;
  $("items").innerHTML=D.items.map(i=>det(i.name,fmt(i.price)+" po",i.desc)).join("")+`<div class="card">${kv("Total gasto",fmt(total)+" po")}${kv("Sobra",fmt(P["Riqueza total"]-total)+" po")}</div>`;
  $("feats").innerHTML=D.feats.map(f=>det(f.name,f.src,f.desc)).join("");
  const abil=D.abilities||[],lvl=a=>a.level?"nível "+a.level:"";
  $("abilBox").hidden=!abil.length;
  $("abilTitle").textContent="Habilidades de "+P.Classe;
  $("actives").innerHTML=abil.filter(a=>a.active).map(a=>`<div class="card"><h2>${esc(a.name)}<small class="note">${esc(lvl(a))}</small></h2><p class="note">${esc(a.desc)}</p>${a.btn?`<div class="row"><button class="btn go" data-proxy="${a.btn}"></button></div>`:""}</div>`).join("");
  $("abils").innerHTML=abil.filter(a=>!a.active).map(a=>det(a.name,lvl(a),a.desc)).join("");
  $("weapons").innerHTML=D.attacks.map((a,i)=>`<div class="card"><h2>${esc(a.name)} <button class="q" data-help="critico" aria-label="Explicar ataques">?</button></h2>
    <div class="kv"><span>${a.count>1?"Ataques":"Ataque"}</span><b id="w${i}a"></b></div>
    <div class="kv"><span>Dano</span><b id="w${i}d"></b></div>
    <div class="kv"><span>Crítico</span><b>${esc(a.threat<20?a.threat+"-20":"20")} / x${esc(a.mult)}</b></div>
    <p class="note">${esc(a.note)}</p>
    <div class="row"><button class="btn${a.count>1?"":" go"}" data-act="one" data-i="${i}">Rolar 1 ataque</button>${a.count>1?`<button class="btn go" data-act="all" data-i="${i}">Ataque total</button>`:""}</div></div>`).join("");
  $("heals").innerHTML=(D.heals||[]).map((h,i)=>`<div class="card"><h2>${esc(h.name)}</h2>
    <div class="kv"><span>Cura</span><b>${h.n?h.n+"d"+h.d+(h.bonus?sg(h.bonus):""):esc(h.bonus)} PV</b></div>
    <div class="kv"><span>Restantes</span><b id="h${i}u"></b></div>
    <p class="note">${esc(h.desc)}</p>
    <div class="row"><button class="btn go" data-act="sip" data-i="${i}" id="h${i}b">Usar</button></div></div>`).join("");
  $("tRage").hidden=$("useCard").hidden=!(C["Fúria usos por dia"]>0);
  $("tBoots").hidden=!(C["Botas rodadas"]>0);
  $("paCard").hidden=!(C["Ataque Poderoso máximo"]>0);
  $("leapRow").hidden=!(C["Leap Attack multiplicador"]>0);
  $("pa").max=C["Ataque Poderoso máximo"];
}
function render(){
  const v=calc(),P=D.P,C=D.C;
  document.body.classList.toggle("rage",S.rage);
  setNum("hp",`${v.hp} / ${v.max}`);
  $("hpbar").style.width=Math.max(0,Math.min(100,v.hp/v.max*100))+"%";
  setNum("ac",String(v.ac));
  setNum("spd",v.spd+" m");
  $("tRage").setAttribute("aria-pressed",S.rage);
  $("tCharge").setAttribute("aria-pressed",S.charge);
  $("tBoots").setAttribute("aria-pressed",S.boots);
  $("rageInfo").textContent=S.rage?S.rageLeft+" rodadas":S.uses+" usos";
  $("bootInfo").textContent=S.bootLeft+" rodadas";
  $("attrs").innerHTML=["Força","Destreza","Constituição","Inteligência","Sabedoria","Carisma"].map(k=>{
    const n=P[k]+(S.rage&&(k==="Força"||k==="Constituição")?C["Fúria "+k]:0);
    return `<div><small>${k.slice(0,3).toUpperCase()}</small><b>${n}</b><small>${sg(Math.floor((n-10)/2))}</small></div>`;
  }).join("");
  $("saves").innerHTML=kv("Fortitude",sg(v.fort))+kv("Reflexos",sg(v.ref))+kv("Vontade",sg(v.will))+(S.rage&&C["Fúria observação de Vontade"]?`<p class="note">${esc(C["Fúria observação de Vontade"])}</p>`:"");
  $("skills").innerHTML=D.skills.map(s=>kv(s.name,sg(S.rage?s.r:s.v))).join("");
  $("defs").innerHTML=kv("CA",v.ac)+kv("CA de toque",v.touch)+kv("Redução de dano",P["Redução de dano"]+"/-")+kv("Cura acelerada",P["Cura acelerada"]+" por rodada");
  $("paVal").textContent=S.pa?"-"+S.pa:"desligado";
  $("pa").value=S.pa;$("leap").checked=S.leap;
  $("paNote").textContent=S.charge&&C["Investida penalidade vai para a CA"]?`Na investida, a penalidade sai da CA (-${S.pa}).`:`A penalidade sai do ataque corpo a corpo (-${S.pa}).`;
  v.weapons.forEach((w,i)=>{$(`w${i}a`).textContent=w.list.map(sg).join(" / ");$(`w${i}d`).textContent=`${w.n}d${w.d}${sg(w.bonus)}`});
  const reg=P["Cura acelerada"],heals=D.heals||[];
  heals.forEach((h,i)=>{const left=h.uses-((S.used||{})[i]||0);$(`h${i}u`).textContent=`${left} de ${h.uses}`;$(`h${i}b`).disabled=left<=0});
  $("healInfo").innerHTML=
    kv("Sozinho, por rodada",reg?reg+" PV":"não tem")+
    kv("Itens de cura",heals.length?heals.map(h=>h.name).join(", "):"nenhum na planilha")+
    (reg&&S.dmg>0?kv("Para encher a vida",Math.ceil(S.dmg/reg)+" rodadas"):"")+
    `<p class="note">${reg?"A cura sozinha acontece ao tocar em Próximo turno, no Resumo. ":""}Cura de um aliado: digite o valor e toque em Curar. PV extra da Fúria não é cura, pois some quando ela acaba.</p>`+
    (S.healMsg?`<p class="note" role="status"><b>${esc(S.healMsg)}</b></p>`:"");
  $("dmgInfo").innerHTML=v.weapons.map(w=>{
    const power=w.bonus-w.dmg-(S.rage?w.rDmg:0);
    const parts=[`dado ${w.n}d${w.d}`,`bônus da arma e Força ${sg(w.dmg)}`];
    if(S.rage&&w.rDmg)parts.push(`Fúria ${sg(w.rDmg)}`);
    if(power)parts.push(`Ataque Poderoso ${sg(power)}`);
    return kv(w.name,`${Math.max(1,w.n+w.bonus)} a ${Math.max(1,w.n*w.d+w.bonus)}`)+`<p class="note">${esc(parts.join(", "))}. Média ${esc(fmt(w.n*(w.d+1)/2+w.bonus))}.</p>`;
  }).join("");
  document.querySelectorAll("[data-proxy]").forEach(b=>{
    const id=b.dataset.proxy,on=$(id).getAttribute("aria-pressed")==="true",label={tRage:"Fúria",tCharge:"Investida",tBoots:"Botas"}[id];
    b.textContent=(on?"Encerrar ":"Ativar ")+label;
    b.disabled=!on&&((id==="tRage"&&S.uses<1)||(id==="tBoots"&&S.bootLeft<1));
  });
  $("uses").textContent=`${S.uses} de ${C["Fúria usos por dia"]}`;
  const tough=D.feats.some(f=>norm(f.name)==="duro de matar");
  $("status").textContent=v.hp<=-10?"Morto.":v.hp<0?(tough?"Abaixo de 0, mas Duro de Matar: ainda consciente.":"Caído e morrendo."):v.hp===0?"Incapacitado (0 PV).":"";
  $("log").innerHTML=S.log.map((l,i)=>`<div class="${l.c}${i<fresh?" new":""}">${l.t}</div>`).join("");
  fresh=0;
  save();
}

/* ---------- ações ---------- */
function attack(w,bonus){
  const d=die(20);
  const roll=()=>{let t=w.bonus;for(let i=0;i<w.n;i++)t+=die(w.d);return Math.max(1,t)};
  const label=`<b>${esc(w.name)}:</b> `;
  let t,c="";
  if(d===1){t=label+"1 natural, errou.";c="fail"}
  else{
    t=label+`ataque <b>${d+bonus}</b> (d20: ${d}) · dano <b>${roll()}</b>`;
    if(d>=w.threat){
      let crit=0;for(let i=0;i<w.mult;i++)crit+=roll();
      t+=`<br>Ameaça de crítico! Confirmação ${die(20)+bonus}: se acertar a CA, dano <b>${crit}</b>.`;
      c="crit";
    }
  }
  S.log.unshift({t,c});S.log=S.log.slice(0,12);fresh++;
  const el=$("dice");el.textContent=d;el.classList.remove("roll");void el.offsetWidth;el.classList.add("roll");
}
const amount=()=>Math.max(0,Math.floor(+$("amount").value)||0);
const ACT={
  turn(){
    if(calc().hp>-10)S.dmg=Math.max(0,S.dmg-D.P["Cura acelerada"]);
    if(S.rage&&--S.rageLeft<=0)S.rage=false;
    if(S.boots&&--S.bootLeft<=0)S.boots=false;
    S.charge=false;
  },
  rest(){
    const used={};
    (D.heals||[]).forEach((h,i)=>{if(!h.daily&&S.used&&S.used[i])used[i]=S.used[i]});
    S={...newState(),used};
  },
  sip(b){
    const i=b.dataset.i,h=D.heals[i];
    S.used=S.used||{};
    if((S.used[i]||0)>=h.uses)return;
    if(!S.dmg){S.healMsg="Vida cheia: nada foi gasto.";return}
    if(calc().hp<=-10){S.healMsg="O personagem está morto.";return}
    let v=h.bonus;for(let k=0;k<h.n;k++)v+=die(h.d);
    const got=Math.min(S.dmg,Math.max(0,v));
    S.dmg-=got;S.used[i]=(S.used[i]||0)+1;
    S.healMsg=`${h.name}: curou ${got} PV.`;
  },
  one(b){const w=calc().weapons[b.dataset.i];attack(w,w.list[0])},
  all(b){const w=calc().weapons[b.dataset.i];for(let i=w.list.length-1;i>=0;i--)attack(w,w.list[i])},
  hurt(){const n=amount();if(n){S.dmg+=Math.max(0,n-($("noDr").checked?0:D.P["Redução de dano"]));$("amount").value=""}},
  heal(){const n=amount();if(n){S.dmg=Math.max(0,S.dmg-n);$("amount").value=""}},
  useDown(){S.uses=Math.max(0,S.uses-1)},
  useUp(){S.uses=Math.min(D.C["Fúria usos por dia"],S.uses+1)}
};

/* ---------- telas, envio e download ---------- */
const IDS=["resumo","ataques","defesa","itens","talentos","explicacao"];
function route(){
  const id=IDS.includes(location.hash.slice(1))?location.hash.slice(1):"resumo";
  document.querySelectorAll("section").forEach(s=>s.classList.toggle("on",s.id===id));
  document.querySelectorAll("nav a").forEach(a=>a.hash==="#"+id?a.setAttribute("aria-current","page"):a.removeAttribute("aria-current"));
  scrollTo(0,0);
}
function showHome(){
  $("app").hidden=true;$("home").hidden=false;$("back").hidden=!D;$("msg").hidden=true;
  document.body.classList.remove("rage");scrollTo(0,0);
}
function showApp(){$("home").hidden=true;$("app").hidden=false;renderStatic();route();render()}
function fail(list){
  $("msg").hidden=false;
  $("msg").innerHTML=`<b>Não consegui usar essa planilha.</b><ul>${list.slice(0,8).map(e=>`<li>${esc(e)}</li>`).join("")}</ul>`;
}
async function load(file){
  if(!file)return;
  $("msg").hidden=true;
  if(!/\.xlsx$/i.test(file.name))return fail(["O arquivo precisa terminar em .xlsx."]);
  if(file.size>3e6)return fail(["O arquivo é grande demais (limite de 3 MB)."]);
  if(!window.ExcelJS)return fail(["O leitor de Excel não carregou. Confira a internet e recarregue a página."]);
  try{
    D=await parse(await file.arrayBuffer());
    S=newState();history.replaceState(null,"","#resumo");showApp();
  }catch(e){fail(Array.isArray(e)?e:["O arquivo parece danificado ou não é um Excel válido."])}
}
const saver=window.claude&&claude.use?claude.use("downloads"):null;
async function download(){
  const bytes=Uint8Array.from(atob(MODELO_B64),c=>c.charCodeAt(0));
  const blob=new Blob([bytes],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"});
  if(saver){
    try{
      const d=await saver;
      if(!d)return fail(["Esta visualização não permite baixar. Use o arquivo modelo-ficha.xlsx enviado junto com o site."]);
      await d.save({filename:"modelo-ficha.xlsx",data:blob});
    }catch(e){fail(["O download não foi concluído. Tente de novo."])}
    return;
  }
  const a=document.createElement("a");
  a.href=URL.createObjectURL(blob);a.download="modelo-ficha.xlsx";
  document.body.appendChild(a);a.click();a.remove();
}

document.addEventListener("click",e=>{
  const h=e.target.closest("[data-help]");
  if(h)return openHelp(h.dataset.help);
  const px=e.target.closest("[data-proxy]");
  if(px)return $(px.dataset.proxy).click();
  const b=e.target.closest("[data-act]");
  if(!b)return;
  const act=b.dataset.act;
  if(act==="close")return $("dlg").close();
  if(act==="download")return download();
  if(act==="home")return showHome();
  ACT[act](b);render();
});
$("back").onclick=showApp;
$("file").onchange=e=>{load(e.target.files[0]);e.target.value=""};
["dragover","dragenter"].forEach(n=>$("drop").addEventListener(n,e=>{e.preventDefault();$("drop").classList.add("over")}));
["dragleave","drop"].forEach(n=>$("drop").addEventListener(n,e=>{e.preventDefault();$("drop").classList.remove("over")}));
$("drop").addEventListener("drop",e=>load(e.dataTransfer.files[0]));
$("tRage").onclick=()=>{
  if(S.rage)S.rage=false;
  else if(S.uses>0){S.rage=true;S.uses--;S.rageLeft=D.C["Fúria rodadas"]}
  render();
};
$("tCharge").onclick=()=>{S.charge=!S.charge;render()};
$("tBoots").onclick=()=>{if(S.boots)S.boots=false;else if(S.bootLeft>0)S.boots=true;render()};
$("pa").oninput=e=>{S.pa=+e.target.value;render()};
$("leap").onchange=e=>{S.leap=e.target.checked;render()};
addEventListener("hashchange",()=>{if(D&&!$("app").hidden)route()});

try{const saved=(window.claude&&claude.hot&&claude.hot.data)||JSON.parse(localStorage.getItem(KEY));if(saved&&saved.D){D=saved.D;S=saved.S}}catch(e){}
if(window.claude&&claude.hot&&claude.hot.snapshot)claude.hot.snapshot(()=>({D,S}));
if(D){try{showApp()}catch(e){D=null;showHome()}}else showHome();
