/** Integração exclusiva para a cópia 2027. Habilite o serviço avançado Google Sheets. */
const COLS = ["id","data","responsavel","competencia","municipio","parte","arquivo","hash","valor_total","plantoes","consultas","horas","quant_mes","pacotes","quant_dia"];
const MED = ["id","data","responsavel","competencia","municipio","parte","profissional","crm","crm_id","arquivo","aba","linha_excel","plantoes","consultas","procedimentos","exames","interconsultas","pacotes","horas","meses","dias","valor_bruto","valor_final","atividades"];
const AUD = ["data_exclusao","responsavel_exclusao","motivo","acao",...COLS];
const MET = ["valor_total","plantoes","consultas","horas","quant_mes","pacotes","quant_dia"];
const MESES = ["JANEIRO","FEVEREIRO","MARÇO","ABRIL","MAIO","JUNHO","JULHO","AGOSTO","SETEMBRO","OUTUBRO","NOVEMBRO","DEZEMBRO"];
const norm = v => String(v??"").normalize("NFD").replace(/[\u0300-\u036f]/g,"").toLowerCase().replace(/[^a-z0-9]+/g," ").trim();
const assert = (x,m) => {if(!x) throw Error(m);};
const moeda = n => Math.round(n*100)/100;
const grupo = (r,ref) => r.competencia===ref.competencia && norm(r.municipio)===norm(ref.municipio);
const mesmos = (a,b) => grupo(a,b) && norm(a.parte)===norm(b.parte);
const txt = (v) => String(v??"").trim();
function propriedades(){
  const p=PropertiesService.getScriptProperties();
  const id=p.getProperty("PLANILHA_2027_ID"), chave=p.getProperty("CHAVE_2027");
  assert(id&&chave,"Configure PLANILHA_2027_ID e CHAVE_2027.");
  return {id,chave,aba:p.getProperty("ABA_2027")||"Planilha1"};
}
function planilha(cfg){
  const ss=SpreadsheetApp.openById(cfg.id), sh=ss.getSheetByName(cfg.aba);
  assert(sh&&norm(sh.getRange("A1").getDisplayValue()).includes("2027"),"Destino não corresponde ao modelo 2027.");
  assert(norm(sh.getRange("A4").getDisplayValue())==="municipio" && norm(sh.getRange("B4").getDisplayValue())==="valor total" && norm(sh.getRange("J4").getDisplayValue())==="n prof medicos","Cabeçalho do novo modelo não encontrado.");
  return {ss,sh};
}
function preparar2027(){
  const cfg=propriedades(), {ss}=planilha(cfg);
  for(const [nome,cols] of [["HISTORICO_LANCAMENTOS",COLS],["HISTORICO_MEDICOS",MED],["HISTORICO_EXCLUSOES",AUD]]){
    let sh=ss.getSheetByName(nome);
    if(!sh){sh=ss.insertSheet(nome); sh.getRange(1,1,1,cols.length).setValues([cols]); sh.setFrozenRows(1);}
    else assert(sh.getRange(1,1,1,cols.length).getValues()[0].every((v,i)=>v===cols[i]),"Aba incompatível: "+nome);
  }
}
function ler(ss,nome,cols){
  const sh=ss.getSheetByName(nome);
  assert(sh,"Execute preparar2027 primeiro.");
  assert(sh.getRange(1,1,1,cols.length).getValues()[0].every((v,i)=>v===cols[i]),"Cabeçalho inválido: "+nome);
  const values=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,cols.length).getValues():[];
  const rows=values.map((v,i)=>({...Object.fromEntries(cols.map((c,j)=>[c,v[j]])),_linha:i+2})).filter(x=>x.id);
  return {sh,rows};
}
function validarRelatorios(rs){
  assert(Array.isArray(rs)&&rs.length>0,"Selecione relatórios.");
  const primeiro=rs[0];
  assert(/^(0[1-9]|1[0-2])\/2027$/.test(primeiro.competencia),"Competência deve ser de 2027.");
  const partes=new Set(), hashes=new Set();
  for(const r of rs){
    assert(grupo(r,primeiro)&&txt(r.municipio)&&txt(r.parte)&&txt(r.arquivo),"Informe município, competência e parte.");
    assert(/^[a-f0-9]{64}$/.test(r.hash),"Arquivo sem assinatura válida.");
    assert(!partes.has(norm(r.parte))&&!hashes.has(r.hash),"Partes ou arquivos repetidos no lote.");
    partes.add(norm(r.parte)); hashes.add(r.hash);
    for(const k of MET) assert(typeof r[k]==="number"&&Number.isFinite(r[k])&&r[k]>=0,"Valor inválido: "+k);
    assert(Array.isArray(r.medicos)&&r.medicos.length>0,"Relatório sem profissionais.");
    for(const m of r.medicos) assert(txt(m.crm_id)&&txt(m.profissional),"Médico sem identificador.");
  }
}
function conflitosAtivos(ativos,novos){
  return ativos.filter(a=>novos.some(n=>grupo(a,n)&&(mesmos(a,n)||a.hash===n.hash)));
}
function substituicaoValida(conflitos,novos){
  return conflitos.length>0 && conflitos.every(a=>novos.filter(n=>mesmos(a,n)).length===1)
    && novos.every(n=>conflitos.filter(a=>mesmos(a,n)).length<=1)
    && !conflitos.some(a=>novos.some(n=>a.hash===n.hash&&!mesmos(a,n)));
}
function localizar(sh,ref){
  const mes=Number(ref.competencia.slice(0,2)), linhas=sh.getRange(1,1,sh.getLastRow(),1).getDisplayValues().flat();
  const inicio=linhas.findIndex(v=>norm(v)===norm(MESES[mes-1]));
  assert(inicio>=0,"Mês não encontrado.");
  const prox=linhas.findIndex((v,i)=>i>inicio&&MESES.some(m=>norm(m)===norm(v)));
  const fim=prox<0?linhas.length:prox;
  const achados=[];
  for(let i=inicio+3;i<fim;i++) if(norm(linhas[i])===norm(ref.municipio)) achados.push(i+1);
  assert(achados.length===1,"Município ausente ou ambíguo no mês.");
  assert(sh.getRange(achados[0],3).getFormula(),"Fórmula do prestador ausente; lançamento bloqueado.");
  return achados[0];
}
function sumarizar(ativos,medicos,ref){
  const rs=ativos.filter(r=>grupo(r,ref)), ids=new Set(rs.map(r=>r.id));
  const formulas=rs.map(r=>moeda(Number(r.valor_total)).toFixed(2));const formulas=rs.map(r=>moeda(Number(r.valor_total)).toFixed(2).replace(".",","));  const s={formula:formulas.length?"="+formulas.join("+"):"",valor_total:moeda(rs.reduce((a,r)=>a+Number(r.valor_total),0))};
  for(const k of MET.slice(1)) s[k]=Math.round(rs.reduce((a,r)=>a+Number(r[k]),0)*1000000)/1000000;
  const chaves=medicos.filter(m=>ids.has(m.id)).map(m=>txt(m.crm_id)).filter(Boolean);
  const estados=new Map();
  for(const c of chaves){const match=c.match(/^([A-Z]{2}):(\d+)$/); if(match){if(!estados.has(match[2]))estados.set(match[2],new Set()); estados.get(match[2]).add(c);}}
  const unicos=new Set();
  for(const c of chaves){if(/^\d+$/.test(c)&&estados.has(c)){const e=estados.get(c);assert(e.size===1,"CRM com UF ambígua. Corrija os relatórios antes de lançar.");unicos.add([...e][0]);}else unicos.add(c);}
  s.profissionais=unicos.size;
  return s;
}
function parcelasFormula(f){
  if(!/^=\d+(?:[.,]\d+)?(?:\+\d+(?:[.,]\d+)?)*$/.test(f))return null;
  return f.slice(1).split("+").map(n=>Number(n.replace(",","."))).join("+");
}
function validarLinha(sh,linha,s){
  const range=sh.getRange(linha,2,1,9), v=range.getValues()[0], f=range.getFormulas()[0];
  // Não sobrescreve edição manual ou histórico preexistente não vinculado.
  assert((s.formula?parcelasFormula(f[0])!==null&&parcelasFormula(f[0])===parcelasFormula(s.formula):(!f[0]&&(v[0]===""||v[0]===0))),"Valor da planilha foi alterado fora do sistema; concilie antes de continuar.");
  const ks=[...MET.slice(1),"profissionais"];
  for(let i=0;i<ks.length;i++) assert(!f[i+2]&&Math.abs(Number(v[i+2]||0)-s[ks[i]])<1e-6,"Quantidades da planilha não correspondem ao histórico ativo; concilie antes de continuar.");
}
function cel(v,formula=false){
  if(v===null||v===undefined||v==="") return {};
  return {userEnteredValue:formula?{formulaValue:v}:typeof v==="number"?{numberValue:v}:{stringValue:String(v)}};
}
function append(sh,cols,rows){return {appendCells:{sheetId:sh.getSheetId(),rows:rows.map(r=>({values:cols.map(k=>cel(r[k]))})),fields:"userEnteredValue"}};}
function deletar(sh,rows){
  return rows.slice().sort((a,b)=>b._linha-a._linha).map(r=>({deleteDimension:{range:{sheetId:sh.getSheetId(),dimension:"ROWS",startIndex:r._linha-1,endIndex:r._linha}}}));
}
function updateResumo(sh,linha,s){
  const put=(col,vs)=>({updateCells:{start:{sheetId:sh.getSheetId(),rowIndex:linha-1,columnIndex:col},rows:[{values:vs}],fields:"userEnteredValue"}});
  return [put(1,[cel(s.formula,true)]),put(3,[...MET.slice(1).map(k=>cel(s.formula?s[k]:"")),cel(s.formula?s.profissionais:"")])];
}
function tratar(p,cfg){
  const {ss,sh}=planilha(cfg), l=ler(ss,"HISTORICO_LANCAMENTOS",COLS), m=ler(ss,"HISTORICO_MEDICOS",MED), a=ler(ss,"HISTORICO_EXCLUSOES",AUD);
  const ativos=l.rows, meds=m.rows, limpar=r=>Object.fromEntries(COLS.map(k=>[k,r[k]]));
  if(p.acao==="historico") return {historico:ativos.map(limpar)};
  if(p.acao==="pesquisar"){
    const q=norm(p.busca); assert(q,"Informe um nome ou CRM.");
    return {medicos:meds.filter(r=>norm(r.profissional).includes(q)||norm(r.crm).includes(q)).map(r=>Object.fromEntries(MED.map(k=>[k,r[k]])))};
  }
  assert(["previsualizar","lancar","excluir"].includes(p.acao),"Ação desconhecida.");
  assert(txt(p.responsavel),"Responsável ausente.");
  assert(["Administrador","Lançador"].includes(p.perfil),"Perfil sem permissão de lançamento.");
  let ref, retirar=[],novos=[], novosMed=[];
  if(p.acao==="excluir"){
    assert(p.perfil==="Administrador"&&txt(p.motivo),"Exclusão exige administrador e motivo.");
    retirar=ativos.filter(r=>r.id===p.id);
    assert(retirar.length===1,"Relatório não está ativo.");
    ref=retirar[0];
  }else{
    validarRelatorios(p.relatorios); ref=p.relatorios[0];
    const conflitos=conflitosAtivos(ativos,p.relatorios), pode=substituicaoValida(conflitos,p.relatorios);
    const linha=localizar(sh,ref), atual=sumarizar(ativos,meds,ref);
    validarLinha(sh,linha,atual);
    if(p.acao==="previsualizar") return {aba:sh.getName(),linha,valor_atual:atual.valor_total,conflitos:conflitos.map(limpar),pode_substituir:pode};
    const subs=new Set(p.substituir||[]);
    if(conflitos.length||subs.size){
      assert(p.perfil==="Administrador"&&txt(p.motivo)&&pode&&subs.size===conflitos.length&&conflitos.every(r=>subs.has(r.id)),"Duplicidade ou substituição não autorizada.");
      retirar=conflitos;
    }
    const data=new Date().toISOString();
    for(const r of p.relatorios){
      const id=Utilities.getUuid(), common={id,data,responsavel:p.responsavel,competencia:r.competencia,municipio:r.municipio,parte:r.parte};
      novos.push({...r,...common});
      for(const medico of r.medicos) novosMed.push({...medico,...common,arquivo:r.arquivo});
    }
  }
  const linha=localizar(sh,ref), anterior=sumarizar(ativos,meds,ref);
  validarLinha(sh,linha,anterior);
  const remover=new Set(retirar.map(r=>r.id));
  const medRetirar=meds.filter(r=>remover.has(r.id));
  const depois=sumarizar([...ativos.filter(r=>!remover.has(r.id)),...novos],[...meds.filter(r=>!remover.has(r.id)),...novosMed],ref);
  const ops=[...deletar(l.sh,retirar),...deletar(m.sh,medRetirar)];
  if(retirar.length) ops.push(append(a.sh,AUD,retirar.map(r=>({...r,data_exclusao:new Date().toISOString(),responsavel_exclusao:p.responsavel,motivo:p.motivo,acao:p.acao==="excluir"?"EXCLUSÃO":"SUBSTITUIÇÃO"}))));
  if(novos.length){ops.push(append(l.sh,COLS,novos));ops.push(append(m.sh,MED,novosMed));}
  ops.push(...updateResumo(sh,linha,depois));
  // A operação em lote do serviço avançado aplica ou rejeita todas as alterações.
  Sheets.Spreadsheets.batchUpdate({requests:ops},cfg.id);
  return {linha,valor_total:depois.valor_total,profissionais:depois.profissionais};
}
function doPost(e){
  let lock;
  try{
    const p=JSON.parse(e.postData.contents),cfg=propriedades();
    assert(p.chave===cfg.chave,"Acesso não autorizado.");
    lock=LockService.getScriptLock(); lock.waitLock(30000);
    return ContentService.createTextOutput(JSON.stringify({sucesso:true,...tratar(p,cfg)})).setMimeType(ContentService.MimeType.JSON);
  }catch(e){return ContentService.createTextOutput(JSON.stringify({sucesso:false,mensagem:String(e.message||e)})).setMimeType(ContentService.MimeType.JSON);}
  finally{if(lock)lock.releaseLock();}
}
