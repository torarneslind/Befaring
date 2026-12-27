// Word-rapport med samme oppsett som Standardmal.dotx
async function lagRapport(data){
 const {Document,Packer,Paragraph:P,TextRun:T,HeadingLevel:H,Table,TableRow,TableCell,WidthType,ShadingType,ImageRun,Header,Footer,PageNumber,TableOfContents,Bookmark,InternalHyperlink:IL,ExternalHyperlink:EL,AlignmentType,BorderStyle,LevelFormat,PageBreak}=docx;
 const W=9072,C='1F4E5F',F='Calibri',toc=[];let n=[0,0],bm=0;
 const dato=s=>s?s.split('-').reverse().join('.'):'–';
 // Linjeskift i tekstfelt blir egne linjer i Word
 const runs=(t,o={})=>String(t).split('\n').map((s,i)=>new T({...o,text:s,break:i?1:0}));
 const p=(t,o={})=>new P({...o,children:runs(t)});
 function h(level,text,numbered=true,extra={}){const id='_Toc'+String(++bm).padStart(3,'0');let num='';if(numbered){if(level===1){n=[n[0]+1,0];num=n[0]+' '}else{n[1]++;num=n[0]+'.'+n[1]+' '}}
  toc.push({title:num+text,level,href:id});
  return new P({heading:level===1?H.HEADING_1:H.HEADING_2,...(numbered?{}:{numbering:false}),...extra,children:[new Bookmark({id,children:[new T(text)]})]})}
 const b={style:BorderStyle.SINGLE,size:4,color:'BFC9CD'};
 const table=(widths,rows,head=true)=>new Table({width:{size:W,type:WidthType.DXA},columnWidths:widths,rows:rows.map((r,i)=>new TableRow({tableHeader:head&&i===0,cantSplit:true,children:r.map((c,j)=>new TableCell({width:{size:widths[j],type:WidthType.DXA},borders:{top:b,bottom:b,left:b,right:b},margins:{top:50,bottom:50,left:100,right:100},shading:(head&&i===0)||(!head&&j===0)?{type:ShadingType.CLEAR,fill:'E3ECEF'}:undefined,children:[new P({style:'Tabell',children:c==null||typeof c!=='object'?runs(c||'–',{bold:head&&i===0}):[c]})]}))}))});
 const link=(text,anchor)=>new IL({anchor,children:[new T({text,style:'Hyperlink'})]});
 const kart=pos=>new EL({link:`https://www.google.com/maps?q=${pos.lat},${pos.lon}`,children:[new T({text:'Vis i kart',style:'Hyperlink'})]});
 const caption=t=>new P({style:'Caption',children:[new T(t)]});
 let fig=0;
 async function bilde(m,tekst){const type={'image/jpeg':'jpg','image/png':'png','image/gif':'gif'}[m.blob.type];
  try{if(!type)throw 0;const i=await createImageBitmap(m.blob,{imageOrientation:'from-image'}),k=Math.min(520/i.width,390/i.height);
   return[new P({alignment:AlignmentType.CENTER,keepNext:true,spacing:{before:200},children:[new ImageRun({type,data:await m.blob.arrayBuffer(),transformation:{width:Math.round(i.width*k),height:Math.round(i.height*k)},altText:{name:tekst,title:tekst,description:tekst}})]}),caption(`Figur ${++fig}: ${tekst}`)]}
  catch{return[p(`[Bildet ${m.name} kunne ikke settes inn]`)]}}
 const navn=data.navn||'Uten navn',pk=data.punkter,ids={};
 const antall=v=>pk.filter(x=>x.pri===v).length,tiltak=pk.filter(x=>x.tiltak&&x.tiltak.trim().toLowerCase()!=='ingen').length;
 const auto=`Befaringen ${dato(data.dato)} omfatter ${pk.length} punkter. Antall med høy prioritet: ${antall('Høy')}, middels: ${antall('Middels')}, lav: ${antall('Lav')}. Antall med registrert tiltak: ${tiltak}.`;
 const body=[h(1,'Sammendrag'),p(data.sammendrag||auto),h(1,'Om befaringen'),table([2268,6804],[['Prosjekt / anlegg',navn],['Oppdragsnr.',data.oppdrag],['Dato',dato(data.dato)],['Deltakere',data.deltakere],['Vær / forhold',data.forhold],['Referanser',data.reftekst]],false),h(1,'Observasjoner',true,{pageBreakBefore:true})];
 for(const [i,x] of pk.entries()){body.push(h(2,x.sted?`${x.nr} – ${x.sted}`:x.nr,true,i?{pageBreakBefore:true}:{}));ids[x.nr]=toc.at(-1).href;
  if(x.obs)body.push(p(x.obs));
  body.push(table([2268,6804],[['Type',x.type],['Prioritet',x.pri],['Tiltak',x.tiltak],['Ansvarlig',x.ansvar],['Frist',dato(x.frist)]],false));
  for(const m of x.bilder)body.push(...await bilde(m,x.sted?`${x.nr} – ${x.sted}`:x.nr));
  if(x.lyd.length)body.push(new P({children:[new T('Lydopptak til punktet: se '),link('vedlegg B','_lyd'),new T('.')]}))}
 body.push(h(1,'Tiltaksliste',true,{pageBreakBefore:true}),table([900,2000,1100,2372,1400,1300],[['ID','Sted','Prioritet','Tiltak','Ansvarlig','Frist'],...pk.map(x=>[link(x.nr,ids[x.nr]),x.sted,x.pri,x.tiltak,x.ansvar,dato(x.frist)])]));
 const pos=pk.flatMap(x=>x.bilder.filter(m=>m.pos).map(m=>[link(x.nr,ids[x.nr]),String(m.pos.lat),String(m.pos.lon),`±${m.pos.noyaktighet_m} m`,kart(m.pos)]));
 body.push(h(1,'Posisjoner'),pos.length?p('Telefonens posisjon da bildet ble tatt (WGS 84).'):p('Ingen posisjoner registrert.'));
 if(pos.length)body.push(table([900,2200,2200,1800,1972],[['ID','Breddegrad','Lengdegrad','Nøyaktighet','Kart'],...pos]));
 body.push(h(1,'Vedlegg A – Tegninger',false,{pageBreakBefore:true}));
 if(!data.refs.length)body.push(p('Ingen tegninger var lagt ved befaringen.'));
 for(const m of data.refs)body.push(...(m.blob.type.startsWith('image/')?await bilde(m,m.name):[p(`${m.name} (følger som egen fil)`)]));
 const lyd=pk.flatMap(x=>x.lyd.map((m,i)=>[link(x.nr,ids[x.nr]),`Opptak ${i+1}, ${new Date(m.tid).toLocaleString('nb-NO')}`]));
 body.push(h(1,'Vedlegg B – Lydopptak',false),new P({children:[new Bookmark({id:'_lyd',children:[new T(lyd.length?'Lydopptakene er ikke transkribert. Lydfilene ligger i zip-eksporten fra appen.':'Ingen lydopptak.')]})]}));
 if(lyd.length)body.push(table([900,8172],[['ID','Opptak'],...lyd]));
 const tittel='Befaringsrapport';
 const cover=[new P({style:'Title',children:[new T(tittel)]}),new P({style:'Subtitle',children:[new T(navn)]}),table([2268,6804],[['Oppdragsnr.',data.oppdrag],['Dato',dato(data.dato)],['Utarbeidet av',data.utarbeidet],['Kontrollert av',data.kontrollert],['Status','Utkast']],false),new P({children:[new PageBreak()]})];
 const hs=(size,before,level)=>({run:{font:F,size,bold:true,color:C},paragraph:{spacing:{before,after:120},keepNext:true,numbering:{reference:'h',level}}});
 const lv=(level,text)=>({level,format:LevelFormat.DECIMAL,text,alignment:AlignmentType.LEFT,style:{paragraph:{indent:{left:level?720:567,hanging:level?720:567}}}});
 const tom=()=>new P('');
 return Packer.toBlob(new Document({features:{updateFields:true},numbering:{config:[{reference:'h',levels:[lv(0,'%1'),lv(1,'%1.%2')]}]},
  styles:{default:{document:{run:{font:F,size:22,language:{value:'nb-NO'}},paragraph:{spacing:{after:120,line:264,lineRule:'auto'}}},title:{run:{font:F,size:56,bold:true,color:C},paragraph:{spacing:{before:2800,after:120}}},heading1:hs(32,360,0),heading2:hs(26,240,1)},
   paragraphStyles:[{id:'Subtitle',name:'Subtitle',basedOn:'Normal',next:'Normal',quickFormat:true,run:{size:32,color:'5D6A70'},paragraph:{spacing:{after:1200}}},
    {id:'Caption',name:'Caption',basedOn:'Normal',next:'Normal',quickFormat:true,run:{size:18,italics:true,color:'5D6A70'},paragraph:{alignment:AlignmentType.CENTER}},
    {id:'Tabell',name:'Tabelltekst',basedOn:'Normal',quickFormat:true,run:{size:19},paragraph:{spacing:{after:0,line:240,lineRule:'auto'}}},
    {id:'TOC1',name:'toc 1',basedOn:'Normal',next:'Normal',run:{bold:true},paragraph:{spacing:{before:80,after:40},tabStops:[{type:'right',position:W,leader:'dot'}]}},
    {id:'TOC2',name:'toc 2',basedOn:'Normal',next:'Normal',paragraph:{indent:{left:440},spacing:{after:40},tabStops:[{type:'right',position:W,leader:'dot'}]}}]},
  sections:[{properties:{titlePage:true,page:{size:{width:11906,height:16838},margin:{top:1417,bottom:1417,left:1417,right:1417}}},
   headers:{default:new Header({children:[new P({style:'Tabell',alignment:AlignmentType.RIGHT,border:{bottom:{style:BorderStyle.SINGLE,size:6,color:C,space:4}},children:[new T(`${tittel} – ${navn}`)]})]}),first:new Header({children:[tom()]})},
   footers:{default:new Footer({children:[new P({style:'Tabell',alignment:AlignmentType.RIGHT,children:[new T({children:['Side ',PageNumber.CURRENT,' av ',PageNumber.TOTAL_PAGES]})]})]}),first:new Footer({children:[tom()]})},
   children:[...cover,new P({children:[new T({text:'Innhold',bold:true,size:32,color:C})]}),new TableOfContents('Innhold',{hyperlink:true,headingStyleRange:'1-2',cachedEntries:toc}),new P({children:[new PageBreak()]}),...body]}]}));
}
