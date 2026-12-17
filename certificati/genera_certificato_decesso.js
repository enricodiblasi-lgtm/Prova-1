const fs = require('fs');
const { Document, Packer, Paragraph, TextRun, ImageRun, Table, TableRow, TableCell,
  BorderStyle, WidthType, VerticalAlign, TableLayoutType, ShadingType, AlignmentType,
  Footer, Header, PageNumber, TabStopType } = require('docx');
const path = require('path');
const datiFile = process.argv[2];
if (!datiFile) { console.error('Uso: node genera_certificato_decesso.js dati.json [uscita.docx]'); process.exit(1); }
const D = JSON.parse(fs.readFileSync(datiFile, 'utf8'));
const LOGO = process.env.LOGO_DIBLASI || path.join(__dirname, 'logo-diblasi.jpg');
const logo = fs.readFileSync(LOGO);
const OUT = process.argv[3] || `Certificato_decesso_${D.animale.nome}_${D.animale.microchip}.docx`;
const none = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const nb = { top: none, bottom: none, left: none, right: none };
const t = (text, o={}) => new TextRun({ text, ...o });
const P = (runs, o={}) => new Paragraph({ children: Array.isArray(runs)?runs:[t(runs)], ...o });

const header = new Header({ children: [
  new Table({ layout: TableLayoutType.FIXED, width:{size:9638,type:WidthType.DXA}, columnWidths:[2500,7138],
    borders:{...nb, insideHorizontal:none, insideVertical:none},
    rows:[new TableRow({children:[
      new TableCell({borders:nb,width:{size:2500,type:WidthType.DXA},verticalAlign:VerticalAlign.CENTER,
        children:[P([new ImageRun({data:logo,type:"jpg",transformation:{width:120,height:112}})])]}),
      new TableCell({borders:nb,width:{size:7138,type:WidthType.DXA},margins:{left:200},verticalAlign:VerticalAlign.CENTER,children:[
        P([t("Clinica Veterinaria Di Blasi S.r.l.s.",{font:"Arial",size:30,bold:true,color:"1A3A6B"})]),
        P([t("Via Trento 48/50 — 84016 Pagani (SA)  |  Tel. 081 5152770 — 333 8109267",{size:18})]),
        P([t("clinicaveterinariadiblasi@gmail.com  |  www.clinicaveterinariadiblasi.it",{size:18})]),
        P([t("P.IVA 06291650650",{size:18})]),
      ]}),
    ]})]}),
  new Paragraph({border:{bottom:{style:BorderStyle.SINGLE,size:12,color:"C0272D",space:1}},spacing:{before:60,after:120},children:[]}),
]});
const footer = new Footer({children:[new Paragraph({
  border:{top:{style:BorderStyle.SINGLE,size:4,color:"1A3A6B",space:4}},
  tabStops:[{type:TabStopType.RIGHT,position:9638}],
  children:[t("Clinica Veterinaria Di Blasi S.r.l.s.  |  P.IVA 06291650650  |  Via Trento 48/50, Pagani (SA)  |  Tel. 081 5152770",{size:16}),
    t("\t"), new TextRun({children:[PageNumber.CURRENT],size:16})]})]});

const bd = {style:BorderStyle.SINGLE,size:4,color:"D0DAE8"};
const cb = {top:bd,bottom:bd,left:bd,right:bd};
function dataTable(title, rows){
  const r = [new TableRow({children:[new TableCell({columnSpan:2,borders:cb,shading:{fill:"1A3A6B",type:ShadingType.CLEAR},
    margins:{top:60,bottom:60,left:100,right:100},children:[P([t(title,{font:"Arial",bold:true,color:"FFFFFF",size:20})])]})]})];
  rows.forEach(([k,v],i)=>r.push(new TableRow({children:[
    new TableCell({borders:cb,width:{size:3000,type:WidthType.DXA},shading:{fill:i%2?"FFFFFF":"F5F5F5",type:ShadingType.CLEAR},
      margins:{top:25,bottom:25,left:100,right:100},children:[P([t(k,{bold:true,color:"1A3A6B",size:20})])]}),
    new TableCell({borders:cb,width:{size:6638,type:WidthType.DXA},shading:{fill:i%2?"FFFFFF":"F5F5F5",type:ShadingType.CLEAR},
      margins:{top:25,bottom:25,left:100,right:100},children:[P([t(v,{size:20})])]})]})));
  return new Table({layout:TableLayoutType.FIXED,width:{size:9638,type:WidthType.DXA},columnWidths:[3000,6638],rows:r});
}
const J = AlignmentType.JUSTIFIED;
const sp = {spacing:{after:120,line:276}};
const children = [
  new Paragraph({alignment:AlignmentType.CENTER,shading:{fill:"1A3A6B",type:ShadingType.CLEAR},spacing:{before:60,after:200},
    children:[t("CERTIFICATO DI DECESSO",{font:"Arial",size:26,bold:true,color:"FFFFFF"})]}),
  dataTable("DATI DELL'ANIMALE",[
    ["Nome",D.animale.nome],["Specie / Razza",`${D.animale.specie} / ${D.animale.razza}`],["Sesso",D.animale.sesso],["Mantello / Taglia",`${D.animale.mantello} / ${D.animale.taglia}`],
    ["Data di nascita",D.animale.data_nascita],["Microchip",D.animale.microchip]]),
  P("",{spacing:{after:60}}),
  dataTable("DATI DEL PROPRIETARIO / DETENTORE",[
    ["Cognome e nome",D.proprietario.nome],["Data e luogo di nascita",D.proprietario.nascita],
    ["Residenza",D.proprietario.residenza],["Codice fiscale",D.proprietario.codice_fiscale],
    ["Recapito telefonico",D.proprietario.telefono]]),
  P("",{spacing:{after:60}}),
  P([t("Il sottoscritto "),t("Dr. Enrico Di Blasi",{bold:true}),t(", Medico Veterinario iscritto all'Ordine dei Medici Veterinari della Provincia di Salerno con il n. 622,")],{alignment:J,...sp}),
  P([t("CERTIFICA",{font:"Arial",bold:true,color:"1A3A6B",size:24})],{alignment:AlignmentType.CENTER,spacing:{before:80,after:120}}),
  P([t(`che l'animale sopra descritto, ${D.animale.descrizione_breve}, di nome `),t(D.animale.nome,{bold:true}),t(", identificato con microchip n. "),t(D.animale.microchip,{bold:true}),
     t(`, di proprietà ${D.proprietario.titolo} `),t(D.proprietario.nome,{bold:true}),t(`, è ${D.decesso.verbo} ${D.decesso.quando}, ${D.decesso.dove}.`)],{alignment:J,...sp}),
  P([t(`Alla visita post mortem, eseguita dal sottoscritto ${D.visita.quando}, ${D.visita.dove}, il decesso è `),
     t(D.causa,{bold:true}),t(", presumibilmente "),t(D.origine,{bold:true}),t(".")],{alignment:J,...sp}),
  P([t("All'esame esterno post mortem il soggetto non presentava:")],{alignment:J,spacing:{after:60}}),
  ...D.reperti_negativi.map(s=>P([t("–  "+s)],{indent:{left:540},spacing:{after:60}})),
  new Paragraph({spacing:{before:80,after:200},indent:{left:200,right:200},shading:{fill:"F5F5F5",type:ShadingType.CLEAR},
    border:{left:{style:BorderStyle.SINGLE,size:12,color:"C0272D",space:8}},
    children:[t(D.nota,{size:18,italics:true})]}),
  P([t(`Pagani, ${D.data_rilascio}`)],{spacing:{before:80,after:200}}),
  P([t("Il Medico Veterinario",{italics:true})],{alignment:AlignmentType.RIGHT,indent:{left:5200}}),
  P([t("Dr. Enrico Di Blasi",{bold:true,color:"1A3A6B"})],{alignment:AlignmentType.RIGHT}),
  P([t("Iscr. Ordine Medici Veterinari di Salerno n. 622",{size:18})],{alignment:AlignmentType.RIGHT,spacing:{after:500}}),
  P([t("_______________________________",{color:"444444"})],{alignment:AlignmentType.RIGHT}),
  P([t("(timbro e firma)",{size:16,italics:true})],{alignment:AlignmentType.RIGHT}),
];
const doc = new Document({styles:{default:{document:{run:{font:"Calibri",size:22,color:"444444"}}}},
  sections:[{properties:{page:{size:{width:11906,height:16838},margin:{top:900,right:1134,bottom:900,left:1134,header:400,footer:400}}},
    headers:{default:header},footers:{default:footer},children}]});
Packer.toBuffer(doc).then(b=>fs.writeFileSync(OUT,b));
