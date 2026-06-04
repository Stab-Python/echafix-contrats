const http = require('http');
const fs = require('fs');
const path = require('path');
const docx = require('./node_modules/docx/build/index.cjs');

const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, BorderStyle, WidthType, ShadingType, VerticalAlign, TabStopType
} = docx;

const DARK = "1A1A1A";
const GRAY = "F2F1EE";
const borderThin = { style: BorderStyle.SINGLE, size: 4, color: "CCCCCC" };
const borderNone = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const cellBorders = { top: borderThin, bottom: borderThin, left: borderThin, right: borderThin };
const noBorders = { top: borderNone, bottom: borderNone, left: borderNone, right: borderNone };

function p(text, opts={}) {
  return new Paragraph({
    children: [new TextRun({ text, font:"Arial", size:opts.size||20, bold:opts.bold||false, color:opts.color||"000000", italics:opts.italic||false })],
    alignment: opts.align||AlignmentType.LEFT,
    spacing: { before:opts.before||0, after:opts.after||120 },
    indent: opts.indent ? {left:opts.indent} : undefined,
  });
}
function pM(runs, opts={}) {
  return new Paragraph({
    children: runs.map(r => new TextRun({ text:r.text, font:"Arial", size:r.size||opts.size||20, bold:r.bold||false, color:r.color||"000000" })),
    alignment: opts.align||AlignmentType.LEFT,
    spacing: { before:opts.before||0, after:opts.after||120 },
  });
}
function secTitle(text) {
  return new Paragraph({
    children: [new TextRun({ text, font:"Arial", size:22, bold:true, color:"FFFFFF" })],
    alignment: AlignmentType.LEFT,
    spacing: { before:200, after:100 },
    shading: { fill:DARK, type:ShadingType.CLEAR },
    indent: { left:120 },
  });
}
function hRow(cols, widths) {
  return new TableRow({ tableHeader:true, children: cols.map((c,i) => new TableCell({
    borders:cellBorders, width:{size:widths[i],type:WidthType.DXA},
    shading:{fill:DARK,type:ShadingType.CLEAR}, margins:{top:60,bottom:60,left:100,right:100},
    verticalAlign:VerticalAlign.CENTER,
    children:[new Paragraph({children:[new TextRun({text:c,font:"Arial",size:18,bold:true,color:"FFFFFF"})],alignment:AlignmentType.CENTER})]
  }))});
}
function dRow(cols, widths, aligns) {
  aligns = aligns||[];
  return new TableRow({ children: cols.map((c,i) => new TableCell({
    borders:cellBorders, width:{size:widths[i],type:WidthType.DXA},
    margins:{top:60,bottom:60,left:100,right:100},
    children:[new Paragraph({children:[new TextRun({text:c,font:"Arial",size:19})],alignment:aligns[i]||AlignmentType.LEFT})]
  }))});
}
function fmtNum(n) { return n.toLocaleString('fr-FR',{minimumFractionDigits:2,maximumFractionDigits:2}); }
function numWords(n) {
  n=Math.round(n); if(n===0) return 'zéro';
  const u=['','un','deux','trois','quatre','cinq','six','sept','huit','neuf','dix','onze','douze','treize','quatorze','quinze','seize','dix-sept','dix-huit','dix-neuf'];
  const d=['','','vingt','trente','quarante','cinquante','soixante','soixante','quatre-vingt','quatre-vingt'];
  let r='';
  if(n>=1000000){r+=numWords(Math.floor(n/1000000))+' million ';n%=1000000;}
  if(n>=1000){const m=Math.floor(n/1000);r+=(m===1?'mille':numWords(m)+' mille')+' ';n%=1000;}
  if(n>=100){const h=Math.floor(n/100);r+=(h===1?'cent':u[h]+' cent')+(n%100===0&&h>1?'s':'')+' ';n%=100;}
  if(n>0){if(n<20){r+=u[n];}else{const t=Math.floor(n/10),un=n%10;if(t===7||t===9)r+=d[t]+'-'+u[10+un];else r+=d[t]+(un===1&&t<8?'-et-un':(un>0?'-'+u[un]:(t===8?'s':'')));}}
  return r.trim();
}

function buildDoc(data) {
  let totalHT=0;
  data.lignes.forEach(l=>{ totalHT+=(parseFloat(l.qte)||0)*(parseFloat(l.pu)||0); });
  const totalTVA=totalHT*0.2, totalTTC=totalHT+totalTVA;
  const enLettres=numWords(Math.round(totalTTC))+' dirhams toutes taxes comprises';
  const cw=[3400,600,700,1000,700,1000];
  const kgRows=[
    ["Montants – Diagonales – Longerons – Socle à vis","100.53"],
    ["Plateau acier crochets soudés","49.80"],
    ["Plancher d'accès Alu-Bois","127.38"],
    ["Plinthe acier","70.58"],
    ["Manchon de départ – Echelle acier","177.81"],
    ["Roue","160.33"],
  ];
  const sigTable = new Table({ width:{size:10000,type:WidthType.DXA}, columnWidths:[5000,5000], rows:[new TableRow({children:[
    new TableCell({borders:noBorders,width:{size:5000,type:WidthType.DXA},children:[
      new Paragraph({children:[new TextRun({text:'Badr MAHROUG',font:"Arial",size:20,bold:true})],alignment:AlignmentType.CENTER}),
      new Paragraph({children:[new TextRun({text:'Directeur Commercial ECHAFIX',font:"Arial",size:18})],alignment:AlignmentType.CENTER}),
    ]}),
    new TableCell({borders:noBorders,width:{size:5000,type:WidthType.DXA},children:[
      new Paragraph({children:[new TextRun({text:'CLIENT',font:"Arial",size:20,bold:true})],alignment:AlignmentType.CENTER}),
      new Paragraph({children:[new TextRun({text:'Cachet et signature',font:"Arial",size:18})],alignment:AlignmentType.CENTER}),
    ]}),
  ]})]});
  const totTable=new Table({width:{size:7400,type:WidthType.DXA},columnWidths:[3700,3700],rows:[new TableRow({children:[
    new TableCell({borders:noBorders,width:{size:3700,type:WidthType.DXA},children:[
      new Paragraph({children:[new TextRun({text:"Arrêté le présent devis à la somme de",font:"Arial",size:20,bold:true})],spacing:{after:60}}),
      new Paragraph({children:[new TextRun({text:enLettres,font:"Arial",size:19,italics:true})],spacing:{after:0}}),
    ]}),
    new TableCell({borders:cellBorders,width:{size:3700,type:WidthType.DXA},shading:{fill:GRAY,type:ShadingType.CLEAR},margins:{top:60,bottom:60,left:100,right:100},children:[
      new Paragraph({children:[new TextRun({text:'TOTAL HT',font:"Arial",size:19,bold:true}),new TextRun({text:'\t'+fmtNum(totalHT),font:"Arial",size:19})],tabStops:[{type:TabStopType.RIGHT,position:3200}],spacing:{after:60}}),
      new Paragraph({children:[new TextRun({text:'TVA (20%)',font:"Arial",size:19,bold:true}),new TextRun({text:'\t'+fmtNum(totalTVA),font:"Arial",size:19})],tabStops:[{type:TabStopType.RIGHT,position:3200}],spacing:{after:60}}),
      new Paragraph({children:[new TextRun({text:'Montant NET TTC (MAD)',font:"Arial",size:19,bold:true}),new TextRun({text:'\t'+fmtNum(totalTTC),font:"Arial",size:22,bold:true})],tabStops:[{type:TabStopType.RIGHT,position:3200}],spacing:{after:0}}),
    ]}),
  ]})]});

  return new Document({
    styles:{default:{document:{run:{font:"Arial",size:20}}}},
    sections:[{properties:{page:{size:{width:11906,height:16838},margin:{top:900,right:900,bottom:900,left:900}}},
    children:[
      new Paragraph({children:[new TextRun({text:"CONTRAT DE LOCATION SIMPLE",font:"Arial",size:32,bold:true})],alignment:AlignmentType.CENTER,spacing:{before:200,after:400}}),
      pM([{text:'Société ',bold:false},{text:data.nom,bold:true,size:24}],{size:22,after:80}),
      p(''),
      pM([{text:'N° Contrat : ',bold:true},{text:data.num}],{after:60}),
      pM([{text:'Casablanca, le ',bold:false},{text:data.date}],{after:60}),
      pM([{text:'Chantier : ',bold:true},{text:data.chantier}],{after:200}),
      p('Monsieur,',{after:100}),
      p("À la suite de votre demande, nous avons le plaisir de vous indiquer ci-dessous, nos meilleures conditions de location simple de matériel.",{after:200}),
      secTitle('1- PARTIES :'),p(''),
      pM([{text:'1/ ECHAFIX SARL',bold:true},{text:', société dont le siège social est situé au 78 BD LA RESISTANCE RESIDENCE EL MARZOUKI 5EME ETAGE APPTN°68 CASABLANCA MAROC. Désormais, elle est désignée sous le nom de "ECHAFIX"'}],{after:120}),
      p("D'une part,",{after:120,indent:400}),
      pM([{text:'2/ '+data.nom,bold:true},{text:', société dont le siège social est situé '+data.adresse+'. Désormais, elle est désignée sous le nom de CLIENT.'}],{after:120}),
      p("D'autre part,",{after:200,indent:400}),
      secTitle('2- NATURE DU MATÉRIEL :'),p(''),
      p("Le matériel proposé est compatible pour une structure d'échafaudage de la marque COMABI.",{after:80}),
      p('La composition du matériel est détaillée dans le bon de livraison.',{after:120}),
      p('Non compris dans notre offre :',{italic:true,after:60}),
      p('- Cales en bois, planche et fournitures consommables',{indent:400,after:40}),
      p('- Tube et collier pour le reliage des travées',{indent:400,after:40}),
      p('- Filets et attaches',{indent:400,after:200}),
      secTitle('3- DEVIS LOCATION SIMPLE :'),p(''),
      pM([{text:'Le devis ci-dessous est en hors taxe et se rapporte aux solutions suivantes : ',bold:true}],{after:80}),
      pM([{text:data.objet,bold:true}],{after:80}),
      p('Conception en annexe du document.',{after:200}),
      p('DATE ET LIEU DE LIVRAISON :',{bold:true,after:60,indent:400}),
      p("- Date : Livré à la suite de la signature et cachet du contrat de location, envoi de la caution bancaire et paiement de la moitié à l'avance.",{indent:600,after:40}),
      p('- Lieu : '+data.chantier,{indent:600,after:120}),
      p("VALIDITE DE L'OFFRE : "+data.validite,{bold:true,after:200,indent:400}),
      new Table({width:{size:7400,type:WidthType.DXA},columnWidths:cw,rows:[hRow(['RÉFÉRENCE','QTÉ','U','PU HT','TVA','PT HT'],cw),...data.lignes.map(l=>{const pt=(parseFloat(l.qte)||0)*(parseFloat(l.pu)||0);return dRow([l.designation,String(l.qte),l.unite,fmtNum(parseFloat(l.pu)||0),'20%',fmtNum(pt)],cw,[AlignmentType.LEFT,AlignmentType.CENTER,AlignmentType.CENTER,AlignmentType.RIGHT,AlignmentType.CENTER,AlignmentType.RIGHT]);})]}),
      p(''),totTable,p(''),
      p("Nous vous prions de joindre à votre bon de commande, une copie du présent contrat et de nos conditions générales, avec cachet et signature sur chaque page.",{after:200}),
      p('CONDITIONS DE PAIEMENT :',{bold:true,after:80}),
      p('- La durée de location commence à la réception du matériel par le client.',{indent:300,after:40}),
      p('- La facture sera émise à la fin de chaque mois, selon le nombre de jours de location durant ce mois.',{indent:300,after:40}),
      p('- Une avance du premier mois est réglée à la livraison.',{indent:300,after:40}),
      p("- Les factures doivent être payées 30 jours début de mois après leur dépôt au bureau d'ordre du client.",{indent:300,after:200}),
      p('PROLONGATION AUTOMATIQUE ET FACTURATION :',{bold:true,after:80}),
      p("Tout dépassement de la durée de location initialement convenue entraînera de plein droit une prolongation automatique de la location, sans qu'il soit nécessaire d'établir un nouveau contrat ou avenant.",{after:80}),
      p("La période supplémentaire sera facturée sur la base du tarif en vigueur, jusqu'à restitution complète du matériel.",{after:200}),
      p("GARANTIE MATERIEL : Le client peut louer le matériel avec un dépôt de caution d'une valeur de "+data.caution+" dhs qui lui sera rendue après restitution du matériel et le règlement d'éventuelles pertes ou dégradations. En cas de perte ou de dommage, ECHAFIX facturera le client, et celui-ci devra régler la facture immédiatement par virement bancaire.",{after:200}),
      secTitle('4- CONSIGNES PARTICULIERES :'),p(''),
      p('- Les montages, les démontages, les transports, et les ancrages ne sont pas inclus dans notre prix de location simple.',{indent:300,after:60}),
      p('- Les produits livrés seront « identifiés » dans un bon de livraison qui doit être signé et cacheté par le client.',{indent:300,after:60}),
      p('- Le matériel « identifié » est fourni par ECHAFIX avec sa notice.',{indent:300,after:60}),
      p('- Nous ne pourrons accepter au retour que le matériel « identifié » propre et en bon état de fonctionnement.',{indent:300,after:60}),
      p("- Le personnel affecté aux travaux de montage et de démontage d'échafaudage doit être formé.",{indent:300,after:200}),
      secTitle('5- RESPONSABILITE :'),p(''),
      p("Il est expressément convenu entre les parties que le CLIENT assurera toutes les responsabilités relatives à l'utilisation et à la garde du matériel loué.",{after:200}),
      secTitle('6- Retour du matériel DEPOT :'),p(''),
      p('- La location prend effet le jour de la réception du matériel par le CLIENT, elle prend fin le jour de la réception du matériel à notre dépôt.',{indent:300,after:60}),
      p('- Le CLIENT est tenu de nous prévenir 48h avant le retour du matériel loué. Le retour doit être effectué entre 9h et 15h.',{indent:300,after:60}),
      p('- A chaque retour partiel ou global, le CLIENT nous communique un bon de livraison retour, faute de quoi le comptage ECHAFIX fera foi.',{indent:300,after:60}),
      p('- Le matériel rendu par le CLIENT devra être rangé par article.',{indent:300,after:60}),
      p("- L'inventaire des retours sera effectué par ECHAFIX le même jour du déchargement. Un bon d'inventaire sera alors établi.",{indent:300,after:60}),
      p('- Tout matériel rendu nécessitant un nettoyage entraînera une facturation entre 1 et 5 dhs HT/KG selon état.',{indent:300,after:60}),
      p('- Les produits rendus cassés ou hors service seront conservés 15 jours et feront objet de facturation.',{indent:300,after:60}),
      p('- Les composants manquants ou inutilisables seront facturés au KG selon la catégorie du produit.',{indent:300,after:200}),
      p("Restant à votre entière disposition pour tout renseignement complémentaire, veuillez agréer, Monsieur, l'expression de nos salutations distinguées.",{after:400}),
      sigTable,
      new Paragraph({children:[],pageBreakBefore:true}),
      new Paragraph({children:[new TextRun({text:"CONDITIONS GÉNÉRALES DE VENTE",font:"Arial",size:28,bold:true})],alignment:AlignmentType.CENTER,spacing:{before:200,after:400}}),
      secTitle('ARTICLE 1 • DISPOSITIONS GÉNÉRALES'),p(''),
      p("Toute remise de commande implique de la part du CLIENT acceptation sans réserve des présentes conditions. En aucun cas, ECHAFIX ne peut être tenue pour responsable en cas d'accidents de personnes ou de dégâts matériels résultant de l'emploi de ses produits dans des conditions différentes de celles prévues. En matière de location, le client a durant toute la location la garde de l'échafaudage et est responsable de son entretien.",{after:200}),
      secTitle('ARTICLE 2 • PRIX AU KG HT DES COMPOSANTS MANQUANTS OU INUTILISABLES'),p(''),
      new Table({width:{size:7400,type:WidthType.DXA},columnWidths:[5400,2000],rows:[hRow(['Catégorie (voir catalogue COMABI)','Prix au KG HT'],[5400,2000]),...kgRows.map(r=>dRow([r[0],r[1]],[5400,2000],[AlignmentType.LEFT,AlignmentType.CENTER]))]}),
      p(''),
      secTitle("ARTICLE 3 - LOCATION SIMPLE DE MATERIELS D'ECHAFAUDAGES"),p(''),
      p("La date de départ de location est celle de l'enlèvement du matériel au magasin de ECHAFIX. La date de fin est celle du retour. Tout matériel perdu ou détérioré sera facturé au prix du kg (article 2). Le matériel reste propriété de ECHAFIX et ne peut être vendu, sous-loué ni prêté.",{after:200}),
      secTitle('ARTICLE 4 • PRIX ET FACTURATION'),p(''),
      p("Les prix facturés sont ceux du tarif mentionné dans le contrat de location. ECHAFIX se réserve le droit de suspendre les commandes en cas de défaut de paiement.",{after:200}),
      secTitle('ARTICLE 5 • GARANTIE'),p(''),
      p("Les marchandises sont garanties contre les défauts de fabrication pour 10 ans. La garantie se limite à la réparation ou au remplacement des articles défectueux.",{after:200}),
      secTitle('ARTICLE 6 • RÉSERVE DE PROPRIÉTÉ'),p(''),
      p("Durant toute la période de location, ECHAFIX reste propriétaire des biens loués. Le transfert de propriété ne s'opère qu'après encaissement complet du prix de rachat convenu.",{after:200}),
      secTitle('ARTICLE 7 • LOI APPLICABLE ET CONTESTATIONS'),p(''),
      p("Le présent contrat est exclusivement régi par la loi marocaine. Toute contestation est de la seule compétence des tribunaux marocains.",{after:200}),
      secTitle('ARTICLE 8 • MODÈLES'),p(''),
      p("Les renseignements donnés par nos catalogues et tarifs ne sont qu'indicatifs. Nous nous réservons le droit d'apporter toutes modifications à nos produits. La plupart de nos modèles sont couverts par des brevets.",{after:400}),
      sigTable,
    ]}]
  });
}

const HTML = `<!DOCTYPE html>
<html lang="fr">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>ECHAFIX — Générateur de contrat</title>
<style>
*{box-sizing:border-box;margin:0;padding:0}
body{font-family:'Segoe UI',Arial,sans-serif;background:#f5f4f0;color:#1a1a1a;min-height:100vh}
header{background:#1a1a1a;color:#fff;padding:14px 28px}
header h1{font-size:16px;font-weight:600}
header p{font-size:12px;color:#999;margin-top:2px}
.wrap{max-width:820px;margin:0 auto;padding:28px 16px 60px}
.card{background:#fff;border:1px solid #e5e3de;border-radius:10px;padding:22px;margin-bottom:18px}
.ctitle{font-size:12px;font-weight:700;color:#666;text-transform:uppercase;letter-spacing:.06em;margin-bottom:14px;display:flex;align-items:center;gap:8px}
.num{background:#1a1a1a;color:#fff;border-radius:50%;width:20px;height:20px;display:inline-flex;align-items:center;justify-content:center;font-size:10px;flex-shrink:0}
.g2{display:grid;grid-template-columns:1fr 1fr;gap:12px}
.full{grid-column:1/-1}
.f{display:flex;flex-direction:column;gap:4px}
label{font-size:10px;font-weight:700;color:#999;text-transform:uppercase;letter-spacing:.05em}
input{font-size:13px;padding:7px 10px;border:1px solid #ddd;border-radius:6px;background:#fafaf8;color:#1a1a1a;width:100%}
input:focus{outline:none;border-color:#1a1a1a;background:#fff}
.lh{display:grid;grid-template-columns:3fr 60px 70px 90px 90px 30px;gap:6px;padding:0 0 4px}
.lh span{font-size:10px;font-weight:700;color:#bbb;text-transform:uppercase}
.lr{display:grid;grid-template-columns:3fr 60px 70px 90px 90px 30px;gap:6px;align-items:center;margin-bottom:6px}
.lr input{font-size:12px;padding:5px 7px}
.pt{font-size:12px;color:#555;text-align:right;padding:5px 7px;background:#f5f4f0;border-radius:5px;border:1px solid transparent}
.del{background:none;border:none;color:#ccc;cursor:pointer;font-size:17px;padding:2px;border-radius:4px}
.del:hover{color:#e53935;background:#fef2f2}
.badd{background:none;border:1px dashed #ccc;border-radius:6px;color:#888;font-size:12px;cursor:pointer;padding:6px;width:100%;margin-top:4px}
.badd:hover{border-color:#1a1a1a;color:#1a1a1a}
.tots{display:grid;grid-template-columns:1fr 1fr 1fr;gap:8px;margin-top:14px}
.tb{background:#f5f4f0;border-radius:7px;padding:9px 12px}
.tb .l{font-size:10px;color:#888;font-weight:700;text-transform:uppercase}
.tb .v{font-size:17px;font-weight:700;margin-top:2px}
.tb.ttc .v{color:#0066cc}
.bgen{background:#1a1a1a;color:#fff;border:none;border-radius:8px;font-size:15px;font-weight:600;padding:13px;cursor:pointer;width:100%;transition:background .15s}
.bgen:hover{background:#333}
.bgen:disabled{background:#999;cursor:not-allowed}
.st{text-align:center;font-size:13px;margin-top:8px;min-height:18px;color:#888}
.ok{color:#2e7d32;font-weight:600}
.err{color:#c62828}
.note{font-size:11px;color:#bbb;text-align:center;margin-top:6px}
@media(max-width:560px){.g2{grid-template-columns:1fr}.full{grid-column:1}.lh,.lr{grid-template-columns:2fr 50px 55px 28px}.lh span:nth-child(4),.lh span:nth-child(5),.lr .pt{display:none}}
</style>
</head>
<body>
<header><h1>ECHAFIX SARL</h1><p>Générateur de contrat de location</p></header>
<div class="wrap">
<div class="card">
  <div class="ctitle"><span class="num">1</span>Informations client</div>
  <div class="g2">
    <div class="f"><label>Raison sociale client</label><input id="cNom" placeholder="ex: AIRMETIC"></div>
    <div class="f"><label>N° contrat</label><input id="cNum" placeholder="ex: 000109"></div>
    <div class="f full"><label>Adresse complète client</label><input id="cAdr" placeholder="ZI SAPINO NOUACEUR LOT N 198, CASABLANCA, MAROC"></div>
    <div class="f"><label>Lieu du chantier</label><input id="cChantier" placeholder="ex: Rabat"></div>
    <div class="f"><label>Date du contrat</label><input id="cDate"></div>
    <div class="f full"><label>Objet du contrat</label><input id="cObjet" placeholder="Location d'une solution d'échafaudage"></div>
  </div>
</div>
<div class="card">
  <div class="ctitle"><span class="num">2</span>Lignes du devis</div>
  <div class="lh"><span>Désignation</span><span>Qté</span><span>Unité</span><span>PU HT</span><span>PT HT</span><span></span></div>
  <div id="lc"></div>
  <button class="badd" onclick="addL()">+ Ajouter une ligne</button>
  <div class="tots">
    <div class="tb"><div class="l">Total HT</div><div class="v" id="tHT">0,00</div></div>
    <div class="tb"><div class="l">TVA 20%</div><div class="v" id="tTVA">0,00</div></div>
    <div class="tb ttc"><div class="l">Total TTC</div><div class="v" id="tTTC">0,00</div></div>
  </div>
</div>
<div class="card">
  <div class="ctitle"><span class="num">3</span>Conditions</div>
  <div class="g2">
    <div class="f"><label>Montant caution (dhs)</label><input id="cCaution" value="20 000,00"></div>
    <div class="f"><label>Validité de l'offre</label><input id="cValidite" value="1 mois"></div>
  </div>
</div>
<div class="card">
  <div class="ctitle"><span class="num">4</span>Générer le contrat</div>
  <button class="bgen" id="gb" onclick="generer()">⬇ Télécharger le contrat Word (.docx)</button>
  <div class="st" id="st"></div>
  <div class="note">Le fichier est généré sur ce serveur local — aucune donnée n'est envoyée sur internet.</div>
</div>
</div>
<script>
let lignes=[];
document.getElementById('cDate').value=new Date().toLocaleDateString('fr-FR');
function fmt(n){return n.toLocaleString('fr-FR',{minimumFractionDigits:2,maximumFractionDigits:2});}
function recalc(){
  let ht=0;lignes.forEach(l=>{ht+=(parseFloat(l.q)||0)*(parseFloat(l.p)||0);});
  document.getElementById('tHT').textContent=fmt(ht);
  document.getElementById('tTVA').textContent=fmt(ht*.2);
  document.getElementById('tTTC').textContent=fmt(ht*1.2);
  lignes.forEach((_,i)=>{const el=document.getElementById('pt'+i);if(el)el.textContent=fmt((parseFloat(lignes[i].q)||0)*(parseFloat(lignes[i].p)||0));});
}
function render(){
  const c=document.getElementById('lc');c.innerHTML='';
  lignes.forEach((l,i)=>{
    const d=document.createElement('div');d.className='lr';
    d.innerHTML='<input value="'+l.d+'" placeholder="Désignation" oninput="lignes['+i+'].d=this.value">'+
      '<input value="'+l.q+'" oninput="lignes['+i+'].q=this.value;recalc()" style="text-align:right">'+
      '<input value="'+l.u+'" placeholder="j/U/Mois" oninput="lignes['+i+'].u=this.value">'+
      '<input value="'+l.p+'" oninput="lignes['+i+'].p=this.value.replace(/,/g,\'.\');recalc()" style="text-align:right">'+
      '<div class="pt" id="pt'+i+'">0,00</div>'+
      '<button class="del" onclick="removeL('+i+')">×</button>';
    c.appendChild(d);
  });recalc();
}
function addL(d='',q='1',u='j',p=''){lignes.push({d,q,u,p});render();}
function removeL(i){lignes.splice(i,1);render();}
addL('Location Echafaudage en Acier','15','j','340');
addL('Transport','2','U','800');
async function generer(){
  const gb=document.getElementById('gb'),st=document.getElementById('st');
  const nom=document.getElementById('cNom').value.trim();
  if(!nom){st.textContent='Veuillez saisir le nom du client.';st.className='st err';return;}
  gb.disabled=true;st.textContent='Génération en cours...';st.className='st';
  const body={
    nom,adresse:document.getElementById('cAdr').value.trim(),
    num:document.getElementById('cNum').value.trim()||'000001',
    date:document.getElementById('cDate').value.trim(),
    chantier:document.getElementById('cChantier').value.trim(),
    objet:document.getElementById('cObjet').value.trim(),
    caution:document.getElementById('cCaution').value.trim(),
    validite:document.getElementById('cValidite').value.trim(),
    lignes:lignes.map(l=>({designation:l.d,qte:l.q,unite:l.u,pu:l.p}))
  };
  try{
    const r=await fetch('/generer',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(body)});
    if(!r.ok)throw new Error(await r.text());
    const blob=await r.blob();
    const url=URL.createObjectURL(blob);
    const a=document.createElement('a');a.href=url;
    a.download='CONTRAT_ECHAFIX_'+nom.replace(/\\s+/g,'_')+'_'+body.num+'.docx';
    a.click();URL.revokeObjectURL(url);
    st.textContent='✓ Contrat téléchargé avec succès !';st.className='st ok';
  }catch(e){st.textContent='Erreur : '+e.message;st.className='st err';}
  gb.disabled=false;
}
</script>
</body></html>`;

const server = http.createServer(async (req, res) => {
  if (req.method === 'GET' && req.url === '/') {
    res.writeHead(200, {'Content-Type': 'text/html; charset=utf-8'});
    res.end(HTML);
  } else if (req.method === 'POST' && req.url === '/generer') {
    let body = '';
    req.on('data', c => body += c);
    req.on('end', async () => {
      try {
        const data = JSON.parse(body);
        const doc = buildDoc(data);
        const buf = await Packer.toBuffer(doc);
        res.writeHead(200, {
          'Content-Type': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
          'Content-Disposition': 'attachment; filename="contrat.docx"',
          'Content-Length': buf.length
        });
        res.end(buf);
      } catch(e) {
        res.writeHead(500, {'Content-Type': 'text/plain'});
        res.end('Erreur: ' + e.message);
      }
    });
  } else {
    res.writeHead(404); res.end();
  }
});

server.listen(process.env.PORT || 3456, '0.0.0.0', () => {
  console.log('Serveur ECHAFIX démarré sur http://localhost:3456');
});
