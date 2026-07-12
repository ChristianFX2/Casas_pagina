import fs from "node:fs/promises";
import path from "node:path";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const outputDir = path.resolve("outputs/cumpleanos_60_lima");
await fs.mkdir(outputDir, { recursive: true });

const people = 10;
const targetTotal = 1000;
const researchedOn = "2026-07-11";

const rows = [
  [1,"La Casona Blanca - Residencia completa","Pachacámac",10,4,6,4,4.97,143,"Sí; filtro piscina","Sí; filtro mascotas","Confirmada: 18 al 19 de julio","Mejor relación precio/reseñas; residencia completa con cuatro dormitorios y cuatro baños.","Confirmar hora exacta de salida y reglas para la mascota antes de pagar.","Alta","https://www.airbnb.com.pe/rooms/1205285256460526104?adults=10&check_in=2026-07-18&check_out=2026-07-19&pets=1&amenities%5B%5D=7",750],
  [2,"Hermosa Casa de Campo en Cieneguilla","Cieneguilla",10,4,7,4,5.00,9,"Sí; filtro piscina","Sí; filtro mascotas","Confirmada: 18 al 19 de julio","Precio dentro de meta, cuatro habitaciones y calificación perfecta.","Tiene pocas reseñas comparada con otras; confirmar política de ruido.","Alta","https://www.airbnb.com.pe/rooms/1657578300705964695?adults=10&check_in=2026-07-18&check_out=2026-07-19&pets=1&amenities%5B%5D=7",944],
  [3,"Nomada Lodge & Wellness","Cieneguilla",10,4,10,2,4.94,16,"Sí; filtro piscina","Sí; filtro mascotas","Confirmada: 18 al 19 de julio","Coincide exactamente con el presupuesto y tiene diez camas.","Solo dos baños; confirmar si la piscina es privada y reglas de mascotas.","Alta","https://www.airbnb.com.pe/rooms/1289229862530180297?adults=10&check_in=2026-07-18&check_out=2026-07-19&pets=1&amenities%5B%5D=7",1000],
  [4,"Casa de campo en Condominio de Cieneguilla","Pachacámac",10,4,10,3,4.77,43,"Sí; filtro piscina","Sí; filtro mascotas","Confirmada: 18 al 19 de julio","Muy económica para el grupo y con diez camas.","Revisar fotos y comentarios recientes; confirmar privacidad de piscina.","Alta","https://www.airbnb.com.pe/rooms/1156103795990959362?adults=10&check_in=2026-07-18&check_out=2026-07-19&pets=1&amenities%5B%5D=7",798],
  [5,"Casa de Campo en Cieneguilla - 3 dormitorios","Cieneguilla",10,3,10,2.5,4.52,42,"Sí; filtro piscina","Sí; filtro mascotas","Confirmada: 18 al 19 de julio","Diez camas y precio por debajo del presupuesto.","Calificación más baja del grupo; revisar especialmente limpieza y mantenimiento.","Media","https://www.airbnb.com.pe/rooms/625451876392911896?adults=10&check_in=2026-07-18&check_out=2026-07-19&pets=1&amenities%5B%5D=7",900],
  [6,"Casa de campo con gran jardín y piscina","Pachacámac",10,4,8,4,4.87,30,"Sí; piscina declarada","Sí; filtro mascotas","Confirmada: 18 al 19 de julio","Jardín grande, cuatro baños y precio casi exacto a la meta.","Queda S/20 sobre el presupuesto; confirmar cuántas mascotas admite.","Alta","https://www.airbnb.com.pe/rooms/1343713267541660184?adults=10&check_in=2026-07-18&check_out=2026-07-19&pets=1&amenities%5B%5D=7",1020],
  [7,"Casa de Campo YoSolRío","Cieneguilla",10,5,15,3,4.94,95,"Sí; filtro piscina","Sí; filtro mascotas","Confirmada: 18 al 19 de julio","Muchas camas, buenas reseñas y apenas S/50 sobre el objetivo.","Confirmar si hay cargos adicionales por más de una mascota.","Alta","https://www.airbnb.com.pe/rooms/986493255507146830?adults=10&check_in=2026-07-18&check_out=2026-07-19&pets=1&amenities%5B%5D=7",1050],
  [8,"Cómoda casa con piscina privada, condominio seguro","Cieneguilla",10,4,11,4,4.94,62,"Sí; piscina privada","Sí; filtro mascotas","Confirmada: 18 al 19 de julio","Piscina privada, condominio seguro y once camas.","S/60 sobre la meta; revisar reglas del condominio y música.","Alta","https://www.airbnb.com.pe/rooms/1044268184250091061?adults=10&check_in=2026-07-18&check_out=2026-07-19&pets=1&amenities%5B%5D=7",1060],
  [9,"El refugio de Benjamín","Cieneguilla",10,5,11,3.5,4.92,37,"Sí; filtro piscina","Sí; filtro mascotas","Confirmada: 18 al 19 de julio","Cinco habitaciones, once camas y descuento visible para esa noche.","Confirmar condiciones del descuento y política de cancelación.","Media","https://www.airbnb.com.pe/rooms/1123953945457039477?adults=10&check_in=2026-07-18&check_out=2026-07-19&pets=1&amenities%5B%5D=7",1060],
  [10,"Casa Oasis","Cieneguilla",10,5,15,4,4.92,26,"Sí; filtro piscina","Sí; filtro mascotas","Confirmada: 18 al 19 de julio","Amplia: cinco habitaciones, quince camas y cuatro baños.","S/80 sobre presupuesto; confirmar tamaño y número de mascotas.","Media","https://www.airbnb.com.pe/rooms/770425601817543336?adults=10&check_in=2026-07-18&check_out=2026-07-19&pets=1&amenities%5B%5D=7",1080],
];

const wb = Workbook.create();
wb.comments.setSelf({ displayName: "User" });
const summary = wb.worksheets.add("Resumen");
const options = wb.worksheets.add("Opciones");
const web = wb.worksheets.add("Para_Web");
const sources = wb.worksheets.add("Fuentes");
for (const s of [summary, options, web, sources]) s.showGridLines = false;

summary.getRange("A1:H1").merge();
summary.getRange("A1").values = [["Alojamientos con piscina y pet friendly en Lima"]];
summary.getRange("A2:H2").merge();
summary.getRange("A2").values = [[`Fechas verificadas: ingreso 18/07/2026 y salida 19/07/2026. ${people} personas, 1 mascota, piscina, 1 sola noche.`]];
summary.getRange("A4:B9").values = [["Personas",people],["Noches",1],["Presupuesto total",targetTotal],["Meta por persona",100],["Opciones verificadas",rows.length],["Tarifas visibles",10]];
summary.getRange("D4:H4").values = [["Contactar primero","Zona","Precio total","Motivo","Link"]];
summary.getRange("D5:H7").values = rows.slice(0,3).map(r=>[r[1],r[2],r[16],r[12],r[15]]);
summary.getRange("F5:F7").format.numberFormat='"S/ "#,##0';
summary.getRange("A12:H12").merge(); summary.getRange("A12").values=[["Cómo usar este archivo"]];
for (const rowNum of [13,14,15,16]) summary.getRange(`B${rowNum}:H${rowNum}`).merge();
summary.getRange("A13:B16").values = [
  ["1","Abre cada link, coloca la fecha real y revisa el total con limpieza e impuestos."],
  ["2","Escribe ese total en la columna Cotización total de la hoja Opciones."],
  ["3","El costo por persona y el encaje con S/ 1,000 se calculan automáticamente."],
  ["4","Confirma por mensaje: una noche, 10 personas, cantidad/tamaño de mascotas y uso de piscina."],
];

const headers=["Rank","Nombre","Zona","Capacidad","Dormitorios","Camas","Baños","Rating","Reseñas","Piscina","Pet friendly","Una noche","Lo mejor","Alerta","Prioridad","URL","Cotización total","Costo/persona","Encaje S/1000","Estado contacto"];
options.getRange("A1:T1").values=[headers];
options.getRange(`A2:Q${rows.length+1}`).values=rows;
options.getRange("R2").formulas=[["=IF(Q2=\"\",\"\",Q2/'Resumen'!$B$4)"]]; options.getRange(`R2:R${rows.length+1}`).fillDown();
options.getRange("S2").formulas=[["=IF(Q2=\"\",\"Por cotizar\",IF(Q2<='Resumen'!$B$6,\"Dentro\",\"Sobre presupuesto\"))"]]; options.getRange(`S2:S${rows.length+1}`).fillDown();
options.getRange(`T2:T${rows.length+1}`).values=rows.map(()=>["Pendiente"]);
const table=options.tables.add(`A1:T${rows.length+1}`,true,"OpcionesPetPool"); table.style="TableStyleMedium2"; table.showFilterButton=true;
options.freezePanes.freezeRows(1);
options.getRange(`Q2:Q${rows.length+1}`).format.fill="#FFF7D6";
options.getRange(`Q2:R${rows.length+1}`).format.numberFormat='"S/ "#,##0';
options.getRange(`O2:O${rows.length+1}`).dataValidation={rule:{type:"list",values:["Alta","Media","Baja"]}};
options.getRange(`T2:T${rows.length+1}`).dataValidation={rule:{type:"list",values:["Pendiente","Contactado","Cotizado","Descartado","Finalista"]}};

const webHeaders=["slug","titulo","zona","capacidad","precio_total","precio_persona","piscina","pet_friendly","una_noche","rating","resenas","descripcion","alerta","prioridad","url"];
web.getRange("A1:O1").values=[webHeaders];
web.getRange(`A2:O${rows.length+1}`).values=rows.map(r=>[r[1].toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g,"").replace(/[^a-z0-9]+/g,"-").replace(/(^-|-$)/g,""),r[1],r[2],r[3],r[16],r[16]/people,r[9],r[10],r[11],r[7],r[8],r[12],r[13],r[14],r[15]]);
const wt=web.tables.add(`A1:O${rows.length+1}`,true,"OpcionesWeb"); wt.style="TableStyleMedium4"; wt.showFilterButton=true; web.freezePanes.freezeRows(1);
web.getRange(`E2:F${rows.length+1}`).format.numberFormat='"S/ "#,##0';

sources.getRange("A1:D1").values=[["Alojamiento","URL","Dato validado","Nota"]];
sources.getRange(`A2:D${rows.length+2}`).values=[...rows.map(r=>[r[1],r[15],"Resultado con 10 huéspedes, 1 mascota, piscina y fechas 18-19/07/2026","Precio total mostrado por Airbnb para 1 noche; sujeto a cambios hasta reservar"]),["Búsqueda filtrada Cieneguilla","https://www.airbnb.com.pe/s/Cieneguilla--Peru/homes?checkin=2026-07-18&checkout=2026-07-19&adults=10&pets=1&amenities%5B%5D=7","Consulta general con filtros exactos","La disponibilidad y el precio pueden cambiar"]];
const st=sources.tables.add(`A1:D${rows.length+2}`,true,"FuentesPetPool"); st.style="TableStyleMedium9"; st.showFilterButton=true; sources.freezePanes.freezeRows(1);

for (const s of [summary,options,web,sources]) { s.getUsedRange().format.font={name:"Aptos",size:10,color:"#1F2937"}; s.getUsedRange().format.wrapText=true; s.getUsedRange().format.autofitColumns(); s.getUsedRange().format.autofitRows(); }
summary.getRange("A1:H1").format={fill:"#175C4C",font:{bold:true,color:"#FFFFFF",size:16}};
summary.getRange("A2:H2").format={fill:"#E7F3EF",font:{italic:true,color:"#334155"}};
summary.getRange("A4:B9").format={fill:"#F8FAFC",borders:{preset:"all",style:"thin",color:"#CBD5E1"}};
summary.getRange("A4:A9").format.font={bold:true}; summary.getRange("B6:B7").format.numberFormat='"S/ "#,##0';
summary.getRange("D4:H4").format={fill:"#175C4C",font:{bold:true,color:"#FFFFFF"}};
summary.getRange("D5:H7").format={fill:"#F0FDF4",borders:{preset:"all",style:"thin",color:"#BBF7D0"}};
summary.getRange("A12:H12").format={fill:"#FEF3C7",font:{bold:true,color:"#92400E"}};
options.getRange("A1:T1").format={fill:"#1F4E79",font:{bold:true,color:"#FFFFFF"}};
web.getRange("A1:O1").format={fill:"#0F766E",font:{bold:true,color:"#FFFFFF"}};
sources.getRange("A1:D1").format={fill:"#334155",font:{bold:true,color:"#FFFFFF"}};
options.getRange("B:B").format.columnWidth=36; options.getRange("J:N").format.columnWidth=34; options.getRange("P:P").format.columnWidth=56; options.getRange(`A2:T${rows.length+1}`).format.rowHeight=52;
web.getRange("A:B").format.columnWidth=36; web.getRange("L:M").format.columnWidth=48; web.getRange("O:O").format.columnWidth=56; web.getRange(`A2:O${rows.length+1}`).format.rowHeight=44;
sources.getRange("A:A").format.columnWidth=38; sources.getRange("B:B").format.columnWidth=62; sources.getRange("C:D").format.columnWidth=42; sources.getRange(`A2:D${rows.length+2}`).format.rowHeight=38;
summary.getRange("A:H").format.columnWidth=22; summary.getRange("D:D").format.columnWidth=38; summary.getRange("G:G").format.columnWidth=52; summary.getRange("H:H").format.columnWidth=58;

wb.comments.addThread({cell:options.getRange("Q1")},"Ingresa aquí el total que muestre la plataforma para la fecha exacta, 10 personas, una noche y las mascotas incluidas.");
const check=await wb.inspect({kind:"table",range:"Opciones!A1:T11",include:"values,formulas",tableMaxRows:12,tableMaxCols:20,maxChars:5000}); console.log(check.ndjson);
const errors=await wb.inspect({kind:"match",searchTerm:"#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",options:{useRegex:true,maxResults:100},summary:"formula error scan",maxChars:2000}); console.log(errors.ndjson);
for (const sheetName of ["Resumen","Opciones","Para_Web","Fuentes"]) { const preview=await wb.render({sheetName,autoCrop:"all",scale:1,format:"png"}); await fs.writeFile(path.join(outputDir,`${sheetName}.png`),new Uint8Array(await preview.arrayBuffer())); }
const xlsx=await SpreadsheetFile.exportXlsx(wb);
const outputPath=path.join(outputDir,"opciones_1_noche_petfriendly_piscina_lima.xlsx"); await xlsx.save(outputPath); console.log(outputPath);
