/**
 * Fórmulas de las columnas automáticas (grises). Todas por fila: funcionan con ordenar, filtrar e insertar filas.
 * Se construyen con las letras REALES de las cabeceras (letras_), así que insertar una columna no las rompe al reparar.
 * Named ranges usados: IVA, DIAS_AVISO_REEMB (apuntan a la pestaña Config).
 */

const FORMULAS = {
  'Albaranes': {
    // CHOOSE con la lista fija en vez de TEXT(fecha,"mmm"): TEXT depende del idioma de la hoja y en español da "sept." para septiembre.
    'Mes': r => { const a = letras_(HOJA.ALB); return `=IF(${a['Fecha albarán']}${r}="","",CHOOSE(MONTH(${a['Fecha albarán']}${r}),"ene","feb","mar","abr","may","jun","jul","ago","sep","oct","nov","dic"))`; },
    'Quincena': r => { const a = letras_(HOJA.ALB); return `=IF(${a['Fecha albarán']}${r}="","",IF(DAY(${a['Fecha albarán']}${r})<=15,1,2))`; },
    // Una solicitud (precio pedido, sin comprar) no es un gasto: 0.
    'Precio - abonos': r => {
      const a = letras_(HOJA.ALB), p = letras_(HOJA.PIEZAS);
      const suma = `SUMIFS(Piezas!$${p['Precio con IVA']}:$${p['Precio con IVA']},Piezas!$${p['Nº albarán']}:$${p['Nº albarán']},${a['Nº albarán']}${r},Piezas!$${p['Reembolso']}:$${p['Reembolso']},TRUE)`;
      return `=IF(${a['Precio con IVA']}${r}="","",IF(${a['Tipo']}${r}="${TIPO.SOLICITUD}",0,${a['Precio con IVA']}${r}-IF(${a['Nº albarán']}${r}="",0,${suma})))`;
    },
    'Coche': r => {
      const a = letras_(HOJA.ALB), c = letras_(HOJA.COCHES);
      return `=IF(${a['Matrícula']}${r}="","",IFERROR(VLOOKUP(${a['Matrícula']}${r},Coches!$A:$C,${indice_(HOJA.COCHES, 'Coche')},FALSE),"⚠ Matrícula no está en Coches"))`;
    },
    'Cliente': r => {
      const a = letras_(HOJA.ALB);
      return `=IF(${a['Matrícula']}${r}="","",IFERROR(VLOOKUP(${a['Matrícula']}${r},Coches!$A:$C,${indice_(HOJA.COCHES, 'Cliente')},FALSE),""))`;
    },
    'Avisos': r => {
      const a = letras_(HOJA.ALB), t = letras_(HOJA.TRAB), c = letras_(HOJA.COCHES);
      const E = `${a['Nº albarán']}${r}`, F = `${a['Nº trabajo']}${r}`, G = `${a['Matrícula']}${r}`, H = `${a['Precio con IVA']}${r}`;
      const fila = `MATCH(${F},Trabajos!$${t['Nº trabajo']}:$${t['Nº trabajo']},0)`;
      const idx = h => `INDEX(Trabajos!$${t[h]}:$${t[h]},${fila})`;
      return `=IF(AND(${G}="",${H}="",${E}=""),"",` +
        `IF(${H}="","⚠ Falta el precio",` +
        `IF(${G}="","⚠ Falta la matrícula",` +
        `IF(COUNTIF(Coches!$${c['Matrícula']}:$${c['Matrícula']},${G})=0,"⚠ La matrícula no está en Coches",` +
        `IF(${F}="","⚠ Sin nº de trabajo",` +
        `IF(COUNTIF(Trabajos!$${t['Nº trabajo']}:$${t['Nº trabajo']},${F})=0,"⚠ El trabajo "&${F}&" no existe",` +
        `IF(${idx('Matrícula')}<>${G},"⚠ El trabajo "&${F}&" es de otra matrícula",` +
        `IF(AND(${E}<>"",COUNTIF($${a['Nº albarán']}:$${a['Nº albarán']},${E})>1),"⚠ Nº de albarán duplicado",""))))))))`;
    },
  },

  'Trabajos': {
    'Coche': r => { const t = letras_(HOJA.TRAB); return `=IF(${t['Matrícula']}${r}="","",IFERROR(VLOOKUP(${t['Matrícula']}${r},Coches!$A:$C,${indice_(HOJA.COCHES, 'Coche')},FALSE),"⚠ Matrícula no está en Coches"))`; },
    'Cliente': r => { const t = letras_(HOJA.TRAB); return `=IF(${t['Matrícula']}${r}="","",IFERROR(VLOOKUP(${t['Matrícula']}${r},Coches!$A:$C,${indice_(HOJA.COCHES, 'Cliente')},FALSE),""))`; },
    'Recambios': r => {
      const t = letras_(HOJA.TRAB), a = letras_(HOJA.ALB);
      return `=IF(${t['Nº trabajo']}${r}="","",SUMIFS(Albaranes!$${a['Precio con IVA']}:$${a['Precio con IVA']},Albaranes!$${a['Nº trabajo']}:$${a['Nº trabajo']},${t['Nº trabajo']}${r},Albaranes!$${a['Tipo']}:$${a['Tipo']},"<>${TIPO.SOLICITUD}"))`;
    },
    'Precio - abono': r => {
      const t = letras_(HOJA.TRAB), a = letras_(HOJA.ALB);
      return `=IF(${t['Nº trabajo']}${r}="","",SUMIFS(Albaranes!$${a['Precio - abonos']}:$${a['Precio - abonos']},Albaranes!$${a['Nº trabajo']}:$${a['Nº trabajo']},${t['Nº trabajo']}${r}))`;
    },
    // Mismo cálculo que "Recambios facturables" pero separado por proveedor, para el panel de resumen filtrable.
    'Recambios facturables RM': r => {
      const t = letras_(HOJA.TRAB), a = letras_(HOJA.ALB);
      return `=IF(${t['Nº trabajo']}${r}="","",SUMIFS(Albaranes!$${a['Precio - abonos']}:$${a['Precio - abonos']},Albaranes!$${a['Nº trabajo']}:$${a['Nº trabajo']},${t['Nº trabajo']}${r},Albaranes!$${a['Proveedor']}:$${a['Proveedor']},"RM"))`;
    },
    'Recambios facturables Otros': r => {
      const t = letras_(HOJA.TRAB), a = letras_(HOJA.ALB);
      return `=IF(${t['Nº trabajo']}${r}="","",SUMIFS(Albaranes!$${a['Precio - abonos']}:$${a['Precio - abonos']},Albaranes!$${a['Nº trabajo']}:$${a['Nº trabajo']},${t['Nº trabajo']}${r},Albaranes!$${a['Proveedor']}:$${a['Proveedor']},"Otros"))`;
    },
    // La factura emitida; si no hay, lo escrito a mano (trabajos de antes de los presupuestos); si no, el presupuesto en
    // vivo, si el trabajo ya tiene presupuesto (se ha abierto: tiene líneas escritas en él, o ya tiene nº).
    'Factura': r => {
      const t = letras_(HOJA.TRAB), p = letras_(HOJA.PIEZAS), f = letras_(HOJA.LFACT), col = h => `Piezas!$${p[h]}:$${p[h]}`;
      const N = `${t['Nº trabajo']}${r}`, F = `${t['Nº factura']}${r}`, M = `${t['Factura a mano']}${r}`, P = `${t['Presupuesto']}${r}`;
      const factura = `ROUND(SUMIFS('${HOJA.LFACT}'!$${f['Total']}:$${f['Total']},'${HOJA.LFACT}'!$${f['Nº factura']}:$${f['Nº factura']},${F}),2)`;
      const presupuesto = `ROUND(SUMIFS(${col('Total cliente')},${col('Nº trabajo')},${N}),2)`;
      const conPresupuesto = `OR(${P}<>"",COUNTIFS(${col('Nº trabajo')},${N},${col('Origen')},"${ORIGEN.PRESUPUESTO}")>0)`;
      return `=IF(${N}="","",IF(${F}<>"",${factura},IF(${M}<>"",${M},IF(${conPresupuesto},${presupuesto},""))))`;
    },
    'Beneficio': r => { const t = letras_(HOJA.TRAB); return `=IF(OR(${t['Nº trabajo']}${r}="",${t['Factura']}${r}=""),"",${t['Factura']}${r}-${t['Precio - abono']}${r})`; },
    'Avisos': r => {
      const t = letras_(HOJA.TRAB), a = letras_(HOJA.ALB), c = letras_(HOJA.COCHES);
      const N = `${t['Nº trabajo']}${r}`, C = `${t['Matrícula']}${r}`, G = `${t['Precio - abono']}${r}`, H = `${t['Factura']}${r}`, E = `${t['Estado']}${r}`;
      return `=IF(${N}="","",` +
        `IF(${C}="","⚠ Falta la matrícula",` +
        `IF(COUNTIF(Coches!$${c['Matrícula']}:$${c['Matrícula']},${C})=0,"⚠ La matrícula no está en Coches",` +
        `IF(COUNTIF($${t['Nº trabajo']}:$${t['Nº trabajo']},${N})>1,"⚠ Nº de trabajo duplicado",` +
        `IF(AND(${E}="${ESTADO.RECHAZADO}",${G}>0),"⚠ Rechazado, pero tiene compras",` +
        `IF(COUNTIF(Albaranes!$${a['Nº trabajo']}:$${a['Nº trabajo']},${N})=0,"ℹ Sin albaranes",` +
        `IF(AND(${H}<>"",${H}<${G}),"ℹ Factura menor que los recambios (pérdida)","")))))))`;
    },
  },

  'Piezas': {
    'Avisos': r => {
      const p = letras_(HOJA.PIEZAS), a = letras_(HOJA.ALB);
      const A = `${p['Reembolso']}${r}`, C = `${p['Nº albarán']}${r}`, J = `${p['Precio sin IVA']}${r}`;
      return `=IF(AND(${A}<>TRUE,${C}=""),"",` +
        `IF(${C}="","⚠ Falta el nº de albarán (obligatorio para el reembolso)",` +
        `IF(COUNTIF(Albaranes!$${a['Nº albarán']}:$${a['Nº albarán']},${C})=0,"⚠ El albarán "&${C}&" no está en Albaranes",` +
        `IF(AND(${A}=TRUE,${J}=""),"⚠ Falta el precio de la pieza",""))))`;
    },
    // La línea en el presupuesto de su trabajo, con IVA (igual que totalLinea). Vacía si no va en el presupuesto.
    'Total cliente': r => {
      const p = letras_(HOJA.PIEZAS), C = `${p['Cantidad']}${r}`, K = `${p['Cantidad cliente']}${r}`, U = `${p['Precio cliente unitario']}${r}`;
      return `=IF(OR(${p['Nº trabajo']}${r}="",${U}="",${p['Reembolso']}${r}=TRUE,${p['No cobrar']}${r}=TRUE,${p['Sustituida por']}${r}<>""),"",` +
        `IFERROR(ROUND(IF(${K}<>"",${K},IF(${C}="",1,${C}))*${U}*(1+IVA),2),""))`;
    },
  },

  'Clientes': {
    'Coches': r => { const k = letras_(HOJA.CLIENTES), c = letras_(HOJA.COCHES); return `=IF(${k['Nombre']}${r}="","",COUNTIF(Coches!$${c['Cliente']}:$${c['Cliente']},${k['Nombre']}${r}))`; },
  },

  'Líneas RM': {
    'Conciliación': r => {
      const l = letras_(HOJA.LINEAS), a = letras_(HOJA.ALB);
      const F = l['Nº factura'], B = l['Nº albarán'], L = l['Importe sin IVA'];
      return `=IF(${l['Tipo']}${r}<>"Compra","",` +
        `IF(COUNTIF(Albaranes!$${a['Nº albarán']}:$${a['Nº albarán']},${B}${r})=0,"⚠ Albarán no escaneado",` +
        `IF(ABS(ROUND(SUMIFS($${L}:$${L},$${F}:$${F},${F}${r},$${B}:$${B},${B}${r})*(1+IVA),2)-SUMIFS(Albaranes!$${a['Precio con IVA']}:$${a['Precio con IVA']},Albaranes!$${a['Nº albarán']}:$${a['Nº albarán']},${B}${r}))>0.05,"⚠ Importe distinto","OK")))`;
    },
  },
};

/** Posición (1, 2, 3…) de una cabecera dentro de su pestaña, para VLOOKUP. */
function indice_(hoja, cabecera) {
  const l = letras_(hoja)[cabecera];
  let n = 0;
  for (let i = 0; i < l.length; i++) n = n * 26 + (l.charCodeAt(i) - 64);
  return n;
}
