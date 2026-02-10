
import * as XLSX from "xlsx";
import { Family, Recipe, Ingredient } from "../types";

/**
 * Normaliza texto eliminando tildes, espacios extra y convirtiendo a minúsculas.
 */
function normText(v: any): string {
  return String(v ?? "")
    .replace(/\s+/g, " ")
    .trim();
}

function normHeader(v: any): string {
  return normText(v).toLowerCase()
    .normalize("NFD").replace(/[\u0300-\u036f]/g, ""); // quita tildes
}

/**
 * Convierte valores a números manejando formatos regionales (punto/coma como miles o decimal).
 */
function toNumber(v: any): number {
  if (typeof v === "number") return v;
  const s = normText(v);
  if (!s) return 0;

  // 1) si tiene coma y punto, asumimos formato latam: 1.234,56
  if (s.includes(",") && s.includes(".")) {
    const latam = s.replace(/\./g, "").replace(",", ".");
    const n = parseFloat(latam);
    return Number.isFinite(n) ? n : 0;
  }

  // 2) si solo tiene coma: 21,053
  if (s.includes(",")) {
    const parts = s.split(",");
    if (parts[1]?.length === 3) {
      const n = parseFloat(s.replace(/,/g, ""));
      return Number.isFinite(n) ? n : 0;
    }
    const n = parseFloat(s.replace(",", "."));
    return Number.isFinite(n) ? n : 0;
  }

  // 3) solo punto: puede ser miles "21.053"
  if (s.includes(".")) {
    const parts = s.split(".");
    if (parts[1]?.length === 3 && parts.length === 2) {
      const n = parseFloat(s.replace(/\./g, ""));
      return Number.isFinite(n) ? n : 0;
    }
  }

  const n = parseFloat(s);
  return Number.isFinite(n) ? n : 0;
}

function getCellValue(matrix: any[][], r: number, c: number): any {
  if (!matrix[r] || matrix[r][c] === undefined) return "";
  return matrix[r][c];
}

export function parseFamilySheet(sheetName: string, sheet: XLSX.WorkSheet): Family {
  const matrix: any[][] = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "", blankrows: true }) as any[][];
  const recipes: Recipe[] = [];
  const rowCount = matrix.length;

  if (rowCount === 0) return { name: sheetName, recipes: [] };

  for (let r = 0; r < rowCount; r++) {
    const row = matrix[r] || [];
    let headerRowIdx = -1;
    let ingredienteCol = -1;

    // Detectar fila de encabezado buscando palabras clave
    for (let c = 0; c < row.length; c++) {
      const h = normHeader(row[c]);
      if (["ingrediente", "insumo", "articulo", "insumos", "insumo / articulo"].includes(h)) {
        headerRowIdx = r;
        ingredienteCol = c;
        break;
      }
    }

    if (headerRowIdx !== -1) {
      let unidadCol: number | null = null;
      let cantidadCol: number | null = null;
      let costoCol: number | null = null;

      const headerRow = matrix[headerRowIdx];
      for (let c = 0; c < headerRow.length; c++) {
        const hh = normHeader(headerRow[c]);
        
        // Detección de Unidad
        if (["und", "unidad", "u. medida", "u medida", "u.medida", "u. m."].includes(hh)) {
          unidadCol = c;
        }
        
        // Detección de Cantidad (Prioridad: Unidades Netas / Cant. Neta)
        if (["unidades netas", "unidadesnetas", "cant. neta", "cant neta", "cantidad neta", "cantidad", "cant.", "cant", "unidades"].includes(hh)) {
          // Si ya tenemos un match de "unidades netas", no lo sobreescribimos con "cantidad" simple
          if (cantidadCol === null || hh.includes("neta")) {
            cantidadCol = c;
          }
        }
        
        // Detección de Costo
        if (["total costo", "costo", "subtotal", "total", "costo linea", "costo_linea"].includes(hh)) {
          costoCol = c;
        }
      }

      // ✅ REGLA: Fallback si no detectó el header de cantidad (Asumir columna D / Índice 3)
      if (cantidadCol === null) {
        cantidadCol = 3; 
      }
      
      // ✅ REGLA: Fallback si no detectó el header de unidad (Asumir columna C / Índice 2)
      if (unidadCol === null) {
        unidadCol = 2;
      }

      // Título: Generalmente una fila arriba de "Ingrediente"
      const titleRow = headerRowIdx - 1;
      let nombreRaw = getCellValue(matrix, titleRow, ingredienteCol);
      // Si está vacío en la misma columna, buscamos en la fila del título el primer texto largo
      if (!normText(nombreRaw)) {
        const rowBelow = matrix[titleRow] || [];
        const candidate = rowBelow.find(v => String(v).trim().length > 3);
        if (candidate) nombreRaw = candidate;
      }
      const finalNombre = normText(nombreRaw) || `RECETA SIN NOMBRE (fila ${headerRowIdx + 1})`;

      // Heurística de Descripción y Proceso (escaneando cerca del bloque)
      let descripcionCarta = "Pendiente de registro en matriz.";
      let procesoElaboracion = "Pendiente de registro en matriz.";

      const scanStart = Math.max(0, headerRowIdx - 8);
      const scanEnd = Math.min(rowCount - 1, headerRowIdx + 30);

      for (let rr = scanStart; rr <= scanEnd; rr++) {
        const scanRow = matrix[rr] || [];
        for (let cc = 0; cc < scanRow.length; cc++) {
          const label = normHeader(scanRow[cc]);
          if (label === "descripcion de la carta" || label === "descripcion carta") {
            const val = normText(getCellValue(matrix, rr + 1, cc));
            if (val) descripcionCarta = val;
          }
          if (label === "proceso de elaboracion" || label === "proceso elaboracion" || label === "preparacion" || label === "proceso de elaboracioń") {
            const val = normText(getCellValue(matrix, rr + 1, cc));
            if (val) procesoElaboracion = val;
          }
        }
      }

      // Lectura de Ingredientes
      const ingredients: Ingredient[] = [];
      for (let rr = headerRowIdx + 1; rr < rowCount; rr++) {
        const ingVal = getCellValue(matrix, rr, ingredienteCol);
        const ingName = normText(ingVal);
        
        // Condición de corte: Celda de ingrediente vacía o contiene "TOTAL"
        if (!ingName) break;
        if (normHeader(ingName).startsWith("total") || normHeader(ingName) === "subtotal") break;

        const unidad = normText(getCellValue(matrix, rr, unidadCol));
        const cantidad = toNumber(getCellValue(matrix, rr, cantidadCol));
        const costo_linea = costoCol !== null ? toNumber(getCellValue(matrix, rr, costoCol)) : undefined;

        ingredients.push({
          insumo: ingName,
          unidad: unidad || "-",
          cantidad,
          costo_linea
        });
      }

      if (ingredients.length > 0) {
        recipes.push({
          id: `${sheetName}-${headerRowIdx}-${finalNombre}`,
          familia: sheetName,
          nombre_receta: finalNombre,
          descripcionCarta,
          procesoElaboracion,
          ingredients
        });
      }

      // Saltamos las filas procesadas para continuar buscando más bloques en la misma hoja
      r = headerRowIdx + Math.max(1, ingredients.length);
    }
  }

  return { name: sheetName, recipes };
}

export function parseWorkbook(wb: XLSX.WorkBook): Family[] {
  // Solo excluir hojas técnicas que definitivamente no son recetarios
  const EXCLUDE = new Set(["INDEX", "RESUMEN", "RESUMEN COSTOS", "MATRIZ CARTA", "DATA", "CONFIG", "MAESTRO", "ROTACION", "CONFIGURACION", "CONFIGURACIÓN"]);
  const families: Family[] = [];

  for (const name of wb.SheetNames) {
    if (EXCLUDE.has(name.toUpperCase())) continue;
    
    const fam = parseFamilySheet(name, wb.Sheets[name]);
    if (fam.recipes.length > 0) {
      families.push(fam);
    }
  }

  return families;
}
