
import * as XLSX from "xlsx";
import { Family, Recipe, Ingredient } from "../types";

/**
 * Normaliza texto eliminando tildes, espacios extra y convirtiendo a minúsculas.
 */
function normHeader(v: any): string {
  return String(v ?? "")
    .trim()
    .toLowerCase()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "") // quita tildes
    .replace(/\s+/g, " ");
}

/**
 * Convierte valores a números manejando formatos regionales (punto/coma como miles o decimal).
 */
function toNumber(v: any): number {
  if (v === null || v === undefined || v === "") return 0;
  if (typeof v === "number") return v;

  const s = String(v).trim();
  if (!s) return 0;

  // 1) Si tiene coma y punto: 1.234,56 -> 1234.56
  if (s.includes(",") && s.includes(".")) {
    const cleaned = s.replace(/\./g, "").replace(",", ".");
    const n = parseFloat(cleaned);
    return Number.isFinite(n) ? n : 0;
  }

  // 2) Si solo tiene coma: 21,053
  if (s.includes(",")) {
    const parts = s.split(",");
    // Si hay 3 dígitos después de la coma, suele ser miles
    if (parts[1]?.length === 3 && parts.length === 2) {
      const n = parseFloat(s.replace(/,/g, ""));
      return Number.isFinite(n) ? n : 0;
    }
    // De lo contrario, decimal
    const n = parseFloat(s.replace(",", "."));
    return Number.isFinite(n) ? n : 0;
  }

  // 3) Solo punto: puede ser miles "21.053" o decimal "1.23"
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

function getCellValue(matrix: any[][], r: number, c: number): string {
  if (!matrix[r] || matrix[r][c] === undefined) return "";
  return String(matrix[r][c]).trim();
}

export function parseFamilySheet(sheetName: string, sheet: XLSX.WorkSheet): Family {
  // Convertimos la hoja a una matriz (arreglo de arreglos)
  const matrix: any[][] = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "", blankrows: true }) as any[][];
  const recipes: Recipe[] = [];

  const rowCount = matrix.length;
  if (rowCount === 0) return { name: sheetName, recipes: [] };

  // Buscamos bloques de recetas en la hoja
  for (let r = 0; r < rowCount; r++) {
    const row = matrix[r] || [];
    let headerRowIdx = -1;
    let ingredienteCol = -1;

    // Buscamos una celda que sea el encabezado de "Ingrediente"
    for (let c = 0; c < row.length; c++) {
      const h = normHeader(row[c]);
      if (["ingrediente", "insumo", "articulo", "insumos"].includes(h)) {
        headerRowIdx = r;
        ingredienteCol = c;
        break;
      }
    }

    if (headerRowIdx !== -1) {
      // Hemos encontrado un encabezado de tabla. Mapeamos las columnas dinámicamente.
      let unidadCol = -1;
      let cantidadCol = -1;
      let costoCol = -1;

      const headerRow = matrix[headerRowIdx];
      for (let c = 0; c < headerRow.length; c++) {
        const hh = normHeader(headerRow[c]);
        if (["und", "unidad", "u. medida", "u medida", "u.medida", "u. m."].includes(hh)) unidadCol = c;
        if (["unidades netas", "cantidad", "cant.", "cant", "unidades"].includes(hh)) cantidadCol = c;
        if (["total costo", "costo", "subtotal", "total", "costo linea"].includes(hh)) costoCol = c;
      }

      // Si no tenemos cantidad o unidad, puede no ser una tabla de recetas válida
      if (cantidadCol === -1 || unidadCol === -1) continue;

      // El nombre de la receta suele estar una fila arriba de "Ingrediente"
      const titleRow = headerRowIdx - 1;
      let nombre = getCellValue(matrix, titleRow, ingredienteCol);
      if (!nombre) {
        // Fallback: buscamos en la misma fila del título pero en otras columnas si está desplazado
        const possibleTitles = (matrix[titleRow] || []).filter(v => String(v).length > 3);
        nombre = possibleTitles.length > 0 ? String(possibleTitles[0]) : "";
      }
      const finalNombre = nombre || `RECETA SIN NOMBRE (fila ${headerRowIdx + 1})`;

      // Buscamos Descripción y Proceso en un área cercana
      let descripcionCarta = "Pendiente de registro en matriz.";
      let procesoElaboracion = "Pendiente de registro en matriz.";

      const scanRange = 20; // Escaneamos un rango moderado arriba y abajo del título
      const startScan = Math.max(0, headerRowIdx - 10);
      const endScan = Math.min(rowCount - 1, headerRowIdx + 40);

      for (let rr = startScan; rr <= endScan; rr++) {
        const scanRow = matrix[rr] || [];
        for (let cc = 0; cc < scanRow.length; cc++) {
          const label = normHeader(scanRow[cc]);
          if (label.includes("descripcion de la carta")) {
            const val = getCellValue(matrix, rr + 1, cc);
            if (val) descripcionCarta = val;
          }
          if (label.includes("proceso de elaboracion") || label.includes("preparacion")) {
            const val = getCellValue(matrix, rr + 1, cc);
            if (val) procesoElaboracion = val;
          }
        }
      }

      // Leemos ingredientes hasta encontrar una celda de ingrediente vacía o "TOTAL"
      const ingredients: Ingredient[] = [];
      for (let rr = headerRowIdx + 1; rr < rowCount; rr++) {
        const ingName = getCellValue(matrix, rr, ingredienteCol);
        if (!ingName) break;
        if (normHeader(ingName).startsWith("total") || normHeader(ingName) === "subtotal") break;

        const unidad = getCellValue(matrix, rr, unidadCol);
        const cantidad = toNumber(matrix[rr][cantidadCol]);
        const costo_linea = costoCol !== -1 ? toNumber(matrix[rr][costoCol]) : undefined;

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

      // Saltamos las filas procesadas para no volver a encontrar el mismo encabezado
      r = headerRowIdx + ingredients.length + 1;
    }
  }

  return { name: sheetName, recipes };
}

export function parseWorkbook(wb: XLSX.WorkBook): Family[] {
  // Excluimos solo hojas que sabemos que no son recetarios
  const EXCLUDE = new Set(["INDEX", "RESUMEN", "RESUMEN COSTOS", "MATRIZ CARTA", "DATA", "CONFIG", "MAESTRO", "ROTACION"]);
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
