
import * as XLSX from "xlsx";
import { Family, Recipe, Ingredient } from "../types";

function normKey(x: any): string {
  let s = (x ?? "").toString().toLowerCase();
  s = s.normalize("NFKD").replace(/[\u0300-\u036f]/g, "");
  s = s.replace(/[\u00AD\u200B-\u200D\uFEFF]/g, "");
  s = s.replace(/\s+/g, " ").trim();
  return s;
}

function hasLetters(s: string): boolean {
  return /[a-zA-ZáéíóúñÁÉÍÓÚÑ]/.test(s);
}

function isBadTitleCandidate(txt: string): boolean {
  const t = normKey(txt);
  if (!t) return true;
  if (!isNaN(Number(t))) return true;

  const banned = [
    "analisis", "receta", "costo", "coste", "subtotal", "total", "margen", "ganancia",
    "ingrediente", "articulo", "unidad", "unidades", "und", "cant", "cantidad", "netas",
    "descripcion", "carta", "proceso", "elaboracion", "preparacion", "foto"
  ];
  return banned.some(w => t.includes(w));
}

function sheetToMatrixWithMerges(sheet: XLSX.WorkSheet): any[][] {
  const matrix: any[][] = XLSX.utils.sheet_to_json(sheet, { header: 1, blankrows: true, defval: "" }) as any[][];
  const merges = (sheet["!merges"] || []) as XLSX.Range[];

  for (const m of merges) {
    const v = matrix?.[m.s.r]?.[m.s.c] ?? "";
    for (let r = m.s.r; r <= m.e.r; r++) {
      if (!matrix[r]) matrix[r] = [];
      for (let c = m.s.c; c <= m.e.c; c++) {
        if ((matrix[r][c] ?? "") === "") {
          matrix[r][c] = v;
        }
      }
    }
  }
  return matrix;
}

function isHeaderRow(row: any[]): boolean {
  const r = (row || []).map(normKey);
  const hasItem = r.some(v => v.includes("ingrediente") || /art.?culo/.test(v));
  const hasUnit = r.some(v => v === "und" || v.includes("unidad"));
  const hasQty  = r.some(v => v.includes("cant") || v.includes("cantidad") || v.includes("unidades"));
  return hasItem && (hasUnit || hasQty);
}

function findHeaderRows(matrix: any[][]): number[] {
  const rows: number[] = [];
  for (let i = 0; i < matrix.length; i++) {
    if (isHeaderRow(matrix[i])) rows.push(i);
  }
  return rows;
}

function findRecipeTitle(matrix: any[][], headerRowIdx: number): { nombre: string; titleRowIdx: number } {
  for (let r = headerRowIdx - 1; r >= Math.max(0, headerRowIdx - 20); r--) {
    const row = matrix[r] || [];
    const candidates = row
      .filter(v => typeof v === "string")
      .map(v => v.trim())
      .filter(v => v.length >= 4 && hasLetters(v) && !isBadTitleCandidate(v));

    if (candidates.length) {
      const best = candidates.sort((a, b) => b.length - a.length)[0];
      return { nombre: best, titleRowIdx: r };
    }
  }
  return { nombre: `RECETA FILA ${headerRowIdx + 1}`, titleRowIdx: headerRowIdx };
}

function getTextBelowLabel(matrix: any[][], startRow: number, endRow: number, labels: string[]): string {
  const targets = labels.map(normKey);
  for (let r = startRow; r <= endRow; r++) {
    const row = matrix[r] || [];
    for (let c = 0; c < row.length; c++) {
      const v = normKey(row[c]);
      if (!v) continue;
      if (targets.some(t => v.includes(t))) {
        const below = (matrix[r + 1] || [])[c];
        return (below ?? "").toString().trim();
      }
    }
  }
  return "";
}

function findCol(normHeader: string[], predicates: ((v: string) => boolean)[]): number {
  for (const p of predicates) {
    const idx = normHeader.findIndex(p);
    if (idx !== -1) return idx;
  }
  return -1;
}

export function parseFamilySheet(sheetName: string, sheet: XLSX.WorkSheet): Family {
  const matrix = sheetToMatrixWithMerges(sheet);
  const headerRows = findHeaderRows(matrix);
  const recipes: Recipe[] = [];

  for (let i = 0; i < headerRows.length; i++) {
    const headerRowIdx = headerRows[i];
    const nextHeader = (i < headerRows.length - 1) ? headerRows[i + 1] : matrix.length;
    const blockEnd = Math.max(headerRowIdx + 1, nextHeader - 1);

    const { nombre, titleRowIdx } = findRecipeTitle(matrix, headerRowIdx);
    const blockStart = Math.min(titleRowIdx, headerRowIdx);

    const header = matrix[headerRowIdx] || [];
    const normHeader = header.map(normKey);

    const colItem = findCol(normHeader, [v => v.includes("ingrediente"), v => /art.?culo/.test(v)]);
    const colUnidad = findCol(normHeader, [v => v === "und", v => v.includes("unidad")]);
    const colCant = findCol(normHeader, [v => v.includes("cant"), v => v.includes("cantidad"), v => v.includes("unidades")]);
    const colCosto = findCol(normHeader, [v => v.includes("costo linea"), v => v.includes("coste linea"), v => v.includes("subtotal")]);

    const ingredients: Ingredient[] = [];
    for (let r = headerRowIdx + 1; r <= blockEnd; r++) {
      const item = (matrix[r]?.[colItem] ?? "").toString().trim();
      if (!item) break;

      const unidad = colUnidad !== -1 ? (matrix[r]?.[colUnidad] ?? "").toString().trim() : "";
      const cantidad = colCant !== -1 ? (matrix[r]?.[colCant] ?? "") : "";
      const rawCosto = colCosto !== -1 ? (matrix[r]?.[colCosto] ?? "") : "";
      const costo_linea = typeof rawCosto === "number" ? rawCosto : (Number(String(rawCosto).replace(/[^\d.-]/g, "")) || 0);

      ingredients.push({ insumo: item, unidad, cantidad, costo_linea: colCosto !== -1 ? costo_linea : undefined });
    }

    const descripcionCarta = getTextBelowLabel(matrix, blockStart, Math.min(blockEnd, blockStart + 150), ["descripcion de la carta", "descripcion carta"]);
    const procesoElaboracion = getTextBelowLabel(matrix, blockStart, Math.min(blockEnd, blockStart + 200), ["proceso de elaboracion", "preparacion"]);

    const colFoto = findCol(normHeader, [v => v === "foto" || v.includes("foto")]);
    let fotoUrl = "";
    if (colFoto !== -1) {
      for (let r = blockStart; r <= blockEnd; r++) {
        const v = (matrix[r]?.[colFoto] ?? "").toString().trim();
        if (v) { fotoUrl = v; break; }
      }
    }

    if (ingredients.length === 0) continue;

    recipes.push({
      id: `${sheetName}-${headerRowIdx}-${nombre}`,
      familia: sheetName,
      nombre_receta: nombre,
      descripcionCarta: descripcionCarta || undefined,
      procesoElaboracion: procesoElaboracion || undefined,
      fotoUrl: fotoUrl || undefined,
      ingredients,
    });
  }

  return { name: sheetName, recipes };
}

export function parseWorkbook(wb: XLSX.WorkBook): Family[] {
  const EXCLUDE = new Set(["INSUMOS", "MATRIZ CARTA", "ROTACION", "INDEX", "RESUMEN"]);
  const families: Family[] = [];
  for (const name of wb.SheetNames) {
    if (EXCLUDE.has(name.toUpperCase())) continue;
    const fam = parseFamilySheet(name, wb.Sheets[name]);
    if (fam.recipes.length) families.push(fam);
  }
  return families;
}
