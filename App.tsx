
import React, { useState, useMemo } from 'react';
import * as XLSX from "xlsx";
import { Search, ChevronLeft, Upload, Utensils, Clipboard, Image as ImageIcon } from 'lucide-react';
import { Family, Recipe, AppState } from './types';
import { parseWorkbook } from './services/excelParser';

const App: React.FC = () => {
  const [families, setFamilies] = useState<Family[]>([]);
  const [selectedFamily, setSelectedFamily] = useState<Family | null>(null);
  const [selectedRecipe, setSelectedRecipe] = useState<Recipe | null>(null);
  const [searchQuery, setSearchQuery] = useState("");
  const [isProcessing, setIsProcessing] = useState(false);

  const handleFileUpload = async (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (!file) return;

    setIsProcessing(true);
    try {
      const data = await file.arrayBuffer();
      const workbook = XLSX.read(data, { type: 'array' });
      const result = parseWorkbook(workbook);
      setFamilies(result);
      setSelectedFamily(null);
      setSelectedRecipe(null);
      
      console.log("Sincronización completa. Familias:", result.length);
    } catch (error) {
      console.error("Error parsing file:", error);
      alert("Error al procesar el archivo Excel. Asegúrate de que sea un formato válido.");
    } finally {
      setIsProcessing(false);
    }
  };

  /**
   * Formatea la cantidad según la unidad:
   * - Gramos (G): Entero redondeado.
   * - Otros: Hasta 2 decimales sin ceros innecesarios.
   */
  const formatCantidad = (cantidad: any, unidad: string) => {
    const num = typeof cantidad === 'number' ? cantidad : parseFloat(String(cantidad).replace(',', '.'));
    if (isNaN(num)) return "0";

    if (unidad.toLowerCase() === "g") {
      return Math.round(num).toString();
    }

    return num
      .toFixed(2)
      .replace(/\.?0+$/, ""); // Elimina ceros finales y el punto si no hay decimales
  };

  const filteredFamilies = useMemo(() => {
    if (!searchQuery) return families;
    const q = searchQuery.toLowerCase();
    return families.filter(f => 
      f.name.toLowerCase().includes(q) || 
      f.recipes.some(r => r.nombre_receta.toLowerCase().includes(q))
    );
  }, [families, searchQuery]);

  const filteredRecipes = useMemo(() => {
    if (!selectedFamily) return [];
    if (!searchQuery) return selectedFamily.recipes;
    const q = searchQuery.toLowerCase();
    return selectedFamily.recipes.filter(r => 
      r.nombre_receta.toLowerCase().includes(q) ||
      r.ingredients.some(i => i.insumo.toLowerCase().includes(q))
    );
  }, [selectedFamily, searchQuery]);

  const currentView = useMemo(() => {
    if (selectedRecipe) return AppState.RECIPE_DETAIL;
    if (selectedFamily) return AppState.RECIPE_LIST;
    if (families.length > 0) return AppState.FAMILY_LIST;
    return AppState.INITIAL;
  }, [families, selectedFamily, selectedRecipe]);

  const resetSelection = () => {
    setSelectedFamily(null);
    setSelectedRecipe(null);
    setSearchQuery("");
  };

  return (
    <div className="min-h-screen bg-rocoto-bg flex flex-col font-sans selection:bg-rocoto-yellow selection:text-black">
      {/* Header */}
      <header className="bg-rocoto-surface border-b border-rocoto-border text-rocoto-text sticky top-0 z-50">
        <div className="max-w-7xl mx-auto px-6 py-4 flex flex-col sm:row items-center justify-between gap-6 sm:flex-row">
          
          {/* Logo Section */}
          <div className="flex items-center gap-3 cursor-pointer" onClick={resetSelection}>
            <img 
              src="./assets/logo-rocoto.png" 
              alt="Rocoto Cocina Peruana"
              className="h-8 md:h-10 object-contain"
              onError={(e) => {
                const target = e.target as HTMLImageElement;
                target.style.display = 'none';
                const container = target.parentElement;
                if (container && !container.querySelector('.fallback-branding')) {
                  const fallback = document.createElement('div');
                  fallback.className = 'fallback-branding flex items-center gap-3';
                  fallback.innerHTML = `
                    <span class="text-white font-black text-xl tracking-widest uppercase">ROCOTO</span>
                    <span class="text-rocoto-yellow text-[10px] font-bold tracking-widest uppercase border-l border-white/20 pl-3 leading-none">Cocina<br/>Peruana</span>
                  `;
                  container.appendChild(fallback);
                }
              }}
            />
          </div>

          {/* Buscador */}
          {currentView !== AppState.INITIAL && (
            <div className="flex-1 max-w-xl w-full">
              <div className="relative">
                <Search className="absolute left-5 top-1/2 -translate-y-1/2 text-rocoto-muted h-5 w-5" />
                <input
                  type="text"
                  placeholder="Buscar familias, platos o insumos..."
                  className="w-full bg-transparent border border-rocoto-border rounded-full px-12 py-3 text-white placeholder:text-rocoto-muted focus:outline-none focus:ring-2 focus:ring-rocoto-yellow transition"
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                />
              </div>
            </div>
          )}

          {/* Botón sincronizar */}
          <label className="bg-rocoto-yellow text-black font-black px-8 py-3 rounded-full hover:opacity-90 active:scale-[0.98] transition cursor-pointer whitespace-nowrap shadow-xl shadow-rocoto-yellow/10 uppercase tracking-tight text-sm">
            SINCRONIZAR EXCEL
            <input type="file" accept=".xlsx, .xls" className="hidden" onChange={handleFileUpload} />
          </label>
        </div>
      </header>

      {/* Main Content */}
      <main className="flex-grow p-4 sm:p-8 max-w-7xl mx-auto w-full">
        {isProcessing && (
          <div className="flex flex-col items-center justify-center py-24 space-y-6">
            <div className="w-16 h-16 border-4 border-rocoto-yellow border-t-transparent rounded-full animate-spin"></div>
            <p className="text-rocoto-muted font-black uppercase tracking-[0.2em] animate-pulse">Procesando Matriz Rocoto...</p>
          </div>
        )}

        {!isProcessing && currentView === AppState.INITIAL && (
          <div className="flex flex-col items-center justify-center py-20 text-center max-w-lg mx-auto">
            <div className="bg-rocoto-surface p-12 rounded-[4rem] mb-10 border border-rocoto-border shadow-2xl relative overflow-hidden">
              <div className="absolute top-0 left-0 w-full h-1.5 bg-rocoto-yellow"></div>
              <Clipboard className="h-20 w-20 text-rocoto-yellow mx-auto mb-8" />
              <h1 className="text-4xl font-black mb-6 uppercase tracking-tighter">Matriz Pro v2.0</h1>
              <p className="text-rocoto-muted leading-relaxed text-lg">
                Sincroniza el archivo maestro de Rocoto para gestionar recetarios, 
                procesos de cocina y sub-recetas de forma centralizada.
              </p>
            </div>
            <label className="bg-rocoto-surface hover:border-rocoto-yellow border-2 border-dashed border-rocoto-border p-14 rounded-[4rem] w-full cursor-pointer transition-all duration-300 flex flex-col items-center group hover:bg-rocoto-surface/50">
              <Upload className="h-14 w-14 text-rocoto-muted group-hover:text-rocoto-yellow transition-colors mb-6" />
              <span className="text-rocoto-text font-black text-xl uppercase tracking-tight">Cargar Archivo Maestro</span>
              <span className="text-rocoto-muted text-[10px] mt-3 uppercase tracking-[0.3em] font-bold">Compatible con .xlsx y .xls</span>
              <input type="file" accept=".xlsx, .xls" className="hidden" onChange={handleFileUpload} />
            </label>
          </div>
        )}

        {!isProcessing && currentView === AppState.FAMILY_LIST && (
          <div className="animate-in fade-in duration-700">
            <div className="flex items-center justify-between mb-10 border-l-4 border-rocoto-yellow pl-6">
              <div>
                <h2 className="text-4xl font-black uppercase tracking-tighter">Familias</h2>
                <p className="text-rocoto-muted text-sm font-bold uppercase tracking-widest mt-1 opacity-60">Matriz Maestra de Producción</p>
              </div>
              <span className="bg-rocoto-surface px-6 py-2 rounded-full text-rocoto-muted text-[10px] font-black tracking-widest border border-rocoto-border">
                {families.length} CATEGORÍAS DETECTADAS
              </span>
            </div>
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-8">
              {filteredFamilies.map((f, idx) => (
                <div 
                  key={idx}
                  className="bg-rocoto-card text-rocoto-textDark rounded-[3rem] shadow-2xl overflow-hidden hover:scale-[1.03] transition-all duration-500 flex flex-col group border-b-8 border-transparent hover:border-rocoto-yellow"
                >
                  <div className="p-10 flex-grow">
                    <p className="text-[10px] font-black tracking-[0.3em] text-gray-400 uppercase mb-4">Sección / Hoja</p>
                    <h3 className="text-4xl font-black leading-none uppercase tracking-tighter group-hover:text-rocoto-yellow transition-colors duration-300">{f.name}</h3>
                    <div className="mt-12 flex items-center justify-between">
                      <div className="flex flex-col">
                        <span className="text-2xl font-black">{f.recipes.length}</span>
                        <span className="text-[10px] font-black text-gray-400 uppercase tracking-widest">Platos</span>
                      </div>
                      <button 
                        onClick={() => { setSelectedFamily(f); setSearchQuery(""); }}
                        className="bg-rocoto-yellow text-black font-black px-8 py-3 rounded-full hover:shadow-xl transition-all active:scale-95 text-xs uppercase"
                      >
                        REVISAR
                      </button>
                    </div>
                  </div>
                </div>
              ))}
            </div>
          </div>
        )}

        {!isProcessing && currentView === AppState.RECIPE_LIST && selectedFamily && (
          <div className="animate-in fade-in slide-in-from-bottom-4 duration-700">
            <button
              onClick={() => setSelectedFamily(null)}
              className="flex items-center gap-2 text-rocoto-muted hover:text-rocoto-yellow font-black text-xs mb-8 transition uppercase tracking-[0.2em]"
            >
              <ChevronLeft className="h-5 w-5" />
              VOLVER A CATEGORÍAS
            </button>
            <div className="mb-10 flex flex-col md:flex-row md:items-end justify-between gap-6 border-b border-rocoto-border pb-8">
              <div>
                <h2 className="text-6xl font-black uppercase tracking-tighter leading-none">{selectedFamily.name}</h2>
                <p className="text-rocoto-muted mt-3 font-bold tracking-widest uppercase text-xs opacity-60">
                  Desglose de {filteredRecipes.length} recetas en esta sección
                </p>
              </div>
            </div>
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-8">
              {filteredRecipes.map((r) => (
                <div
                  key={r.id}
                  className="bg-rocoto-card text-rocoto-textDark rounded-[2.5rem] overflow-hidden shadow-2xl hover:shadow-rocoto-yellow/10 transition-all duration-500 group flex flex-col"
                >
                  <div className="h-56 w-full bg-gray-50 relative overflow-hidden flex items-center justify-center p-4">
                    {r.fotoUrl ? (
                       <img 
                        src={r.fotoUrl.startsWith('http') ? r.fotoUrl : `./assets/images/${r.fotoUrl}`} 
                        className="w-full h-full object-cover group-hover:scale-110 transition duration-1000" 
                        alt={r.nombre_receta}
                        onError={(e) => { (e.target as any).style.display = 'none'; }}
                      />
                    ) : (
                      <div className="flex flex-col items-center justify-center gap-3 text-gray-300 opacity-40">
                        <ImageIcon size={56} strokeWidth={1} />
                        <span className="text-[9px] font-black uppercase tracking-[0.3em]">Imagen Pendiente</span>
                      </div>
                    )}
                    <div className="absolute top-6 right-6 bg-black/80 backdrop-blur-lg px-4 py-2 rounded-2xl text-[9px] font-black text-white uppercase tracking-widest">
                      {r.ingredients.length} ITEMS
                    </div>
                  </div>
                  <div className="p-8 flex-grow flex flex-col justify-between gap-6">
                    <h3 className="font-black text-2xl leading-[1.1] uppercase tracking-tighter line-clamp-2 min-h-[3rem]">
                      {r.nombre_receta}
                    </h3>
                    <button 
                      onClick={() => setSelectedRecipe(r)}
                      className="w-full bg-rocoto-yellow text-black font-black py-4 rounded-[1.5rem] hover:bg-rocoto-yellow/90 transition-all text-xs uppercase tracking-widest"
                    >
                      DETALLE COMPLETO
                    </button>
                  </div>
                </div>
              ))}
            </div>
          </div>
        )}

        {!isProcessing && currentView === AppState.RECIPE_DETAIL && selectedRecipe && (
          <div className="animate-in fade-in zoom-in-95 duration-700">
             <button
              onClick={() => setSelectedRecipe(null)}
              className="flex items-center gap-2 text-rocoto-muted hover:text-rocoto-yellow font-black text-xs mb-10 transition uppercase tracking-[0.2em]"
            >
              <ChevronLeft className="h-5 w-5" />
              VOLVER A {selectedRecipe.familia.toUpperCase()}
            </button>

            <div className="grid grid-cols-1 lg:grid-cols-12 gap-10 items-start">
              {/* Info Column */}
              <div className="lg:col-span-5 space-y-10">
                <div className="bg-rocoto-card text-rocoto-textDark rounded-[4rem] p-12 shadow-2xl relative overflow-hidden">
                  <div className="absolute top-0 right-0 w-40 h-40 bg-rocoto-yellow/5 rounded-bl-[100%] pointer-events-none"></div>
                  <div className="text-[9px] font-black text-white bg-black inline-block px-5 py-2 rounded-full uppercase tracking-[0.3em] mb-8">
                    {selectedRecipe.familia}
                  </div>
                  <h1 className="text-6xl font-black leading-none mb-10 uppercase tracking-tighter border-b-4 border-rocoto-yellow/20 pb-8">{selectedRecipe.nombre_receta}</h1>
                  
                  <div className="space-y-12">
                    <section>
                      <h4 className="text-gray-400 font-black text-[10px] uppercase tracking-[0.3em] flex items-center gap-3 mb-5">
                        <span className="w-2.5 h-2.5 bg-rocoto-yellow rounded-full shadow-sm"></span>
                        Descripción de la Carta
                      </h4>
                      <p className="text-gray-600 text-xl leading-relaxed italic font-medium px-4 border-l-2 border-gray-100">
                        "{selectedRecipe.descripcionCarta}"
                      </p>
                    </section>

                    <section>
                      <h4 className="text-gray-400 font-black text-[10px] uppercase tracking-[0.3em] flex items-center gap-3 mb-5">
                        <span className="w-2.5 h-2.5 bg-rocoto-yellow rounded-full shadow-sm"></span>
                        Proceso de Elaboración
                      </h4>
                      <div className="text-gray-800 text-sm leading-relaxed whitespace-pre-wrap font-medium bg-gray-50/50 p-10 rounded-[2.5rem] border border-gray-100 shadow-inner min-h-[10rem]">
                        {selectedRecipe.procesoElaboracion}
                      </div>
                    </section>
                  </div>
                </div>
              </div>

              {/* Table Column */}
              <div className="lg:col-span-7">
                <div className="bg-rocoto-card text-rocoto-textDark rounded-[4rem] overflow-hidden shadow-2xl">
                  <div className="bg-gray-50/80 px-12 py-10 border-b border-gray-100 flex flex-col sm:row sm:items-center justify-between gap-4 sm:flex-row">
                    <h4 className="text-gray-900 font-black text-2xl uppercase tracking-tighter">Recetario Detallado</h4>
                    <span className="bg-rocoto-yellow text-black text-[10px] font-black px-6 py-2.5 rounded-full uppercase shadow-lg shadow-rocoto-yellow/20 tracking-widest self-start">
                      {selectedRecipe.ingredients.length} INGREDIENTES
                    </span>
                  </div>
                  <div className="overflow-x-auto">
                    <table className="w-full text-left">
                      <thead>
                        <tr className="bg-gray-50/50 text-gray-400 text-[9px] font-black uppercase tracking-[0.3em]">
                          <th className="px-12 py-8">Insumo / Artículo</th>
                          <th className="px-6 py-8">Und.</th>
                          <th className="px-12 py-8 text-right">Cant. Neta</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-gray-100">
                        {selectedRecipe.ingredients.map((ing, idx) => (
                          <tr key={idx} className="hover:bg-gray-50 transition-colors duration-200">
                            <td className="px-12 py-8 text-xl font-black uppercase tracking-tight text-gray-900">
                              {ing.insumo || "—"}
                            </td>
                            <td className="px-6 py-8 text-[11px] font-black text-gray-400 uppercase tracking-widest">
                              {ing.unidad || "—"}
                            </td>
                            <td className="px-12 py-8 text-4xl font-black text-right text-rocoto-yellow drop-shadow-sm" style={{ WebkitTextStroke: '1.5px rgba(0,0,0,0.03)' }}>
                              {formatCantidad(ing.cantidad, ing.unidad)}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                  {selectedRecipe.ingredients.length === 0 && (
                    <div className="py-24 text-center text-gray-300 font-black uppercase tracking-[0.4em] text-sm">
                      Sin datos detectados en este bloque
                    </div>
                  )}
                </div>
              </div>
            </div>
          </div>
        )}
      </main>

      {/* Footer */}
      <footer className="py-16 px-6 border-t border-rocoto-border mt-auto bg-rocoto-surface/50">
        <div className="max-w-7xl mx-auto flex flex-col md:flex-row items-center justify-between gap-8">
          <div className="flex items-center gap-5 opacity-40 grayscale hover:grayscale-0 transition-all duration-500">
             <Utensils size={24} className="text-rocoto-yellow" />
             <div className="flex flex-col">
               <span className="text-sm font-black uppercase tracking-[0.4em]">Rocoto Cocina Peruana</span>
               <span className="text-[9px] font-bold uppercase tracking-[0.3em] text-rocoto-muted mt-1">Matriz Pro Edition v2.0</span>
             </div>
          </div>
          <div className="flex flex-col items-center md:items-end gap-2">
            <p className="text-[10px] font-black text-rocoto-muted uppercase tracking-[0.4em]">
              © {new Date().getFullYear()} Rocoto · Gestión Maestra de Producción
            </p>
            <div className="flex gap-4">
               <div className="w-2 h-2 rounded-full bg-rocoto-yellow animate-pulse"></div>
               <div className="w-2 h-2 rounded-full bg-white/20"></div>
               <div className="w-2 h-2 rounded-full bg-white/20"></div>
            </div>
          </div>
        </div>
      </footer>
    </div>
  );
};

export default App;
