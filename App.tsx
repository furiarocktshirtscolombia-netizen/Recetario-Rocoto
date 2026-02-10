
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
      
      console.log("Sincronización completa. Familias cargadas:", result.length);
      console.log("Total recetas:", result.reduce((acc, f) => acc + f.recipes.length, 0));
    } catch (error) {
      console.error("Error parsing file:", error);
      alert("Error al procesar el archivo Excel. Asegúrate de que sea un formato válido.");
    } finally {
      setIsProcessing(false);
    }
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
    <div className="min-h-screen bg-rocoto-bg flex flex-col font-sans">
      {/* Header */}
      <header className="bg-rocoto-surface border-b border-rocoto-border text-rocoto-text sticky top-0 z-50">
        <div className="max-w-7xl mx-auto px-6 py-4 flex flex-col sm:flex-row items-center justify-between gap-4">
          
          {/* Logo */}
          <div className="flex items-center gap-3 cursor-pointer" onClick={resetSelection}>
            <div className="bg-rocoto-yellow p-2 rounded-xl">
              <Utensils className="text-black h-6 w-6" />
            </div>
            <div className="font-black tracking-tighter text-2xl uppercase">
              HOTWINGS<span className="text-rocoto-yellow">MATRIZ</span>
            </div>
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
          <label className="bg-rocoto-yellow text-black font-black px-6 py-3 rounded-full hover:opacity-90 active:scale-[0.99] transition cursor-pointer whitespace-nowrap shadow-lg shadow-rocoto-yellow/10">
            SINCRONIZAR EXCEL
            <input type="file" accept=".xlsx, .xls" className="hidden" onChange={handleFileUpload} />
          </label>
        </div>
      </header>

      {/* Main Content */}
      <main className="flex-grow p-4 sm:p-8 max-w-7xl mx-auto w-full">
        {isProcessing && (
          <div className="flex flex-col items-center justify-center py-20 space-y-4">
            <div className="w-12 h-12 border-4 border-rocoto-yellow border-t-transparent rounded-full animate-spin"></div>
            <p className="text-rocoto-muted font-medium animate-pulse">Procesando matriz de costos...</p>
          </div>
        )}

        {!isProcessing && currentView === AppState.INITIAL && (
          <div className="flex flex-col items-center justify-center py-20 text-center max-w-lg mx-auto">
            <div className="bg-rocoto-surface p-8 rounded-[3rem] mb-8 border border-rocoto-border shadow-2xl">
              <Clipboard className="h-16 w-16 text-rocoto-yellow mx-auto mb-4" />
              <h1 className="text-4xl font-black mb-4 uppercase tracking-tighter">Matriz Pro v2.0</h1>
              <p className="text-rocoto-muted leading-relaxed">
                Sincroniza tu archivo Excel para visualizar todas las familias de productos, 
                incluyendo sub-recetas y procesos de elaboración.
              </p>
            </div>
            <label className="bg-rocoto-surface hover:border-rocoto-yellow border-2 border-dashed border-rocoto-border p-12 rounded-[3rem] w-full cursor-pointer transition flex flex-col items-center group">
              <Upload className="h-12 w-12 text-rocoto-muted group-hover:text-rocoto-yellow transition mb-4" />
              <span className="text-rocoto-text font-bold">Selecciona tu archivo Excel</span>
              <span className="text-rocoto-muted text-xs mt-2 uppercase tracking-widest">Soporta .xlsx y .xls</span>
              <input type="file" accept=".xlsx, .xls" className="hidden" onChange={handleFileUpload} />
            </label>
          </div>
        )}

        {!isProcessing && currentView === AppState.FAMILY_LIST && (
          <div>
            <div className="flex items-center justify-between mb-8">
              <h2 className="text-4xl font-black uppercase tracking-tight">Familias</h2>
              <span className="bg-rocoto-surface px-4 py-1.5 rounded-full text-rocoto-muted text-xs font-bold border border-rocoto-border">
                {families.length} CATEGORÍAS DETECTADAS
              </span>
            </div>
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-8">
              {filteredFamilies.map((f, idx) => (
                <div 
                  key={idx}
                  className="bg-rocoto-card text-rocoto-textDark rounded-[2.5rem] shadow-xl overflow-hidden hover:scale-[1.02] transition duration-300 flex flex-col"
                >
                  <div className="p-8 flex-grow">
                    <p className="text-xs font-black tracking-[0.25em] text-gray-400 uppercase">Familia / Hoja</p>
                    <h3 className="text-3xl font-black mt-2 leading-none uppercase">{f.name}</h3>
                    <div className="mt-8 flex items-center justify-between">
                      <span className="text-sm font-bold text-gray-500">{f.recipes.length} Recetas</span>
                      <button 
                        onClick={() => { setSelectedFamily(f); setSearchQuery(""); }}
                        className="bg-rocoto-yellow text-black font-black px-6 py-2.5 rounded-full hover:shadow-lg transition active:scale-95"
                      >
                        ABRIR
                      </button>
                    </div>
                  </div>
                </div>
              ))}
            </div>
          </div>
        )}

        {!isProcessing && currentView === AppState.RECIPE_LIST && selectedFamily && (
          <div className="animate-in fade-in slide-in-from-bottom-4 duration-500">
            <button
              onClick={() => setSelectedFamily(null)}
              className="flex items-center gap-2 text-rocoto-muted hover:text-rocoto-yellow font-bold text-sm mb-6 transition uppercase tracking-widest"
            >
              <ChevronLeft className="h-5 w-5" />
              VOLVER A CATEGORÍAS
            </button>
            <div className="mb-8">
              <h2 className="text-5xl font-black uppercase tracking-tighter">{selectedFamily.name}</h2>
              <p className="text-rocoto-muted mt-2 font-medium tracking-wide">
                Visualizando {filteredRecipes.length} recetas de esta sección
              </p>
            </div>
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-6">
              {filteredRecipes.map((r) => (
                <div
                  key={r.id}
                  className="bg-rocoto-card text-rocoto-textDark rounded-3xl overflow-hidden shadow-xl hover:shadow-2xl transition group flex flex-col"
                >
                  <div className="h-48 w-full bg-gray-100 relative overflow-hidden flex items-center justify-center">
                    {r.fotoUrl && r.fotoUrl !== "" ? (
                       <img 
                        src={r.fotoUrl.startsWith('http') ? r.fotoUrl : `./assets/images/${r.fotoUrl}`} 
                        className="w-full h-full object-cover group-hover:scale-110 transition duration-700" 
                        alt={r.nombre_receta}
                        onError={(e) => { (e.target as any).style.display = 'none'; }}
                      />
                    ) : (
                      <div className="flex flex-col items-center justify-center gap-2 text-gray-300">
                        <ImageIcon size={48} strokeWidth={1.5} />
                        <span className="text-[10px] font-black uppercase tracking-widest">Sin Imagen</span>
                      </div>
                    )}
                    <div className="absolute top-4 right-4 bg-black/70 backdrop-blur-md px-3 py-1.5 rounded-xl text-[10px] font-black text-white uppercase">
                      {r.ingredients.length} INSUMOS
                    </div>
                  </div>
                  <div className="p-6 flex-grow flex flex-col justify-between gap-4">
                    <h3 className="font-black text-xl leading-tight uppercase line-clamp-2">
                      {r.nombre_receta}
                    </h3>
                    <button 
                      onClick={() => setSelectedRecipe(r)}
                      className="w-full bg-rocoto-yellow text-black font-black py-3 rounded-2xl hover:bg-rocoto-yellow/90 transition"
                    >
                      VER DETALLE
                    </button>
                  </div>
                </div>
              ))}
            </div>
          </div>
        )}

        {!isProcessing && currentView === AppState.RECIPE_DETAIL && selectedRecipe && (
          <div className="animate-in fade-in zoom-in-95 duration-500">
             <button
              onClick={() => setSelectedRecipe(null)}
              className="flex items-center gap-2 text-rocoto-muted hover:text-rocoto-yellow font-bold text-sm mb-8 transition uppercase tracking-widest"
            >
              <ChevronLeft className="h-5 w-5" />
              VOLVER A {selectedRecipe.familia.toUpperCase()}
            </button>

            <div className="grid grid-cols-1 lg:grid-cols-12 gap-10 items-start">
              {/* Info Column */}
              <div className="lg:col-span-5 space-y-8">
                <div className="bg-rocoto-card text-rocoto-textDark rounded-[3rem] p-10 shadow-2xl">
                  <div className="text-[10px] font-black text-white bg-black inline-block px-4 py-1.5 rounded-full uppercase tracking-[0.2em] mb-6">
                    {selectedRecipe.familia}
                  </div>
                  <h1 className="text-5xl font-black leading-none mb-8 uppercase tracking-tighter">{selectedRecipe.nombre_receta}</h1>
                  
                  <div className="space-y-10">
                    <section>
                      <h4 className="text-gray-400 font-black text-xs uppercase tracking-[0.2em] flex items-center gap-2 mb-4">
                        <span className="w-2 h-2 bg-rocoto-yellow rounded-full"></span>
                        Descripción de la Carta
                      </h4>
                      <p className="text-gray-600 text-lg leading-relaxed italic font-medium">
                        {selectedRecipe.descripcionCarta}
                      </p>
                    </section>

                    <section>
                      <h4 className="text-gray-400 font-black text-xs uppercase tracking-[0.2em] flex items-center gap-2 mb-4">
                        <span className="w-2 h-2 bg-rocoto-yellow rounded-full"></span>
                        Proceso de Elaboración
                      </h4>
                      <div className="text-gray-700 text-sm leading-relaxed whitespace-pre-wrap font-medium bg-gray-50 p-6 rounded-3xl border border-gray-100">
                        {selectedRecipe.procesoElaboracion}
                      </div>
                    </section>
                  </div>
                </div>
              </div>

              {/* Table Column */}
              <div className="lg:col-span-7">
                <div className="bg-rocoto-card text-rocoto-textDark rounded-[3rem] overflow-hidden shadow-2xl">
                  <div className="bg-gray-50 px-10 py-8 border-b border-gray-100 flex items-center justify-between">
                    <h4 className="text-gray-900 font-black text-lg uppercase tracking-tight">Recetario de Insumos</h4>
                    <span className="bg-rocoto-yellow text-black text-[11px] font-black px-4 py-2 rounded-full uppercase shadow-md shadow-rocoto-yellow/20">
                      {selectedRecipe.ingredients.length} INGREDIENTES
                    </span>
                  </div>
                  <div className="overflow-x-auto">
                    <table className="w-full text-left">
                      <thead>
                        <tr className="bg-gray-50/50 text-gray-400 text-[10px] font-black uppercase tracking-widest">
                          <th className="px-10 py-6">Insumo / Artículo</th>
                          <th className="px-6 py-6">Und.</th>
                          <th className="px-10 py-6 text-right">Cant. Neta</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-gray-100">
                        {selectedRecipe.ingredients.map((ing, idx) => (
                          <tr key={idx} className="hover:bg-gray-50 transition duration-150">
                            <td className="px-10 py-7 text-lg font-black uppercase tracking-tight text-gray-900">
                              {ing.insumo || "—"}
                            </td>
                            <td className="px-6 py-7 text-xs font-bold text-gray-400 uppercase">
                              {ing.unidad || "—"}
                            </td>
                            <td className="px-10 py-7 text-2xl font-black text-right text-rocoto-yellow drop-shadow-sm" style={{ WebkitTextStroke: '1px rgba(0,0,0,0.1)' }}>
                              {typeof ing.cantidad === 'number' ? ing.cantidad.toLocaleString(undefined, { minimumFractionDigits: 3, maximumFractionDigits: 3 }) : (ing.cantidad || "0.000")}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                  {selectedRecipe.ingredients.length === 0 && (
                    <div className="py-20 text-center text-gray-300 font-black uppercase tracking-widest">
                      No se encontraron ingredientes para esta receta
                    </div>
                  )}
                </div>
              </div>
            </div>
          </div>
        )}
      </main>

      {/* Footer */}
      <footer className="py-12 px-6 border-t border-rocoto-border mt-auto bg-rocoto-surface">
        <div className="max-w-7xl mx-auto flex flex-col md:flex-row items-center justify-between gap-6">
          <div className="flex items-center gap-3 opacity-50">
             <Utensils size={20} className="text-rocoto-yellow" />
             <span className="text-xs font-black uppercase tracking-[0.3em]">HotWings Matriz Pro</span>
          </div>
          <p className="text-[10px] font-black text-rocoto-muted uppercase tracking-[0.4em]">
            © {new Date().getFullYear()} Rocoto Edition · Gestión de Recetarios Avanzada
          </p>
        </div>
      </footer>
    </div>
  );
};

export default App;
