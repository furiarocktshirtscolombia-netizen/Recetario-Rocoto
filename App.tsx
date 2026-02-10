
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

  return (
    <div className="min-h-screen bg-hw-bg flex flex-col font-sans">
      {/* Header */}
      <header className="bg-hw-surface border-b border-hw-border px-6 py-4 sticky top-0 z-50 flex flex-col sm:flex-row items-center justify-between gap-4">
        <div className="flex items-center gap-3 cursor-pointer" onClick={() => { setSelectedFamily(null); setSelectedRecipe(null); setSearchQuery(""); }}>
          <div className="bg-hw-orange p-2 rounded-xl">
            <Utensils className="text-white h-6 w-6" />
          </div>
          <div className="font-black tracking-tighter text-2xl uppercase">
            HOTWINGS<span className="text-hw-orange">MATRIZ</span>
          </div>
        </div>

        <div className="flex items-center gap-4 w-full sm:w-auto">
          {currentView !== AppState.INITIAL && (
            <div className="relative flex-grow sm:flex-grow-0">
              <Search className="absolute left-3 top-1/2 -translate-y-1/2 text-hw-muted h-4 w-4" />
              <input
                type="text"
                placeholder="Buscar recetas o insumos..."
                className="bg-hw-surface2 border border-hw-border rounded-xl pl-10 pr-4 py-2 w-full sm:w-64 text-sm focus:border-hw-orange outline-none transition"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
              />
            </div>
          )}

          <label className="flex items-center gap-2 bg-hw-orange hover:bg-hw-orange2 text-white font-bold text-sm px-4 py-2 rounded-xl transition cursor-pointer whitespace-nowrap shadow-lg shadow-hw-orange/20">
            <Upload className="h-4 w-4" />
            <span>{families.length > 0 ? 'ACTUALIZAR EXCEL' : 'CARGAR EXCEL'}</span>
            <input type="file" accept=".xlsx, .xls" className="hidden" onChange={handleFileUpload} />
          </label>
        </div>
      </header>

      {/* Main Content */}
      <main className="flex-grow p-4 sm:p-8 max-w-7xl mx-auto w-full">
        {isProcessing && (
          <div className="flex flex-col items-center justify-center py-20 space-y-4">
            <div className="w-12 h-12 border-4 border-hw-orange border-t-transparent rounded-full animate-spin"></div>
            <p className="text-hw-muted font-medium animate-pulse">Procesando matriz de costos...</p>
          </div>
        )}

        {!isProcessing && currentView === AppState.INITIAL && (
          <div className="flex flex-col items-center justify-center py-20 text-center max-w-lg mx-auto">
            <div className="bg-hw-surface2 p-6 rounded-3xl mb-8 border border-hw-border">
              <Clipboard className="h-16 w-16 text-hw-orange mx-auto mb-4" />
              <h1 className="text-3xl font-black mb-4">Bienvenido a Matriz Pro</h1>
              <p className="text-hw-muted leading-relaxed">
                Sincroniza tu archivo Excel "Matriz de costos Malanga" para visualizar todas las familias de productos, 
                recetas, procesos de elaboración y costos actualizados en una interfaz moderna.
              </p>
            </div>
            <label className="bg-hw-surface hover:border-hw-orange border-2 border-dashed border-hw-border p-12 rounded-3xl w-full cursor-pointer transition flex flex-col items-center group">
              <Upload className="h-12 w-12 text-hw-muted group-hover:text-hw-orange transition mb-4" />
              <span className="text-hw-text font-bold">Haz clic aquí para seleccionar tu archivo Excel</span>
              <span className="text-hw-muted text-xs mt-2 uppercase tracking-widest">Soporta .xlsx y .xls</span>
              <input type="file" accept=".xlsx, .xls" className="hidden" onChange={handleFileUpload} />
            </label>
          </div>
        )}

        {!isProcessing && currentView === AppState.FAMILY_LIST && (
          <div>
            <div className="flex items-center justify-between mb-8">
              <h2 className="text-4xl font-black uppercase tracking-tight">Familias</h2>
              <span className="bg-hw-surface2 px-3 py-1 rounded-full text-hw-muted text-xs font-bold border border-hw-border">
                {families.length} CATEGORÍAS
              </span>
            </div>
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-6">
              {filteredFamilies.map((f, idx) => (
                <button
                  key={idx}
                  onClick={() => { setSelectedFamily(f); setSearchQuery(""); }}
                  className="bg-hw-surface border border-hw-border rounded-3xl p-6 text-left hover:border-hw-orange hover:shadow-2xl hover:shadow-hw-orange/5 transition group relative overflow-hidden"
                >
                  <div className="absolute -right-4 -bottom-4 opacity-5 group-hover:opacity-10 transition">
                    <Utensils size={100} />
                  </div>
                  <div className="text-xs font-black text-hw-orange uppercase tracking-[0.2em] mb-2">Familia</div>
                  <div className="text-2xl font-black mb-1 group-hover:text-hw-orange transition">{f.name}</div>
                  <div className="text-hw-muted text-sm font-medium">{f.recipes.length} Recetas</div>
                </button>
              ))}
            </div>
          </div>
        )}

        {!isProcessing && currentView === AppState.RECIPE_LIST && selectedFamily && (
          <div className="animate-in fade-in slide-in-from-bottom-4 duration-500">
            <button
              onClick={() => setSelectedFamily(null)}
              className="flex items-center gap-2 text-hw-muted hover:text-hw-orange font-bold text-sm mb-6 transition"
            >
              <ChevronLeft className="h-4 w-4" />
              VOLVER A FAMILIAS
            </button>
            <div className="flex items-end justify-between mb-8">
              <div>
                <h2 className="text-4xl font-black uppercase tracking-tight">{selectedFamily.name}</h2>
                <p className="text-hw-muted mt-2">{filteredRecipes.length} recetas en esta categoría</p>
              </div>
            </div>
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-6">
              {filteredRecipes.map((r) => (
                <button
                  key={r.id}
                  onClick={() => setSelectedRecipe(r)}
                  className="bg-hw-surface border border-hw-border rounded-3xl overflow-hidden text-left hover:border-hw-orange hover:shadow-2xl hover:shadow-hw-orange/5 transition flex flex-col h-full group"
                >
                  <div className="h-48 w-full bg-hw-surface2 relative flex items-center justify-center overflow-hidden">
                    {r.fotoUrl ? (
                       <img 
                        src={r.fotoUrl.startsWith('http') ? r.fotoUrl : `/images/${r.fotoUrl}`} 
                        className="w-full h-full object-cover group-hover:scale-105 transition duration-500" 
                        alt={r.nombre_receta}
                        onError={(e) => {
                          const target = e.target as HTMLImageElement;
                          target.src = "https://picsum.photos/400/300?grayscale&blur=2";
                        }}
                      />
                    ) : (
                      <div className="flex flex-col items-center gap-2 text-hw-border">
                        <ImageIcon size={48} />
                        <span className="text-[10px] font-black uppercase tracking-widest">Sin Imagen</span>
                      </div>
                    )}
                    <div className="absolute top-4 right-4 bg-hw-bg/80 backdrop-blur-md px-2 py-1 rounded-lg text-[10px] font-black border border-white/10">
                      {r.ingredients.length} INSUMOS
                    </div>
                  </div>
                  <div className="p-5 flex-grow">
                    <h3 className="font-black text-lg leading-tight group-hover:text-hw-orange transition line-clamp-2 uppercase">
                      {r.nombre_receta}
                    </h3>
                  </div>
                </button>
              ))}
            </div>
            {filteredRecipes.length === 0 && (
              <div className="text-center py-20 bg-hw-surface2 rounded-3xl border border-dashed border-hw-border">
                <p className="text-hw-muted font-bold">No se encontraron recetas con "{searchQuery}"</p>
              </div>
            )}
          </div>
        )}

        {!isProcessing && currentView === AppState.RECIPE_DETAIL && selectedRecipe && (
          <div className="animate-in fade-in zoom-in-95 duration-500">
             <button
              onClick={() => setSelectedRecipe(null)}
              className="flex items-center gap-2 text-hw-muted hover:text-hw-orange font-bold text-sm mb-8 transition"
            >
              <ChevronLeft className="h-4 w-4" />
              VOLVER A {selectedRecipe.familia.toUpperCase()}
            </button>

            <div className="grid grid-cols-1 lg:grid-cols-12 gap-8 items-start">
              {/* Info Column */}
              <div className="lg:col-span-4 space-y-6">
                <div className="bg-hw-surface border border-hw-border rounded-[2.5rem] p-8 shadow-xl">
                  <div className="text-xs font-black text-hw-orange uppercase tracking-[0.3em] mb-3">Familia / {selectedRecipe.familia}</div>
                  <h1 className="text-4xl font-black leading-none mb-6 uppercase tracking-tighter">{selectedRecipe.nombre_receta}</h1>
                  
                  {selectedRecipe.fotoUrl && (
                    <div className="rounded-3xl overflow-hidden mb-6 border border-hw-border">
                      <img 
                        src={selectedRecipe.fotoUrl.startsWith('http') ? selectedRecipe.fotoUrl : `/images/${selectedRecipe.fotoUrl}`} 
                        className="w-full h-auto" 
                        alt={selectedRecipe.nombre_receta}
                        onError={(e) => {
                          const target = e.target as HTMLImageElement;
                          target.style.display = 'none';
                        }}
                      />
                    </div>
                  )}

                  {selectedRecipe.descripcionCarta && (
                    <div className="space-y-3">
                      <h4 className="text-hw-orange font-black text-xs uppercase tracking-widest flex items-center gap-2">
                        <span className="w-1 h-1 bg-hw-orange rounded-full"></span>
                        Descripción de Carta
                      </h4>
                      <p className="text-hw-text/80 text-sm leading-relaxed italic">
                        "{selectedRecipe.descripcionCarta}"
                      </p>
                    </div>
                  )}
                </div>

                {selectedRecipe.procesoElaboracion && (
                  <div className="bg-hw-surface border border-hw-border rounded-[2.5rem] p-8">
                    <h4 className="text-hw-orange font-black text-xs uppercase tracking-widest mb-4 flex items-center gap-2">
                      <Clipboard className="h-4 w-4" />
                      Proceso de Elaboración
                    </h4>
                    <div className="whitespace-pre-wrap text-sm text-hw-text/90 leading-relaxed font-medium">
                      {selectedRecipe.procesoElaboracion}
                    </div>
                  </div>
                )}
              </div>

              {/* Table Column */}
              <div className="lg:col-span-8">
                <div className="bg-hw-surface border border-hw-border rounded-[2.5rem] overflow-hidden shadow-xl">
                  <div className="bg-hw-surface2 px-8 py-5 border-b border-hw-border flex items-center justify-between">
                    <h4 className="text-hw-orange font-black text-xs uppercase tracking-widest">Lista de Ingredientes</h4>
                    <span className="text-hw-muted text-[10px] font-black">{selectedRecipe.ingredients.length} ITEMS</span>
                  </div>
                  <div className="overflow-x-auto">
                    <table className="w-full text-left">
                      <thead>
                        <tr className="bg-hw-surface2 text-hw-muted text-[10px] font-black uppercase tracking-widest">
                          <th className="px-8 py-4">Insumo</th>
                          <th className="px-4 py-4">Unidad</th>
                          <th className="px-8 py-4 text-right">Cantidad</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-hw-border/30">
                        {selectedRecipe.ingredients.map((ing, idx) => (
                          <tr key={idx} className="hover:bg-hw-surface2/50 transition duration-150">
                            <td className="px-8 py-5 text-sm font-bold text-hw-text">{ing.insumo}</td>
                            <td className="px-4 py-5 text-xs font-bold text-hw-muted uppercase">{ing.unidad}</td>
                            <td className="px-8 py-5 text-sm font-mono text-right text-hw-orange font-black">
                              {typeof ing.cantidad === 'number' ? ing.cantidad.toFixed(3) : ing.cantidad}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              </div>
            </div>
          </div>
        )}
      </main>

      {/* Footer */}
      <footer className="py-8 px-6 border-t border-hw-border mt-auto">
        <div className="max-w-7xl mx-auto flex flex-col md:flex-row items-center justify-between gap-4">
          <div className="flex items-center gap-2 opacity-30">
             <Utensils size={16} />
             <span className="text-[10px] font-black uppercase tracking-widest">Matriz Malanga Edition</span>
          </div>
          <p className="text-[10px] font-bold text-hw-muted uppercase tracking-widest">
            © {new Date().getFullYear()} HotWings Pro · Gestión de Costos y Recetarios
          </p>
        </div>
      </footer>
    </div>
  );
};

export default App;
