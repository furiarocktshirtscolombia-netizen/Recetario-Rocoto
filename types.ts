
export interface Ingredient {
  insumo: string;
  unidad: string;
  cantidad: number | string;
  costo_linea?: number;
}

export interface Recipe {
  id: string;
  familia: string;
  nombre_receta: string;
  descripcionCarta?: string;
  procesoElaboracion?: string;
  fotoUrl?: string;
  ingredients: Ingredient[];
}

export interface Family {
  name: string;
  recipes: Recipe[];
}

export enum AppState {
  INITIAL = 'INITIAL',
  FAMILY_LIST = 'FAMILY_LIST',
  RECIPE_LIST = 'RECIPE_LIST',
  RECIPE_DETAIL = 'RECIPE_DETAIL'
}
