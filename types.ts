
export interface SheetData {
  name: string;
  grid: any[][]; // A primeira linha (grid[0]) é sempre o cabeçalho atual
}

export enum AppStep {
  UPLOAD,
  SELECT_SHEETS,
  REFINE_DATA
}

export interface TransformationResponse {
  grid: any[][];
  explanation: string;
}
