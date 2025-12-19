
import * as XLSX from 'xlsx';
import { SheetData } from '../types';

export const parseExcelFile = async (file: File): Promise<{ sheetNames: string[], workbook: XLSX.WorkBook }> => {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target?.result as ArrayBuffer);
        const workbook = XLSX.read(data, { type: 'array' });
        resolve({
          sheetNames: workbook.SheetNames,
          workbook
        });
      } catch (err) {
        reject(err);
      }
    };
    reader.onerror = (err) => reject(err);
    reader.readAsArrayBuffer(file);
  });
};

export const getSheetData = (workbook: XLSX.WorkBook, sheetName: string): SheetData => {
  const worksheet = workbook.Sheets[sheetName];
  // header: 1 gera um array de arrays (grade bruta)
  const grid: any[][] = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: "" });
  
  return {
    name: sheetName,
    grid: grid.length > 0 ? grid : [[]]
  };
};

export const downloadAsCSV = (data: SheetData) => {
  if (!data.grid || data.grid.length === 0) return;

  const worksheet = XLSX.utils.aoa_to_sheet(data.grid);
  const csvOutput = XLSX.utils.sheet_to_csv(worksheet);
  
  // UTF-8 com BOM para garantir acentuação correta no Excel
  const BOM = "\uFEFF";
  const blob = new Blob([BOM + csvOutput], { type: 'text/csv;charset=utf-8;' });
  
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.setAttribute('href', url);
  link.setAttribute('download', `${data.name.replace(/\s+/g, '_')}_tratado.csv`);
  link.style.visibility = 'hidden';
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  URL.revokeObjectURL(url);
};
