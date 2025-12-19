
import React, { useState } from 'react';
import { Upload, FileSpreadsheet, CheckCircle2, ChevronRight, Wand2, Download, Trash2, ArrowLeft, Loader2, Info, X, Filter, Search, RotateCcw } from 'lucide-react';
import { AppStep, SheetData } from './types';
import { parseExcelFile, getSheetData, downloadAsCSV } from './utils/excelUtils';
import { transformDataWithAI } from './services/geminiService';
import * as XLSX from 'xlsx';

const App: React.FC = () => {
  const [step, setStep] = useState<AppStep>(AppStep.UPLOAD);
  const [fileName, setFileName] = useState<string>('');
  const [availableSheets, setAvailableSheets] = useState<string[]>([]);
  const [selectedSheetNames, setSelectedSheetNames] = useState<string[]>([]);
  const [workbook, setWorkbook] = useState<XLSX.WorkBook | null>(null);
  const [processedData, setProcessedData] = useState<SheetData[]>([]);
  const [history, setHistory] = useState<SheetData[][]>([]);
  const [loading, setLoading] = useState<boolean>(false);
  const [aiPrompts, setAiPrompts] = useState<{ [key: string]: string }>({});
  
  const [columnFilters, setColumnFilters] = useState<{ [key: string]: { [key: number]: string } }>({});
  const [filterVisible, setFilterVisible] = useState<{ [key: string]: { [key: number]: boolean } }>({});

  const recordHistory = () => {
    // Deep copy current state
    const snapshot = processedData.map(sheet => ({
      ...sheet,
      grid: sheet.grid.map(row => [...row])
    }));
    setHistory(prev => [snapshot, ...prev].slice(0, 20));
  };

  const handleUndo = () => {
    if (history.length === 0) return;
    const [previousState, ...remainingHistory] = history;
    setProcessedData(previousState);
    setHistory(remainingHistory);
  };

  const handleFileUpload = async (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (!file) return;

    setLoading(true);
    setFileName(file.name);
    try {
      const { sheetNames, workbook: wb } = await parseExcelFile(file);
      setAvailableSheets(sheetNames);
      setWorkbook(wb);
      setStep(AppStep.SELECT_SHEETS);
    } catch (error) {
      alert("Erro ao ler o arquivo Excel.");
      console.error(error);
    } finally {
      setLoading(false);
    }
  };

  const toggleSheetSelection = (name: string) => {
    setSelectedSheetNames(prev => 
      prev.includes(name) ? prev.filter(n => n !== name) : [...prev, name]
    );
  };

  const proceedToRefinement = () => {
    if (selectedSheetNames.length === 0 || !workbook) return;
    const data = selectedSheetNames.map(name => getSheetData(workbook, name));
    setProcessedData(data);
    setHistory([]); // Limpa histórico ao carregar novas planilhas
    setStep(AppStep.REFINE_DATA);
  };

  const handleAiRefinement = async (sheetIndex: number) => {
    const sheet = processedData[sheetIndex];
    const prompt = aiPrompts[sheet.name];
    if (!prompt) return;

    setLoading(true);
    try {
      const result = await transformDataWithAI(prompt, sheet.grid);
      recordHistory(); // Salva antes de aplicar a mudança da IA
      setProcessedData(prev => {
        const next = [...prev];
        next[sheetIndex] = { ...sheet, grid: result.grid };
        return next;
      });
      setAiPrompts(prev => ({ ...prev, [sheet.name]: '' }));
    } catch (error) {
      alert("A IA não conseguiu processar esta instrução.");
      console.error(error);
    } finally {
      setLoading(false);
    }
  };

  const deleteColumn = (sheetIndex: number, colIndex: number) => {
    if (!confirm("Excluir esta coluna de todas as linhas?")) return;

    recordHistory(); // Salva antes de deletar a coluna

    setProcessedData(prev => {
      const newData = [...prev];
      const sheet = { ...newData[sheetIndex] };
      sheet.grid = sheet.grid.map(row => row.filter((_, i) => i !== colIndex));
      newData[sheetIndex] = sheet;
      return newData;
    });

    setColumnFilters(prev => {
      const sheetName = processedData[sheetIndex].name;
      const oldFilters = prev[sheetName] || {};
      const newFilters: { [key: number]: string } = {};
      Object.keys(oldFilters).forEach(key => {
        const k = parseInt(key);
        if (k < colIndex) newFilters[k] = oldFilters[k];
        if (k > colIndex) newFilters[k - 1] = oldFilters[k];
      });
      return { ...prev, [sheetName]: newFilters };
    });
  };

  const deleteRow = (sheetIndex: number, rowIdxInGrid: number) => {
    if (!confirm("Excluir esta linha?")) return;

    recordHistory(); // Salva antes de deletar a linha

    setProcessedData(prev => {
      const newData = [...prev];
      const sheet = { ...newData[sheetIndex] };
      sheet.grid = sheet.grid.filter((_, i) => i !== rowIdxInGrid);
      newData[sheetIndex] = sheet;
      return newData;
    });
  };

  const updateFilter = (sheetName: string, colIndex: number, value: string) => {
    setColumnFilters(prev => ({
      ...prev,
      [sheetName]: { ...(prev[sheetName] || {}), [colIndex]: value }
    }));
  };

  const toggleFilterInput = (sheetName: string, colIndex: number) => {
    setFilterVisible(prev => ({
      ...prev,
      [sheetName]: { ...(prev[sheetName] || {}), [colIndex]: !prev[sheetName]?.[colIndex] }
    }));
  };

  const getFilteredItems = (sheet: SheetData) => {
    const filters = columnFilters[sheet.name] || {};
    const headers = sheet.grid[0] || [];
    const dataRows = sheet.grid.slice(1);

    const filtered = dataRows.filter(row => {
      return Object.entries(filters).every(([colIdx, text]) => {
        if (!text) return true;
        const val = String(row[parseInt(colIdx)] || '').toLowerCase();
        return val.includes(text.toLowerCase());
      });
    });

    return { headers, filtered };
  };

  const resetToUpload = () => {
    setStep(AppStep.UPLOAD);
    setFileName('');
    setAvailableSheets([]);
    setSelectedSheetNames([]);
    setWorkbook(null);
    setProcessedData([]);
    setHistory([]);
    setAiPrompts({});
    setColumnFilters({});
    setFilterVisible({});
  };

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 pb-12">
      <header className="bg-white border-b border-slate-200 sticky top-0 z-30 shadow-sm">
        <div className="max-w-6xl mx-auto px-4 h-16 flex items-center justify-between">
          <div className="flex items-center gap-2 font-bold text-indigo-600 text-xl tracking-tight">
            <FileSpreadsheet size={28} />
            <span>Excel AI Refiner</span>
          </div>
          {step !== AppStep.UPLOAD && (
            <button onClick={resetToUpload} className="text-sm font-medium text-slate-500 hover:text-red-600 flex items-center gap-1 transition-colors">
              <Trash2 size={16} /> Reiniciar
            </button>
          )}
        </div>
      </header>

      <main className="max-w-6xl mx-auto px-4 mt-8">
        <div className="flex items-center justify-center mb-10">
          <div className="flex items-center gap-4">
            <div className={`flex items-center gap-2 ${step >= AppStep.UPLOAD ? 'text-indigo-600' : 'text-slate-400'}`}>
              <div className={`w-8 h-8 rounded-full flex items-center justify-center border-2 ${step >= AppStep.UPLOAD ? 'border-indigo-600 bg-indigo-50 font-bold' : 'border-slate-300'}`}>1</div>
              <span className="hidden sm:inline font-semibold">Upload</span>
            </div>
            <div className={`h-px w-12 ${step > AppStep.UPLOAD ? 'bg-indigo-600' : 'bg-slate-300'}`} />
            <div className={`flex items-center gap-2 ${step >= AppStep.SELECT_SHEETS ? 'text-indigo-600' : 'text-slate-400'}`}>
              <div className={`w-8 h-8 rounded-full flex items-center justify-center border-2 ${step >= AppStep.SELECT_SHEETS ? 'border-indigo-600 bg-indigo-50 font-bold' : 'border-slate-300'}`}>2</div>
              <span className="hidden sm:inline font-semibold">Planilhas</span>
            </div>
            <div className={`h-px w-12 ${step > AppStep.SELECT_SHEETS ? 'bg-indigo-600' : 'bg-slate-300'}`} />
            <div className={`flex items-center gap-2 ${step >= AppStep.REFINE_DATA ? 'text-indigo-600' : 'text-slate-400'}`}>
              <div className={`w-8 h-8 rounded-full flex items-center justify-center border-2 ${step >= AppStep.REFINE_DATA ? 'border-indigo-600 bg-indigo-50 font-bold' : 'border-slate-300'}`}>3</div>
              <span className="hidden sm:inline font-semibold">Refinar</span>
            </div>
          </div>
        </div>

        {step === AppStep.UPLOAD && (
          <div className="max-w-xl mx-auto animate-in fade-in duration-500">
            <div className="bg-white border-2 border-dashed border-slate-300 rounded-3xl p-16 text-center hover:border-indigo-400 transition-all group relative">
              <input type="file" accept=".xlsx, .xls" onChange={handleFileUpload} className="absolute inset-0 w-full h-full opacity-0 cursor-pointer" disabled={loading} />
              <div className="flex flex-col items-center">
                <div className="w-20 h-20 bg-indigo-50 text-indigo-600 rounded-full flex items-center justify-center mb-6 group-hover:scale-110 transition-transform">
                  {loading ? <Loader2 size={40} className="animate-spin" /> : <Upload size={40} />}
                </div>
                <h2 className="text-2xl font-bold mb-2">Selecione seu arquivo</h2>
                <p className="text-slate-500">Arraste um arquivo Excel (.xlsx ou .xls) para começar</p>
              </div>
            </div>
          </div>
        )}

        {step === AppStep.SELECT_SHEETS && (
          <div className="max-w-2xl mx-auto animate-in slide-in-from-bottom-4 duration-500">
            <div className="bg-white rounded-3xl shadow-xl border border-slate-200 overflow-hidden">
              <div className="p-8 border-b border-slate-100 bg-slate-50 flex justify-between items-center">
                <div>
                  <h2 className="text-xl font-bold">Quais planilhas exportar?</h2>
                  <p className="text-sm text-slate-500 font-medium">{fileName}</p>
                </div>
                <div className="bg-white px-4 py-1.5 rounded-full border border-slate-200 text-sm font-bold text-indigo-600">
                  {selectedSheetNames.length} selecionadas
                </div>
              </div>
              <div className="p-8 grid grid-cols-1 gap-3 max-h-80 overflow-y-auto">
                {availableSheets.map(name => (
                  <label key={name} className={`flex items-center gap-4 p-4 rounded-2xl border-2 transition-all cursor-pointer ${selectedSheetNames.includes(name) ? 'border-indigo-600 bg-indigo-50' : 'border-slate-100 hover:border-slate-300'}`}>
                    <input type="checkbox" checked={selectedSheetNames.includes(name)} onChange={() => toggleSheetSelection(name)} className="w-5 h-5 rounded text-indigo-600" />
                    <span className="font-bold text-slate-700">{name}</span>
                  </label>
                ))}
              </div>
              <div className="p-8 bg-slate-50 border-t border-slate-100 flex justify-between">
                <button onClick={() => setStep(AppStep.UPLOAD)} className="flex items-center gap-2 font-bold text-slate-600 hover:text-slate-900 transition-colors">
                  <ArrowLeft size={18} /> Voltar
                </button>
                <button onClick={proceedToRefinement} disabled={selectedSheetNames.length === 0} className="bg-indigo-600 text-white px-8 py-3 rounded-2xl font-bold hover:bg-indigo-700 disabled:opacity-50 transition-all flex items-center gap-2 shadow-lg shadow-indigo-100">
                  Tratar Dados <ChevronRight size={20} />
                </button>
              </div>
            </div>
          </div>
        )}

        {step === AppStep.REFINE_DATA && (
          <div className="space-y-8 animate-in fade-in duration-700">
            <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4 bg-indigo-600 p-6 rounded-3xl text-white shadow-xl shadow-indigo-100">
              <div>
                <h2 className="text-2xl font-black">Refinar e Exportar</h2>
                <p className="opacity-90 font-medium">Revise os dados e use a IA para transformar suas planilhas.</p>
              </div>
              <div className="flex items-center gap-3">
                <button 
                  onClick={handleUndo}
                  disabled={history.length === 0}
                  className={`flex items-center gap-2 px-4 py-2 rounded-xl font-bold transition-all shadow-sm ${
                    history.length > 0 
                      ? 'bg-white text-indigo-600 hover:bg-indigo-50' 
                      : 'bg-white/20 text-white/50 cursor-not-allowed shadow-none'
                  }`}
                  title="Desfazer última alteração"
                >
                  <RotateCcw size={18} />
                  Desfazer ({history.length})
                </button>
                <button 
                  onClick={() => setStep(AppStep.SELECT_SHEETS)}
                  className="bg-white/10 hover:bg-white/20 text-white px-4 py-2 rounded-xl font-bold backdrop-blur-sm transition-colors border border-white/20"
                >
                  Alterar Seleção
                </button>
              </div>
            </div>

            {processedData.map((sheet, sIdx) => {
              const { headers, filtered } = getFilteredItems(sheet);
              const isFiltered = Object.keys(columnFilters[sheet.name] || {}).length > 0;

              return (
                <div key={sheet.name} className="bg-white rounded-3xl shadow-sm border border-slate-200 overflow-hidden">
                  <div className="p-6 border-b border-slate-100 flex flex-col sm:flex-row justify-between items-center gap-4 bg-white">
                    <div className="flex items-center gap-4">
                      <div className="w-12 h-12 bg-indigo-100 text-indigo-600 rounded-2xl flex items-center justify-center font-black text-xl">
                        {sIdx + 1}
                      </div>
                      <div>
                        <h3 className="text-xl font-black text-slate-800">{sheet.name}</h3>
                        <p className="text-xs font-bold text-slate-400 uppercase tracking-widest">
                          {sheet.grid.length} Linhas Totais • {headers.length} Colunas
                        </p>
                      </div>
                    </div>
                    <button onClick={() => downloadAsCSV(sheet)} className="bg-emerald-600 text-white px-6 py-2.5 rounded-xl font-bold hover:bg-emerald-700 flex items-center gap-2 shadow-lg shadow-emerald-50 transition-all">
                      <Download size={18} /> Exportar CSV
                    </button>
                  </div>

                  <div className="p-6 grid grid-cols-1 lg:grid-cols-3 gap-8">
                    <div className="lg:col-span-2 space-y-4">
                      <div className="flex justify-between items-center">
                        <h4 className="text-xs font-black text-slate-400 uppercase flex items-center gap-2">
                          <Info size={14} /> Preview (Top 10 {isFiltered ? 'Filtrados' : ''})
                        </h4>
                        {isFiltered && (
                          <button onClick={() => setColumnFilters(f => ({ ...f, [sheet.name]: {} }))} className="text-xs font-bold text-indigo-600 hover:underline">
                            Limpar Filtros
                          </button>
                        )}
                      </div>
                      
                      <div className="overflow-x-auto border border-slate-100 rounded-2xl shadow-inner bg-slate-50/30">
                        <table className="w-full text-left text-sm border-collapse">
                          <thead>
                            <tr className="bg-slate-100/80">
                              <th className="p-3 border-b border-slate-200 text-center text-slate-400 w-12 text-[10px] font-black italic">#</th>
                              {headers.map((h, hIdx) => (
                                <th key={hIdx} className="p-3 border-b border-slate-200 group min-w-[120px]">
                                  <div className="flex flex-col gap-2">
                                    <div className="flex items-center justify-between">
                                      <span className="font-bold text-slate-700 truncate mr-2" title={String(h)}>{String(h || '(Vazio)')}</span>
                                      <div className="flex items-center gap-1 opacity-0 group-hover:opacity-100 transition-opacity">
                                        <button onClick={() => toggleFilterInput(sheet.name, hIdx)} className={`p-1 rounded-lg ${columnFilters[sheet.name]?.[hIdx] ? 'bg-indigo-100 text-indigo-600' : 'hover:bg-indigo-50 text-slate-400 hover:text-indigo-600'}`}>
                                          <Filter size={14} fill={columnFilters[sheet.name]?.[hIdx] ? "currentColor" : "none"} />
                                        </button>
                                        <button onClick={() => deleteColumn(sIdx, hIdx)} className="p-1 rounded-lg hover:bg-red-50 text-slate-400 hover:text-red-500" title="Excluir Coluna">
                                          <Trash2 size={14} />
                                        </button>
                                      </div>
                                    </div>
                                    {filterVisible[sheet.name]?.[hIdx] && (
                                      <div className="relative animate-in slide-in-from-top-1">
                                        <input 
                                          autoFocus
                                          className="w-full pl-7 pr-2 py-1.5 text-xs bg-white border border-indigo-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-400"
                                          placeholder="Filtrar..."
                                          value={columnFilters[sheet.name]?.[hIdx] || ''}
                                          onChange={e => updateFilter(sheet.name, hIdx, e.target.value)}
                                        />
                                        <Search size={12} className="absolute left-2 top-2.5 text-slate-400" />
                                      </div>
                                    )}
                                  </div>
                                </th>
                              ))}
                            </tr>
                          </thead>
                          <tbody>
                            {sheet.grid.slice(0, 11).map((row, rIdx) => (
                              <tr key={`row-${rIdx}`} className={`group hover:bg-white transition-colors ${rIdx === 0 ? 'bg-indigo-50/30' : ''}`}>
                                <td className="p-3 border-b border-slate-100 text-center">
                                  <div className="flex items-center justify-center">
                                    <span className="group-hover:hidden text-[10px] font-bold text-slate-400 italic">
                                      {rIdx === 0 ? 'HEADER' : rIdx}
                                    </span>
                                    <button 
                                      onClick={() => deleteRow(sIdx, rIdx)}
                                      className="hidden group-hover:flex p-1.5 bg-red-500 text-white rounded-lg hover:scale-110 transition-all shadow-md"
                                      title="Excluir Linha"
                                    >
                                      <X size={12} strokeWidth={4} />
                                    </button>
                                  </div>
                                </td>
                                {row.map((cell, cIdx) => (
                                  <td key={cIdx} className={`p-3 border-b border-slate-100 truncate max-w-[150px] ${rIdx === 0 ? 'font-black text-indigo-900' : 'text-slate-600'}`}>
                                    {cell !== null && cell !== undefined ? String(cell) : '-'}
                                  </td>
                                ))}
                              </tr>
                            ))}
                          </tbody>
                        </table>
                        {sheet.grid.length > 11 && (
                          <div className="p-3 text-center text-xs font-bold text-slate-400 italic bg-slate-50">
                            Mais {sheet.grid.length - 11} linhas ocultas no preview...
                          </div>
                        )}
                      </div>
                    </div>

                    <div className="bg-slate-50 rounded-3xl p-6 border border-slate-200 h-fit space-y-6">
                      <div className="flex items-center gap-3">
                        <div className="w-10 h-10 bg-indigo-600 text-white rounded-xl flex items-center justify-center shadow-lg shadow-indigo-100">
                          <Wand2 size={20} />
                        </div>
                        <h4 className="font-black text-slate-800 uppercase text-xs tracking-widest">Ações da Inteligência Artificial</h4>
                      </div>
                      <textarea 
                        className="w-full h-32 p-4 rounded-2xl border border-slate-200 outline-none focus:ring-2 focus:ring-indigo-500 text-sm placeholder:text-slate-400 transition-all bg-white"
                        placeholder="Ex: 'Remova as 3 primeiras linhas de lixo', 'Formate os preços com R$', 'Crie uma coluna com o nome completo'..."
                        value={aiPrompts[sheet.name] || ''}
                        onChange={e => setAiPrompts(p => ({ ...p, [sheet.name]: e.target.value }))}
                      />
                      <button 
                        onClick={() => handleAiRefinement(sIdx)}
                        disabled={loading || !aiPrompts[sheet.name]}
                        className="w-full bg-indigo-600 text-white py-4 rounded-2xl font-black hover:bg-indigo-700 disabled:opacity-50 transition-all flex items-center justify-center gap-2 shadow-xl shadow-indigo-100"
                      >
                        {loading ? <Loader2 size={20} className="animate-spin" /> : "EXECUTAR MÁGICA IA"}
                      </button>
                      <p className="text-[10px] text-center font-bold text-slate-400 uppercase leading-relaxed">
                        A IA usará a primeira linha atual como cabeçalho para as transformações.
                      </p>
                    </div>
                  </div>
                </div>
              );
            })}
          </div>
        )}
      </main>

      {loading && (
        <div className="fixed inset-0 bg-slate-900/40 backdrop-blur-md z-50 flex flex-col items-center justify-center animate-in fade-in duration-300">
          <div className="bg-white p-12 rounded-[40px] shadow-2xl flex flex-col items-center border border-white/20">
            <div className="relative mb-8">
              <Loader2 size={64} className="text-indigo-600 animate-spin" />
              <Wand2 size={24} className="text-indigo-400 absolute top-1/2 left-1/2 -translate-x-1/2 -translate-y-1/2" />
            </div>
            <h3 className="text-2xl font-black text-slate-800 mb-2">Refinando Dados</h3>
            <p className="text-slate-500 font-medium text-center max-w-[200px]">A IA está reestruturando sua planilha agora...</p>
          </div>
        </div>
      )}
    </div>
  );
};

export default App;
