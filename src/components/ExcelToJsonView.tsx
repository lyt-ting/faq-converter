import React, { useState, useRef, useCallback } from 'react';
import { UploadCloud, FileSpreadsheet, X, AlertCircle } from 'lucide-react';
import { parseExcelAnalysis, generateJsonZip, SheetConfig } from '../lib/excelParser';
import ExcelJS from 'exceljs';

export default function ExcelToJsonView() {
  const [workbook, setWorkbook] = useState<ExcelJS.Workbook | null>(null);
  const [sheets, setSheets] = useState<SheetConfig[]>([]);
  const [isDragging, setIsDragging] = useState(false);
  const [isGenerating, setIsGenerating] = useState(false);
  const [errorGlobal, setErrorGlobal] = useState<string | null>(null);
  const [fileName, setFileName] = useState<string>('');
  const [exportFileName, setExportFileName] = useState<string>('');
  const fileInputRef = useRef<HTMLInputElement>(null);

  const processFile = async (file: File) => {
    setErrorGlobal(null);
    setFileName(file.name);
    setExportFileName(file.name.replace(/\.[^/.]+$/, "") + "_json");
    try {
      const result = await parseExcelAnalysis(file);
      setWorkbook(result.workbook);
      setSheets(result.sheets);
    } catch (err: any) {
      setErrorGlobal('無法解析 Excel 檔案');
      setWorkbook(null);
      setSheets([]);
    }
  };

  const onDragOver = useCallback((e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(true);
  }, []);

  const onDragLeave = useCallback((e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
  }, []);

  const onDrop = useCallback((e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
    if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
      processFile(e.dataTransfer.files[0]);
    }
  }, []);

  const handleFileInput = (e: React.ChangeEvent<HTMLInputElement>) => {
    if (e.target.files && e.target.files.length > 0) {
      processFile(e.target.files[0]);
    }
    if (fileInputRef.current) {
      fileInputRef.current.value = '';
    }
  };

  const handleRemoveFile = () => {
    setWorkbook(null);
    setSheets([]);
    setFileName('');
    setExportFileName('');
  };

  const toggleInclude = (idx: number) => {
    setSheets(prev => prev.map((s, i) => i === idx ? { ...s, include: !s.include } : s));
  };

  const updateCategory = (idx: number, newCategory: string) => {
    setSheets(prev => prev.map((s, i) => i === idx ? { ...s, category: newCategory } : s));
  };

  const handleGenerate = async () => {
    if (!workbook) return;
    try {
      setIsGenerating(true);
      setErrorGlobal(null);
      const baseName = exportFileName || fileName.replace(/\.[^/.]+$/, "") + "_json";
      await generateJsonZip(workbook, sheets, baseName);
    } catch (err: any) {
      setErrorGlobal(err.message || '產生 JSON 發生錯誤');
    } finally {
      setIsGenerating(false);
    }
  };

  return (
    <div className="flex flex-col md:flex-row gap-6 lg:gap-8 h-full min-h-0">
      {/* Left Column: Upload Section */}
      <div className="w-full md:w-5/12 flex flex-col gap-6 shrink-0 md:overflow-y-auto p-1">
        <div 
          className={`flex-1 bg-white border-2 border-dashed rounded-lg flex flex-col items-center justify-center p-8 text-center transition-colors cursor-pointer min-h-[300px] ${
            isDragging 
              ? 'border-[#115A92] bg-[#eff4f8]' 
              : 'border-slate-300 hover:border-[#115A92] hover:bg-slate-50'
          }`}
          onDragOver={onDragOver}
          onDragLeave={onDragLeave}
          onDrop={onDrop}
          onClick={() => fileInputRef.current?.click()}
        >
          <input 
            type="file" 
            accept=".xlsx" 
            className="hidden" 
            ref={fileInputRef}
            onChange={handleFileInput}
          />
          <div className="w-16 h-16 bg-slate-50 rounded-full flex items-center justify-center mb-4">
            <svg className="w-8 h-8 text-slate-400" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth="2" d="M7 16a4 4 0 01-.88-7.903A5 5 0 1115.9 6L16 6a5 5 0 011 9.9M15 13l-3-3m0 0l-3 3m3-3v12"></path></svg>
          </div>
          <h3 className="text-lg font-semibold text-slate-700">上傳 Excel 檔案</h3>
          <p className="text-sm text-slate-400 mt-2">將維護好的 FAQ Excel 檔案拖曳至此處，或點擊選擇檔案</p>
          <p className="text-xs font-semibold text-[#E67E22] mt-2">* 註：一次僅能上傳單一 Excel 檔案</p>
          <button className="mt-6 px-6 py-2 bg-[#115A92] text-white text-sm font-medium rounded hover:bg-[#0c4475] transition-colors pointer-events-none">
            選擇檔案
          </button>
        </div>

        {errorGlobal && (
          <div className="p-4 bg-red-50 border border-red-200 text-red-700 rounded-lg flex items-start space-x-3 text-sm">
            <AlertCircle className="w-5 h-5 shrink-0 mt-0.5" />
            <p>{errorGlobal}</p>
          </div>
        )}

        <div className="bg-[#115A92] p-6 rounded-lg text-white shrink-0">
          <h4 className="text-sm font-bold uppercase tracking-wider opacity-80 mb-4">轉換規則</h4>
          <ul className="space-y-3">
            <li className="flex gap-3 text-sm items-start">
              <span className="opacity-50 font-mono italic">01</span>
              <span>「填寫說明」工作表將會被自動忽略</span>
            </li>
            <li className="flex gap-3 text-sm items-start">
              <span className="opacity-50 font-mono italic">02</span>
              <span>若此筆資料列的調整動作為「刪除」，將不會匯出</span>
            </li>
            <li className="flex gap-3 text-sm items-start">
              <span className="opacity-50 font-mono italic">03</span>
              <span>匯出結果為包裝包含多份 JSON 的 ZIP 壓縮檔</span>
            </li>
          </ul>
        </div>
      </div>

      {/* Right Column: Sheet Management */}
      <div className="w-full md:w-7/12 flex flex-col bg-white rounded-lg border border-slate-200 shadow-sm overflow-hidden min-h-[400px]">
        <div className="px-6 py-4 border-b border-slate-100 bg-slate-50/50 flex justify-between items-center shrink-0">
          <h3 className="text-sm font-bold text-slate-600 uppercase tracking-wider">設定轉換工作表</h3>
          <span className="text-xs text-slate-400">{sheets.length} 個工作表</span>
        </div>
        
        <div className="flex-1 overflow-y-auto p-4 lg:p-6 space-y-4">
          {!workbook ? (
            <div className="h-32 border border-dashed border-slate-200 rounded-md flex items-center justify-center text-slate-400 text-sm">
              準備解析 Excel 檔案...
            </div>
          ) : (
             <div className="space-y-4">
                <div className="flex items-center justify-between p-3 bg-slate-50 rounded-lg border border-slate-200">
                   <div className="flex items-center gap-3">
                      <FileSpreadsheet className="w-6 h-6 text-green-600" />
                      <div className="text-sm font-bold text-slate-700">{fileName}</div>
                   </div>
                   <button onClick={handleRemoveFile} className="p-1 hover:bg-slate-200 rounded transition-colors text-slate-500">
                      <X className="w-4 h-4"/>
                   </button>
                </div>
                <div className="space-y-3 pt-2">
                   {sheets.map((sheet, idx) => (
                      <div key={idx} className={`p-4 border rounded-md flex flex-col sm:flex-row sm:items-center gap-4 ${sheet.include ? 'border-slate-300' : 'border-slate-200 opacity-60 bg-slate-50'}`}>
                         <div className="flex items-center gap-3 w-40 shrink-0">
                            <input 
                               type="checkbox" 
                               checked={sheet.include}
                               onChange={() => toggleInclude(idx)}
                               className="w-4 h-4 rounded border-slate-300 text-[#115A92] focus:ring-[#115A92]"
                            />
                            <div className="truncate text-sm font-semibold text-slate-700 selection:bg-none" title={sheet.sheetName}>
                               {sheet.sheetName}
                            </div>
                         </div>
                         
                         <div className="flex-1 flex gap-2 items-center">
                            <div className="text-xs text-slate-400 shrink-0 whitespace-nowrap">
                               資料數: {sheet.itemCount}
                            </div>
                            {sheet.include && (
                               <input 
                                 type="text" 
                                 value={sheet.category} 
                                 onChange={(e) => updateCategory(idx, e.target.value)}
                                 className="flex-1 w-full border border-slate-200 px-3 py-1.5 text-sm rounded focus:ring-1 focus:ring-[#115A92] outline-none" 
                                 placeholder="設定 JSON 分類 (category)"
                               />
                            )}
                         </div>
                      </div>
                   ))}
                </div>
             </div>
          )}
        </div>

        <div className="p-4 lg:p-6 bg-slate-50 border-t border-slate-100 flex items-center justify-between shrink-0 flex-wrap gap-4">
          <div className="flex flex-col flex-1 sm:flex-none">
            <span className="text-xs font-semibold text-slate-500 uppercase mb-2">匯出檔名</span>
            <div className="flex items-center gap-3">
              <div className="flex items-center">
                <input 
                  type="text" 
                  value={exportFileName}
                  onChange={(e) => setExportFileName(e.target.value)}
                  className="px-3 py-2 text-sm border border-slate-200 rounded-l focus:outline-none focus:border-[#115A92] focus:ring-1 focus:ring-[#115A92]"
                  placeholder="檔案名稱"
                />
                <span className="px-3 py-2 text-sm bg-slate-100 border border-l-0 border-slate-200 rounded-r text-slate-500 font-medium">.zip</span>
              </div>
              <div className="text-xs text-slate-500">
                 只會匯出勾選的工作表，且會打包為 ZIP。
              </div>
            </div>
          </div>
          <button 
            onClick={handleGenerate}
            disabled={isGenerating || sheets.filter(s => s.include).length === 0}
            className={`px-6 sm:px-10 py-3 text-white font-bold rounded flex items-center gap-2 transition-transform ${
              isGenerating || sheets.filter(s => s.include).length === 0
                ? 'bg-slate-300 cursor-not-allowed shadow-none'
                : 'bg-[#E67E22] shadow-lg shadow-orange-200 hover:bg-[#d35400] hover:-translate-y-0.5'
            }`}
          >
            {isGenerating ? (
              <>
                <svg className="animate-spin h-5 w-5 text-white shrink-0" fill="none" viewBox="0 0 24 24">
                  <circle className="opacity-25" cx="12" cy="12" r="10" stroke="currentColor" strokeWidth="4"></circle>
                  <path className="opacity-75" fill="currentColor" d="M4 12a8 8 0 018-8V0C5.373 0 0 5.373 0 12h4zm2 5.291A7.962 7.962 0 014 12H0c0 3.042 1.135 5.824 3 7.938l3-2.647z"></path>
                </svg>
                處理中...
              </>
            ) : (
              <>
                <FileSpreadsheet className="w-5 h-5 shrink-0" />
                匯出為 JSON ZIP
              </>
            )}
          </button>
        </div>
      </div>
    </div>
  );
}
