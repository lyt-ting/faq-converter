import React, { useState, useRef, useCallback } from 'react';
import { UploadCloud, FileJson, X, Download, ShieldCheck, AlertCircle, GripVertical } from 'lucide-react';
import { UploadedData, generateExcel } from '../lib/excelGenerator';

export default function JsonToExcelView() {
  const [filesData, setFilesData] = useState<UploadedData[]>([]);
  const [exportFileName, setExportFileName] = useState(() => {
    const d = new Date();
    const yy = String(d.getFullYear()).slice(-2);
    const mm = String(d.getMonth() + 1).padStart(2, '0');
    const dd = String(d.getDate()).padStart(2, '0');
    return `faq_${yy}${mm}${dd}`;
  });
  const [isDragging, setIsDragging] = useState(false);
  const [isGenerating, setIsGenerating] = useState(false);
  const [errorGlobal, setErrorGlobal] = useState<string | null>(null);
  const [draggedFileId, setDraggedFileId] = useState<string | null>(null);
  const [dragOverTargetId, setDragOverTargetId] = useState<string | null>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const processFiles = async (files: File[]) => {
    setErrorGlobal(null);
    const newFilesData: UploadedData[] = [];

    for (const file of files) {
      if (file.type !== 'application/json' && !file.name.endsWith('.json')) {
        continue;
      }

      try {
        const text = await file.text();
        const json = JSON.parse(text);
        
        let data: any[] = [];
        if (Array.isArray(json)) {
          data = json;
        } else if (typeof json === 'object' && json !== null) {
          const keys = Object.keys(json);
          for (const key of keys) {
            if (Array.isArray(json[key])) {
              data = json[key];
              break;
            }
          }
          if (data.length === 0) {
            data = [json];
          }
        }

        let sheetName = 'Sheet';
        if (data.length > 0 && data[0].category) {
          sheetName = data[0].category;
        } else {
          sheetName = file.name.replace(/\.[^/.]+$/, "");
        }

        newFilesData.push({
          id: Math.random().toString(36).substring(2, 9),
          fileName: file.name,
          data: data,
          sheetName: sheetName
        });
      } catch (err: any) {
        newFilesData.push({
          id: Math.random().toString(36).substring(2, 9),
          fileName: file.name,
          data: [],
          sheetName: 'Error',
          isError: true,
          errorMessage: '無法解析 JSON 檔案'
        });
      }
    }

    setFilesData(prev => [...prev, ...newFilesData]);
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
      processFiles(Array.from(e.dataTransfer.files));
    }
  }, []);

  const handleFileInput = (e: React.ChangeEvent<HTMLInputElement>) => {
    if (e.target.files && e.target.files.length > 0) {
      processFiles(Array.from(e.target.files));
    }
    if (fileInputRef.current) {
      fileInputRef.current.value = '';
    }
  };

  const handleRemoveFile = (id: string) => {
    setFilesData(prev => prev.filter(f => f.id !== id));
  };

  const handleSheetNameChange = (id: string, newName: string) => {
    setFilesData(prev => prev.map(f => f.id === id ? { ...f, sheetName: newName } : f));
  };

  const handleDragStartItem = (e: React.DragEvent, id: string) => {
    setDraggedFileId(id);
    e.dataTransfer.effectAllowed = 'move';
    // Required for Firefox
    e.dataTransfer.setData('text/plain', id);
  };

  const handleDragOverItem = (e: React.DragEvent, targetId: string) => {
    e.preventDefault();
    if (draggedFileId && draggedFileId !== targetId) {
      setDragOverTargetId(targetId);
    }
  };

  const handleDragLeaveItem = (e: React.DragEvent) => {
    e.preventDefault();
    setDragOverTargetId(null);
  };

  const handleDropItem = (e: React.DragEvent, targetId: string) => {
    e.preventDefault();
    setDragOverTargetId(null);
    if (!draggedFileId || draggedFileId === targetId) {
      setDraggedFileId(null);
      return;
    }

    setFilesData(prev => {
      const draggedIndex = prev.findIndex(f => f.id === draggedFileId);
      const targetIndex = prev.findIndex(f => f.id === targetId);
      
      if (draggedIndex === -1 || targetIndex === -1) return prev;
      
      const newFiles = [...prev];
      const [draggedItem] = newFiles.splice(draggedIndex, 1);
      newFiles.splice(targetIndex, 0, draggedItem);
      return newFiles;
    });
    
    setDraggedFileId(null);
  };

  const handleGenerate = async () => {
    try {
      setIsGenerating(true);
      setErrorGlobal(null);
      await generateExcel(filesData, exportFileName || 'export');
    } catch (err: any) {
      setErrorGlobal(err.message || '產生 Excel 發生錯誤');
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
            multiple 
            accept=".json,application/json" 
            className="hidden" 
            ref={fileInputRef}
            onChange={handleFileInput}
          />
          <div className="w-16 h-16 bg-slate-50 rounded-full flex items-center justify-center mb-4">
            <svg className="w-8 h-8 text-slate-400" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth="2" d="M7 16a4 4 0 01-.88-7.903A5 5 0 1115.9 6L16 6a5 5 0 011 9.9M15 13l-3-3m0 0l-3 3m3-3v12"></path></svg>
          </div>
          <h3 className="text-lg font-semibold text-slate-700">上傳 JSON 檔案</h3>
          <p className="text-sm text-slate-400 mt-2">將多份 FAQ JSON 檔案拖曳至此處，或點擊選擇檔案</p>
          <p className="text-xs font-semibold text-[#E67E22] mt-2">* 註：可支援一次上傳多份 JSON 檔案</p>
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
              <span>自動擷取 <code className="bg-white/10 px-1 rounded">category</code> 作為預設工作表名稱</span>
            </li>
            <li className="flex gap-3 text-sm items-start">
              <span className="opacity-50 font-mono italic">02</span>
              <span>處理 Rich-Text 內容與圖片路徑</span>
            </li>
            <li className="flex gap-3 text-sm items-start">
              <span className="opacity-50 font-mono italic">03</span>
              <span>套用 Excel 條件式格式規則</span>
            </li>
          </ul>
        </div>
      </div>

      {/* Right Column: Sheet Management */}
      <div className="w-full md:w-7/12 flex flex-col bg-white rounded-lg border border-slate-200 shadow-sm overflow-hidden min-h-[400px]">
        <div className="px-6 py-4 border-b border-slate-100 bg-slate-50/50 flex justify-between items-center shrink-0">
          <h3 className="text-sm font-bold text-slate-600 uppercase tracking-wider">設定工作表名稱</h3>
          <span className="text-xs text-slate-400">已載入 {filesData.length} 個檔案</span>
        </div>
        
        <div className="flex-1 overflow-y-auto p-4 lg:p-6 space-y-4">
          {filesData.length === 0 ? (
            <div className="h-32 border border-dashed border-slate-200 rounded-md flex items-center justify-center text-slate-400 text-sm">
              準備新增檔案...
            </div>
          ) : (
            filesData.map((file) => (
              <div 
                key={file.id} 
                draggable
                onDragStart={(e) => handleDragStartItem(e, file.id)}
                onDragOver={(e) => handleDragOverItem(e, file.id)}
                onDragLeave={handleDragLeaveItem}
                onDrop={(e) => handleDropItem(e, file.id)}
                className={`p-4 border rounded-md flex flex-col sm:flex-row sm:items-center gap-4 transition-all ${
                  dragOverTargetId === file.id && draggedFileId !== file.id 
                    ? 'border-[#115A92] border-t-4 bg-[#eff4f8]' 
                    : file.isError ? 'border-red-200 bg-red-50' : 'border-slate-200 hover:border-slate-300 bg-white'
                } ${draggedFileId === file.id ? 'opacity-50' : ''}`}
              >
                <div className="cursor-move text-slate-300 hover:text-slate-500 hidden sm:block shrink-0">
                  <GripVertical className="w-5 h-5" />
                </div>
                <div className={`w-12 h-12 rounded flex items-center justify-center font-mono text-xs shrink-0 hidden sm:flex ${file.isError ? 'bg-red-100 text-red-500' : 'bg-slate-100 text-slate-500'}`}>
                  JSON
                </div>
                <div className="flex-1 min-w-0 flex flex-col justify-center">
                  <label className="block text-[10px] font-bold text-slate-400 uppercase mb-1 truncate" title={file.fileName}>
                    檔案: {file.fileName} {file.isError && ' - 錯誤'}
                  </label>
                  {file.isError ? (
                    <div className="flex justify-between items-center mt-1">
                      <p className="text-sm text-red-500">{file.errorMessage}</p>
                       <button 
                        onClick={() => handleRemoveFile(file.id)}
                        className="p-1 text-slate-400 hover:text-red-500 transition-colors"
                        title="移除檔案"
                      >
                        <X className="w-5 h-5" />
                      </button>
                    </div>
                  ) : (
                    <div className="flex gap-2">
                      <input 
                        type="text" 
                        value={file.sheetName} 
                        onChange={(e) => handleSheetNameChange(file.id, e.target.value)}
                        className="flex-1 w-full border border-slate-200 px-3 py-2 text-sm rounded focus:ring-1 focus:ring-[#115A92] outline-none" 
                        placeholder="工作表名稱"
                      />
                      <button 
                        onClick={() => handleRemoveFile(file.id)}
                        className="p-2 text-slate-400 hover:text-red-500 transition-colors shrink-0"
                        title="移除檔案"
                      >
                        <svg className="w-5 h-5" fill="currentColor" viewBox="0 0 20 20"><path fillRule="evenodd" d="M9 2a1 1 0 00-.894.553L7.382 4H4a1 1 0 000 2v10a2 2 0 002 2h8a2 2 0 002-2V6a1 1 0 100-2h-3.382l-.724-1.447A1 1 0 0011 2H9zM7 8a1 1 0 012 0v6a1 1 0 11-2 0V8zm5-1a1 1 0 00-1 1v6a1 1 0 102 0V8a1 1 0 00-1-1z" clipRule="evenodd"></path></svg>
                      </button>
                    </div>
                  )}
                </div>
              </div>
            ))
          )}
        </div>

        <div className="p-4 lg:p-6 bg-slate-50 border-t border-slate-100 flex items-center justify-between shrink-0 flex-wrap gap-4">
          <div className="flex flex-col flex-1 sm:flex-none">
            <span className="text-xs font-semibold text-slate-500 uppercase mb-2">匯出檔名</span>
            <div className="flex items-center">
              <input 
                type="text" 
                value={exportFileName}
                onChange={(e) => setExportFileName(e.target.value)}
                className="px-3 py-2 text-sm border border-slate-200 rounded-l focus:outline-none focus:border-[#115A92] focus:ring-1 focus:ring-[#115A92]"
                placeholder="檔案名稱"
              />
              <span className="px-3 py-2 text-sm bg-slate-100 border border-l-0 border-slate-200 rounded-r text-slate-500 font-medium">.xlsx</span>
            </div>
          </div>
          <button 
            onClick={handleGenerate}
            disabled={isGenerating || filesData.filter(f => !f.isError).length === 0}
            className={`px-6 sm:px-10 py-3 text-white font-bold rounded flex items-center gap-2 transition-transform ${
              isGenerating || filesData.filter(f => !f.isError).length === 0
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
                <svg className="w-5 h-5 shrink-0" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth="2" d="M4 16v1a3 3 0 003 3h10a3 3 0 003-3v-1m-4-4l-4 4m0 0l-4-4m4 4V4"></path></svg>
                匯出為 Excel
              </>
            )}
          </button>
        </div>
      </div>
    </div>
  );
}
