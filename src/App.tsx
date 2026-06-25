/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState } from 'react';
import JsonToExcelView from './components/JsonToExcelView';
import ExcelToJsonView from './components/ExcelToJsonView';

export default function App() {
  const [activeTab, setActiveTab] = useState<'jsonToExcel' | 'excelToJson'>('jsonToExcel');

  return (
    <div className="flex flex-col h-screen w-full bg-[#F8FAFC] font-sans overflow-hidden">
      {/* Header */}
      <header className="h-20 shrink-0 flex items-end justify-between px-6 lg:px-10 bg-[#115A92] border-b border-[#0c4475] pt-4">
        <div className="flex items-center gap-4 pb-4">
          <div className="w-10 h-10 bg-white flex items-center justify-center rounded-sm shadow-sm">
            <svg className="w-6 h-6 text-[#115A92]" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth="2" d="M9 17v-2m3 2v-4m3 4v-6m2 10H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z"></path></svg>
          </div>
          <div>
            <h1 className="text-xl font-bold text-white tracking-tight">FAQ 轉換工具</h1>
          </div>
        </div>
        
        {/* Navigation Tabs */}
        <div className="flex gap-1">
          <button 
           onClick={() => setActiveTab('jsonToExcel')}
           className={`px-5 py-3 text-sm font-semibold rounded-t-lg transition-colors ${activeTab === 'jsonToExcel' ? 'bg-[#F8FAFC] text-[#115A92]' : 'bg-[#0f4e7e] text-white/80 hover:bg-[#0c4475] hover:text-white'}`}
          >
            JSON 轉 Excel
          </button>
          <button 
           onClick={() => setActiveTab('excelToJson')}
           className={`px-5 py-3 text-sm font-semibold rounded-t-lg transition-colors ${activeTab === 'excelToJson' ? 'bg-[#F8FAFC] text-[#115A92]' : 'bg-[#0f4e7e] text-white/80 hover:bg-[#0c4475] hover:text-white'}`}
          >
            Excel 轉 JSON
          </button>
        </div>
      </header>

      {/* Main Content Area */}
      <main className="flex-1 p-6 lg:p-10 min-h-0">
         {activeTab === 'jsonToExcel' ? <JsonToExcelView /> : <ExcelToJsonView />}
      </main>

      {/* Footer Bar */}
      <footer className="h-12 shrink-0 bg-slate-900 flex flex-col md:flex-row items-center justify-between px-6 lg:px-10 text-[10px] text-slate-400 uppercase tracking-widest hidden md:flex">
        <div className="flex gap-6">
          <span>隱私權聲明：所有處理均於瀏覽器記憶體中進行</span>
          <span>資訊安全：沒有任何資料被上傳至伺服器</span>
        </div>
        <div>
          V2.0.0 • Powered by ExcelJS
        </div>
      </footer>
    </div>
  );
}

