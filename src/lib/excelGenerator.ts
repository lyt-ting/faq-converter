import ExcelJS from 'exceljs';
import { saveAs } from 'file-saver';

export interface FAQItem {
  id?: string;
  category?: string;
  sub?: string;
  minor?: string;
  question?: string;
  answerType?: string;
  answer?: string;
  answerContent?: Array<{
    type?: string;
    text?: string;
    items?: string[];
    src?: string;
    alt?: string;
  }>;
  files?: Array<{ name?: string; url?: string }>;
}

export interface UploadedData {
  id: string;
  fileName: string;
  data: FAQItem[];
  sheetName: string;
  isError?: boolean;
  errorMessage?: string;
}

export const generateExcel = async (filesData: UploadedData[], exportFileName: string = 'faq_all_categories') => {
  const wb = new ExcelJS.Workbook();
  const usedSheetNames = new Set<string>();

  // Add Instruction Sheet
  const instructionSheet = wb.addWorksheet('填寫說明', { views: [{ showGridLines: false }] });
  instructionSheet.columns = [
    { width: 5 }, // A
    { width: 90 }, // B
  ];
  
  instructionSheet.addRow([]);
  const titleRow = instructionSheet.addRow(['', 'FAQ 更新填寫說明']);
  titleRow.getCell(2).font = { name: 'Microsoft JhengHei', size: 16, bold: true, color: { argb: 'FF115A92' } };
  instructionSheet.addRow([]);

  const instructions = [
    '為了方便您後續維護 FAQ 資料，請參考以下說明進行更新：',
    '',
    '1. 關於【調整動作】欄位（橘色標題）：',
    '   • 若要新增問答：請於空白列(或插入新列)填寫資料，其中[ID]欄位請先空白，最後選擇「新增」。',
    '   • 若要修改問答：請直接修改內容，並在最後選擇「修改」。',
    '   • 若要刪除問答：請保留該列內容，並在最後選擇「刪除」。',
    '   • 若無任何異動：請保持空白。',
    '',
    '2. 關於【異動原因】欄位（橘色標題）：',
    '   • 若您的【調整動作】有選擇 新增、修改 或 刪除，請一併填寫對應的「異動原因」，以利後續追蹤。',
    '',
    '3. 關於【問答類型】與內容：',
    '   • 若有特定格式需求（如包含圖片、列表等），會標示為「進階問答」(rich-text)，',
    '     若需修改或異動，請盡量以純文字輔助說明即可。',
    '',
    '4. 關於相關欄位的填寫說明：',
    '   • ID(IT維護) : 請不要自行調整，交由平台維護人員進行編碼即可。',
    '   • 中分類 (sub) : 必填欄位，請協助分類。',
    '   • 小分類 (minor) : 非必填欄位。',
    '   • 問答類型 : 如第三點說明。',
    '   • 問題 (question) : 請填入問題題目。',
    '   • 答案內容 (answer) : 請填入回覆內容，支援換行。若有圖片請1.答案中用(圖片:圖片名稱)將文字填入進來 2.[問答類型]請進階問答。 3.把圖片放到後面新增的工作表中，並標示清楚是哪一個題目需要加入的',
    '   • 圖片路徑 : 請先提供圖片名稱，若為新增，請清楚說明放在哪個工作表的哪一列。',
    '   • 相關附件 (files) : 請先提供檔按名稱，並提供原檔給維護人員。',
    '',
    '5. 完成後如何提供資料：',
    '   • 確認所有頁籤皆更新完畢後，請將此整份 Excel 檔案儲存，並提供給維護團隊。(若有附件，也請一併提供)'
  ];

  for (const text of instructions) {
    const row = instructionSheet.addRow(['', text]);
    const cell = row.getCell(2);
    cell.font = { name: 'Microsoft JhengHei', size: 12 };
    if (text.startsWith('1.') || text.startsWith('2.') || text.startsWith('3.') || text.startsWith('4.')|| text.startsWith('5.')) {
      cell.font = { name: 'Microsoft JhengHei', size: 12, bold: true, color: { argb: 'FF115A92' } };
    }
  }

  const validFiles = filesData.filter(f => !f.isError && f.data && f.data.length > 0);

  if (validFiles.length === 0) {
    throw new Error('沒有有效的資料可以匯出');
  }

  for (const fileData of validFiles) {
    let sheetName = fileData.sheetName || 'Sheet';
    
    // Prevent duplicate sheet names
    let baseName = sheetName;
    let counter = 2;
    while (usedSheetNames.has(sheetName)) {
      sheetName = `${baseName}_${counter}`;
      counter++;
    }
    usedSheetNames.add(sheetName);

    const ws = wb.addWorksheet(sheetName, {
      views: [{ showGridLines: true }]
    });

    // Defining columns and their widths
    ws.columns = [
      { header: 'ID(IT維護)', key: 'id', width: 15 },
      { header: '中分類 (sub)', key: 'sub', width: 15 },
      { header: '小分類 (minor)', key: 'minor', width: 15 },
      { header: '問答類型', key: 'qaType', width: 15 },
      { header: '問題 (question)', key: 'question', width: 35 },
      { header: '答案內容 (answer)', key: 'answer', width: 60 },
      { header: '圖片路徑', key: 'imgPaths', width: 40 },
      { header: '相關附件 (files)', key: 'files', width: 40 },
      { header: '調整動作', key: 'action', width: 18 },
      { header: '異動原因', key: 'reason', width: 40 },
    ];

    // Data parsing
    for (const item of fileData.data) {
      const f_id = item.id || '';
      const sub = item.sub || '';
      const minor = item.minor || '';
      const question = item.question || '';
      const ans_type_raw = item.answerType;
      const qa_type = ans_type_raw === 'rich-text' ? '進階問答' : '一般問答';

      let answer_text = '';
      let img_paths_list: string[] = [];

      if (ans_type_raw === 'rich-text') {
        const lines: string[] = [];
        for (const part of (item.answerContent || [])) {
          const p_type = part.type;
          if (['p', 'h4', 'text'].includes(p_type || '')) {
            const text = (part.text || '').trim();
            if (text) lines.push(text.replace(/\*\*/g, ''));
          } else if (p_type === 'list') {
            for (const li of (part.items || [])) {
              lines.push(`• ${li.replace(/\*\*/g, '')}`);
            }
          } else if (p_type === 'img') {
            const src = part.src || '';
            const alt = part.alt || '';
            if (src) {
              if (alt) img_paths_list.push(`📎 ${alt} (${src})`);
              else img_paths_list.push(`📎 (${src})`);
            }
            const img_label = alt ? `(圖片: ${src} - ${alt})` : `(圖片: ${src})`;
            lines.push(img_label);
          }
        }
        answer_text = lines.join('\n');
      } else {
        answer_text = (item.answer || '').trim();
      }

      const img_paths_text = img_paths_list.join('\n');
      let files_text = '';
      if (item.files && item.files.length > 0) {
        files_text = item.files.map(f => `📎 ${f.name} (${f.url})`).join('\n');
      }

      ws.addRow({
        id: f_id,
        sub: sub,
        minor: minor,
        qaType: qa_type,
        question: question,
        answer: answer_text,
        imgPaths: img_paths_text,
        files: files_text,
        action: '',
        reason: ''
      });
    }

    // Styling
    const thinBorder: Partial<ExcelJS.Borders> = {
      left: { style: 'thin', color: { argb: 'FFD3D3D3' } },
      right: { style: 'thin', color: { argb: 'FFD3D3D3' } },
      top: { style: 'thin', color: { argb: 'FFD3D3D3' } },
      bottom: { style: 'thin', color: { argb: 'FFD3D3D3' } }
    };

    const headerFont: Partial<ExcelJS.Font> = { name: 'Microsoft JhengHei', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
    const dataFont: Partial<ExcelJS.Font> = { name: 'Microsoft JhengHei', size: 10 };

    const blueFill: ExcelJS.FillPattern = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF115A92' } };
    const orangeFill: ExcelJS.FillPattern = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE67E22' } };
    const headerAlign: Partial<ExcelJS.Alignment> = { horizontal: 'center', vertical: 'middle', wrapText: true };

    const headerRow = ws.getRow(1);
    headerRow.eachCell((cell, colNumber) => {
      cell.font = headerFont;
      cell.alignment = headerAlign;
      cell.border = thinBorder;
      cell.fill = (colNumber === 9 || colNumber === 10) ? orangeFill : blueFill;
    });

    const maxRow = ws.rowCount;

    for (let rowNum = 2; rowNum <= maxRow; rowNum++) {
      const row = ws.getRow(rowNum);
      // Explicitly tell ExcelJS we want to iterate all 10 cells
      for (let colNum = 1; colNum <= 10; colNum++) {
        const cell = row.getCell(colNum);
        cell.font = dataFont;
        cell.border = thinBorder;
        if ([5, 6, 7, 8, 10].includes(colNum)) {
          cell.alignment = { horizontal: 'left', vertical: 'top', wrapText: true };
        } else {
          cell.alignment = { horizontal: 'center', vertical: 'top', wrapText: true };
        }
      }

      // Data validation for QaType column (column D / 4)
      const qaTypeCell = ws.getCell(`D${rowNum}`);
      qaTypeCell.dataValidation = {
        type: 'list',
        allowBlank: true,
        formulae: ['"一般問答,進階問答"'],
        showErrorMessage: true,
        errorTitle: '輸入錯誤',
        error: '請從下拉選單中選擇：一般問答 或 進階問答'
      };

      // Data validation for Action column (column I / 9)
      const actionCell = ws.getCell(`I${rowNum}`);
      actionCell.dataValidation = {
        type: 'list',
        allowBlank: true,
        formulae: ['" ,新增,刪除,修改"'],
        showErrorMessage: true,
        errorTitle: '輸入錯誤',
        error: '請從下拉選單中選擇：空白、新增、刪除 或 修改'
      };
    }

    if (maxRow >= 2) {
      // Add Conditional Formatting to rows based on column I
      ws.addConditionalFormatting({
        ref: `A2:J${maxRow}`,
        rules: [
          {
            type: 'expression',
            formulae: ['$I2="新增"'],
            priority: 1,
            style: { font: { color: { argb: 'FF14B37E' }, bold: true } }
          },
          {
            type: 'expression',
            formulae: ['$I2="刪除"'],
            priority: 2,
            style: { font: { color: { argb: 'FFC93D20' }, bold: true } }
          },
          {
            type: 'expression',
            formulae: ['$I2="修改"'],
            priority: 3,
            style: { font: { color: { argb: 'FF2064C9' }, bold: true } }
          }
        ]
      });
    }
  }

  const buffer = await wb.xlsx.writeBuffer();
  const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  saveAs(blob, `${exportFileName}.xlsx`);
};
