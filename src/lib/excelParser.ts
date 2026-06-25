import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { saveAs } from 'file-saver';

export interface SheetConfig {
  sheetName: string;
  category: string;
  include: boolean;
  itemCount: number;
}

export const parseExcelAnalysis = async (file: File): Promise<{ workbook: ExcelJS.Workbook, sheets: SheetConfig[] }> => {
  const arrayBuffer = await file.arrayBuffer();
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(arrayBuffer);

  const sheets: SheetConfig[] = [];
  wb.eachSheet((worksheet) => {
    if (worksheet.name !== '填寫說明') {
      sheets.push({
        sheetName: worksheet.name,
        category: worksheet.name,
        include: true,
        itemCount: Math.max(0, worksheet.rowCount - 1)
      });
    }
  });

  return { workbook: wb, sheets };
};

export const generateJsonZip = async (workbook: ExcelJS.Workbook, sheetsConfig: SheetConfig[], baseFilename: string) => {
  const zip = new JSZip();

  for (const config of sheetsConfig) {
    if (!config.include) continue;

    const ws = workbook.getWorksheet(config.sheetName);
    if (!ws) continue;

    const jsonData: any[] = [];
    const maxRow = ws.rowCount;

    for (let i = 2; i <= maxRow; i++) {
      const row = ws.getRow(i);
      
      const action = row.getCell(9).text?.trim() || '';
      if (action === '刪除') {
        continue;
      }

      const id = row.getCell(1).text?.trim() || '';
      const sub = row.getCell(2).text?.trim() || '';
      const minor = row.getCell(3).text?.trim() || '';
      const qaType = row.getCell(4).text?.trim() || '一般問答';
      const question = row.getCell(5).text?.trim() || '';
      const answer = row.getCell(6).text?.trim() || '';
      // const imgPaths = row.getCell(7).text?.trim() || ''; // Ignore for now? Or put in rich-text if we can. 
      const filesText = row.getCell(8).text?.trim() || '';
      
      if (!question && !answer) {
         continue; // skip empty rows
      }

      const files: any[] = [];
      if (filesText) {
         const lines = filesText.split('\n');
         for (const line of lines) {
            // "📎 name.pdf (url)"
            const match = line.match(/📎\s*(.+?)\s*\((.+?)\)/);
            if (match) {
               files.push({
                  name: match[1].trim(),
                  url: match[2].trim(),
                  type: match[1].split('.').pop() || 'unknown'
               });
            }
         }
      }

      jsonData.push({
        id: id || `new-${Math.random().toString(36).substring(2, 8)}`,
        category: config.category,
        sub: sub,
        minor: minor,
        question: question,
        answerType: qaType === '進階問答' || qaType === 'rich-text' ? 'rich-text' : 'text',
        answer: answer,
        files: files
      });
    }

    const jsonString = JSON.stringify(jsonData, null, 2);
    zip.file(`${config.category}.json`, jsonString);
  }

  const content = await zip.generateAsync({ type: 'blob' });
  saveAs(content, `${baseFilename}.zip`);
};
