/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import * as pdfjsLib from 'pdfjs-dist';
import * as XLSX from 'xlsx';
import PizZip from 'pizzip';
import Docxtemplater from 'docxtemplater';

// Use a specific stable version from unpkg. Using .mjs for version 4.x
pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://unpkg.com/pdfjs-dist@4.4.168/build/pdf.worker.mjs';

export interface PageImage {
  dataUrl: string;
  width: number;
  height: number;
  pageNumber: number;
}

export interface ExcelPlaceholder {
  key: string;
  sheetName: string; // "Document" for Word
  address: string; // "Main" for Word
  fileType?: 'excel' | 'word';
}

/**
 * Converts a PDF file into a list of images (base64 data URLs)
 */
export async function pdfToImages(file: File): Promise<PageImage[]> {
  const arrayBuffer = await file.arrayBuffer();
  try {
    const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
    const images: PageImage[] = [];

    for (let i = 1; i <= pdf.numPages; i++) {
      const page = await pdf.getPage(i);
      const viewport = page.getViewport({ scale: 1.2 }); // Increased scale for better OCR accuracy
      const canvas = document.createElement('canvas');
      const context = canvas.getContext('2d');

      if (!context) continue;

      canvas.height = viewport.height;
      canvas.width = viewport.width;

      await page.render({
        canvasContext: context,
        viewport: viewport,
      }).promise;

      images.push({
        dataUrl: canvas.toDataURL('image/jpeg', 0.8), // Increased quality for better text clarity
        width: viewport.width,
        height: viewport.height,
        pageNumber: i,
      });
    }
    return images;
  } catch (error: any) {
    console.error("PDF processing error:", error);
    throw new Error(`Failed to process PDF: ${error.message}. Please try a different PDF or check your connection.`);
  }
}

/**
 * Detects placeholders in a Word file
 */
export async function scanWordPlaceholders(file: File): Promise<ExcelPlaceholder[]> {
  const arrayBuffer = await file.arrayBuffer();
  try {
    const zip = new PizZip(arrayBuffer);
    const doc = new Docxtemplater(zip, {
      delimiters: { start: '{{', end: '}}' },
    });
    
    // In docxtemplater v3+, we can't easily get tags directly without an inspection module
    // But we can get the text content and regex it
    const text = doc.getFullText();
    const placeholders: ExcelPlaceholder[] = [];
    const matches = text.match(/\{\{([^}]+)\}\}/g);
    
    if (matches) {
      const seen = new Set();
      matches.forEach(match => {
        const key = match.slice(2, -2).trim();
        if (!seen.has(key)) {
          seen.add(key);
          placeholders.push({ 
            key, 
            sheetName: 'Document', 
            address: 'Main Content',
            fileType: 'word'
          });
        }
      });
    }
    
    // Also check headers/footers if possible, but getFullText() usually covers main text.
    // For a more thorough check, we could iterate over all XML files in the zip.
    
    return placeholders;
  } catch (error) {
    console.error("Word processing error:", error);
    throw new Error("Failed to process Word document. Please ensure it is a valid .docx file.");
  }
}

/**
 * Detects placeholders in an Excel file by scanning cells
 */
export async function scanExcelPlaceholders(file: File): Promise<ExcelPlaceholder[]> {
  const arrayBuffer = await file.arrayBuffer();
  const workbook = XLSX.read(arrayBuffer);
  const placeholders: ExcelPlaceholder[] = [];

  workbook.SheetNames.forEach(sheetName => {
    const sheet = workbook.Sheets[sheetName];
    const range = XLSX.utils.decode_range(sheet['!ref'] || 'A1');

    for (let r = range.s.r; r <= range.e.r; r++) {
      for (let c = range.s.c; c <= range.e.c; c++) {
        const address = XLSX.utils.encode_cell({ r, c });
        const cell = sheet[address];
        if (cell && cell.t === 's' && typeof cell.v === 'string') {
          const matches = cell.v.match(/\{\{([^}]+)\}\}/g);
          if (matches) {
            matches.forEach(match => {
              const key = match.slice(2, -2).trim();
              placeholders.push({ key, sheetName, address });
            });
          }
        }
      }
    }
  });

  return placeholders;
}

/**
 * Converts a generic file (PDF or Image) to a list of images for Gemini processing
 */
export async function fileToImages(file: File): Promise<PageImage[]> {
  const type = file.type || file.name.split('.').pop()?.toLowerCase() || '';

  if (type === 'application/pdf' || type === 'pdf') {
    return pdfToImages(file);
  } else if (type.startsWith('image/') || ['jpg', 'jpeg', 'png'].includes(type)) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = (e) => {
        const img = new Image();
        img.onload = () => {
          resolve([{
            dataUrl: e.target?.result as string,
            width: img.width,
            height: img.height,
            pageNumber: 1
          }]);
        };
        img.onerror = reject;
        img.src = e.target?.result as string;
      };
      reader.onerror = reject;
      reader.readAsDataURL(file);
    });
  } else if (type.includes('spreadsheet') || type.includes('excel') || ['xlsx', 'xls'].includes(type)) {
    // For Excel, we don't return images for Gemini Vision to analyze for placeholders
    // Instead we scan the cells. But we might want a "placeholder" image for the UI.
    return [];
  } else if (type.includes('word') || type.includes('officedocument.wordprocessingml.document') || type === 'docx') {
    return [];
  }
  return [];
}
