/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useRef, useEffect } from 'react';
import { motion, AnimatePresence } from 'motion/react';
import { 
  FileUp, 
  FileText, 
  ArrowRight, 
  CheckCircle2, 
  Download, 
  Loader2, 
  X,
  AlertCircle,
  RefreshCw,
  Plus,
  Table,
  ChevronLeft,
  ChevronRight
} from 'lucide-react';
import { fileToImages, PageImage, scanExcelPlaceholders, scanWordPlaceholders } from './lib/fileUtils';
import { detectPlaceholders, extractDataForPlaceholders, Placeholder, ExtractedData } from './services/geminiService';
import { cn } from './lib/utils';
import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';
import PizZip from 'pizzip';
import Docxtemplater from 'docxtemplater';
import { FileText as FileIconW } from 'lucide-react';

type Step = 'TARGET' | 'SOURCE' | 'PROCESSING' | 'REVIEW';

interface BatchRecord {
  id: string;
  files: File[];
  sourceImages: PageImage[];
  extractedData: ExtractedData;
  isProcessing: boolean;
  status: 'pending' | 'success' | 'error';
  error?: string;
  outputFileName?: string;
}

export default function App() {
  const [step, setStep] = useState<Step>('TARGET');
  const [targetFiles, setTargetFiles] = useState<File[]>([]);
  const [sourceFiles, setSourceFiles] = useState<File[]>([]); // Keep for legacy/compat if needed, but we'll use batchRecords
  const [batchRecords, setBatchRecords] = useState<BatchRecord[]>([]);
  const [targetImages, setTargetImages] = useState<PageImage[]>([]);
  const [placeholders, setPlaceholders] = useState<Placeholder[]>([]);
  const [excelPlaceholders, setExcelPlaceholders] = useState<any[]>([]);
  const [isAnalyzing, setIsAnalyzing] = useState(false);
  const [previewFileIndex, setPreviewFileIndex] = useState(0); // Template index
  const [previewRecordIndex, setPreviewRecordIndex] = useState(0); // Result index
  const [processingStatus, setProcessingStatus] = useState<string>("");
  const [error, setError] = useState<string | null>(null);
  const [isDragging, setIsDragging] = useState(false);

  const isAllOffice = targetFiles.every(f => f.name.match(/\.(xlsx|xls|docx)$/i));

  useEffect(() => {
    if (error) {
      console.error("App Error State:", error);
      window.scrollTo({ top: 0, behavior: 'smooth' });
    }
  }, [error]);

  // Handle Drag Events
  const handleDragOver = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(true);
  };

  const handleDragLeave = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(false);
  };

  const handleDrop = async (e: React.DragEvent, type: 'TARGET' | 'SOURCE') => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(false);

    const files = Array.from(e.dataTransfer.files) as File[];
    if (files.length === 0) return;

    if (type === 'TARGET') {
      const validFiles = files.filter(f => f.name.match(/\.(xlsx|xls|docx)$/i));
      if (validFiles.length > 0) {
        setTargetFiles(prev => [...prev, ...validFiles]);
        setError(null);
      } else {
        setError("Invalid file format. Please upload Excel or Word files (.xlsx, .xls, .docx).");
      }
    } else {
      const validFiles = files.filter(file => file.type.match(/image\/*|application\/pdf/));
      if (validFiles.length > 0) {
        addSourceFilesAsRecords(validFiles);
        setError(null);
      }
    }
  };

  const addSourceFilesAsRecords = (files: File[]) => {
    const newRecords: BatchRecord[] = files.map(file => ({
      id: Math.random().toString(36).substr(2, 9),
      files: [file],
      sourceImages: [],
      extractedData: {},
      isProcessing: false,
      status: 'pending',
    }));
    setBatchRecords(prev => [...prev, ...newRecords]);
  };

  // Helper to process target files
  const processTargetFiles = async (files: File[]) => {
    console.log("Processing Target Templates", files.map(f => f.name));
    setTargetFiles(files);
    setIsAnalyzing(true);
    setStep('PROCESSING');
    setError(null);
    
    try {
      console.log("Analyzing templates...");
      let allDetected: any[] = [];
      const seenKeys = new Set<string>();

      for (let i = 0; i < files.length; i++) {
        const file = files[i];
        const isWord = file.name.match(/\.docx$/i);
        const detected = isWord ? await scanWordPlaceholders(file) : await scanExcelPlaceholders(file);
        
        detected.forEach(d => {
          seenKeys.add(d.key);
          allDetected.push({ ...d, fileIndex: i, isWord });
        });
      }

      setExcelPlaceholders(allDetected);
      setPlaceholders(Array.from(seenKeys).map(key => ({
        key,
        originalText: `{{${key}}}`,
        pageIndex: 0,
        x: 0,
        y: 0
      })));
      setTargetImages([]);
      console.log("Analysis complete. Unique placeholders:", seenKeys.size);
      setStep('SOURCE');
    } catch (err: any) {
      console.error("Target analysis failed:", err);
      setError(`Failed to analyze templates: ${err.message || 'Unknown error'}. Please ensure they are valid Excel or Word files.`);
      setStep('TARGET');
    } finally {
      setIsAnalyzing(false);
    }
  };

  // Handle Target Template Upload (Click)
  const handleTargetUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(e.target.files || []) as File[];
    if (files.length === 0) return;
    setTargetFiles(prev => [...prev, ...files]);
    setError(null);
  };

  // Update Source Files List
  const handleSourceFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(e.target.files || []) as File[];
    if (files.length === 0) return;
    addSourceFilesAsRecords(files);
    setError(null);
  };

  // Start Batch Source Processing
  const startProcessing = async () => {
    if (batchRecords.length === 0) return;
    
    console.log("Starting Batch Processing", batchRecords.length, "records");
    setIsAnalyzing(true);
    setStep('PROCESSING');
    setError(null);
    
    const updatedRecords = [...batchRecords];
    const keys = Array.from(new Set(placeholders.map(p => p.key))) as string[];

    try {
      for (let i = 0; i < updatedRecords.length; i++) {
        const record = updatedRecords[i];
        setProcessingStatus(`Processing ${i + 1} of ${updatedRecords.length}: ${record.files[0].name}...`);
        
        try {
          // 1. Convert to images
          const imageResults = await Promise.all(record.files.map(file => fileToImages(file)));
          const recordImages = imageResults.flat();
          
          if (recordImages.length === 0) {
            throw new Error("No readable content found.");
          }

          // 2. Extract Data
          let extracted: ExtractedData = {};
          if (keys.length > 0) {
            extracted = await extractDataForPlaceholders(
              recordImages.map(img => img.dataUrl),
              keys
            );
          }

          // 3. Update Record
          updatedRecords[i] = {
            ...record,
            sourceImages: recordImages,
            extractedData: extracted,
            status: 'success',
            isProcessing: false
          };
        } catch (err: any) {
          console.error(`Failed to process record ${i}:`, err);
          updatedRecords[i] = {
            ...record,
            status: 'error',
            error: err.message || 'Processing failed',
            isProcessing: false
          };
        }
        
        // Update state progressively so if it fails midway we have some results
        setBatchRecords([...updatedRecords]);
      }

      setProcessingStatus("Finalizing results...");
      setStep('REVIEW');
    } catch (err: any) {
      console.error("Global batch processing failed:", err);
      setError(`Failed to process documents: ${err.message || 'Unknown error'}`);
      setStep('SOURCE');
    } finally {
      setIsAnalyzing(false);
      setProcessingStatus("");
    }
  };

  const downloadRecordFile = async (recordIndex: number) => {
    if (targetFiles.length === 0) return;
    const record = batchRecords[recordIndex];
    if (!record || record.status !== 'success') return;

    try {
      for (const targetFile of targetFiles) {
        const arrayBuffer = await targetFile.arrayBuffer();
        const isWord = targetFile.name.match(/\.docx$/i);
        const data = record.extractedData;

        if (isWord) {
          const zip = new PizZip(arrayBuffer);
          const doc = new Docxtemplater(zip, {
            paragraphLoop: true,
            linebreaks: true,
            delimiters: { start: '{{', end: '}}' },
          });

          doc.render(data);

          const out = doc.getZip().generate({
            type: "blob",
            mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
          });

          const url = URL.createObjectURL(out);
          const link = document.createElement('a');
          link.href = url;
          const sourceName = record.files[0].name.split('.')[0];
          link.download = `${sourceName}_${targetFile.name}`;
          link.click();
        } else {
          const workbook = new ExcelJS.Workbook();
          await workbook.xlsx.load(arrayBuffer);
          
          workbook.eachSheet((worksheet) => {
            worksheet.eachRow((row) => {
              row.eachCell((cell) => {
                if (cell.value && typeof cell.value === 'string') {
                  let cellText = cell.value;
                  let modified = false;
                  
                  const matches = cellText.match(/\{\{([^}]+)\}\}/g);
                  if (matches) {
                    matches.forEach(match => {
                      const key = match.slice(2, -2).trim();
                      if (data[key] !== undefined) {
                        cellText = cellText.replace(match, data[key]);
                        modified = true;
                      }
                    });
                  }
                  
                  if (modified) {
                    cell.value = cellText;
                  }
                }
              });
            });
          });

          const excelContent = await workbook.xlsx.writeBuffer();
          const blob = new Blob([excelContent], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
          const url = URL.createObjectURL(blob);
          const link = document.createElement('a');
          link.href = url;
          const sourceName = record.files[0].name.split('.')[0];
          link.download = `${sourceName}_${targetFile.name}`;
          link.click();
        }
        await new Promise(resolve => setTimeout(resolve, 500));
      }
    } catch (err) {
      console.error("Download failed:", err);
      alert("Failed to generate some files.");
    }
  };

  const downloadAllRecords = async () => {
    for (let i = 0; i < batchRecords.length; i++) {
      if (batchRecords[i].status === 'success') {
        await downloadRecordFile(i);
      }
    }
  };

  const resetAll = () => {
    setStep('TARGET');
    setTargetFiles([]);
    setPreviewFileIndex(0);
    setPreviewRecordIndex(0);
    setBatchRecords([]);
    setTargetImages([]);
    setPlaceholders([]);
    setExcelPlaceholders([]);
    setError(null);
  };

  return (
    <div className="min-h-screen bg-neutral-50 text-neutral-900 font-sans selection:bg-indigo-100">
      {/* Header */}
      <header className="border-b bg-white/80 backdrop-blur-md sticky top-0 z-50">
        <div className="max-w-6xl mx-auto px-6 h-16 flex items-center justify-between">
          <div className="flex items-center gap-2 cursor-pointer" onClick={resetAll}>
            <div className="w-8 h-8 bg-indigo-600 rounded-lg flex items-center justify-center text-white">
              <RefreshCw className="w-5 h-5" />
            </div>
            <h1 className="font-bold text-lg tracking-tight">DocMatch AI</h1>
          </div>
          
          <div className="flex items-center gap-4">
            <div className="flex -space-x-1">
              {[1, 2, 3].map((s) => (
                <div 
                  key={s}
                  className={cn(
                    "w-6 h-6 rounded-full border-2 border-white flex items-center justify-center text-[10px] font-bold",
                    step === (s === 1 ? 'TARGET' : s === 2 ? 'SOURCE' : 'REVIEW') ? "bg-indigo-600 text-white" : "bg-neutral-200 text-neutral-500"
                  )}
                >
                  {s}
                </div>
              ))}
            </div>
          </div>
        </div>
      </header>

      <main className="max-w-6xl mx-auto px-6 py-12">
        {error && (
          <motion.div 
            initial={{ opacity: 0, height: 0 }}
            animate={{ opacity: 1, height: 'auto' }}
            className="mb-8"
          >
            <div className="p-4 bg-red-50 text-red-600 rounded-2xl flex items-center gap-3 border border-red-100 shadow-sm">
              <AlertCircle className="w-5 h-5 flex-shrink-0" />
              <div className="flex-1">
                <p className="text-sm font-bold">Error Occurred</p>
                <p className="text-xs opacity-80">{error}</p>
              </div>
              <button 
                onClick={() => setError(null)}
                className="p-1 hover:bg-red-100 rounded-lg transition-colors"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
          </motion.div>
        )}

        <AnimatePresence mode="wait">
          {step === 'TARGET' && (
            <motion.div 
              key="target"
              initial={{ opacity: 0, y: 20 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: -20 }}
              className="max-w-2xl mx-auto text-center"
            >
              <div className="mb-8">
                <h2 className="text-4xl font-black text-neutral-900 mb-4 tracking-tight">
                  Upload your <span className="text-indigo-600">Target Template</span>
                </h2>
                <p className="text-neutral-500 text-lg">
                  Start by uploading the forms or documents that need to be filled. 
                  Identify placeholders like <code className="bg-neutral-100 px-1 rounded">{"{{FieldName}}"}</code> across all templates.
                </p>
              </div>

              <div className="space-y-6">
                <label 
                  className="group relative block cursor-pointer"
                  onDragOver={handleDragOver}
                  onDragLeave={handleDragLeave}
                  onDrop={(e) => handleDrop(e, 'TARGET')}
                >
                  <input 
                    type="file" 
                    className="hidden" 
                    accept=".xlsx,.xls,.docx" 
                    multiple
                    onChange={handleTargetUpload} 
                  />
                  <div className={cn(
                    "border-4 border-dashed rounded-3xl p-16 transition-all",
                    isDragging ? "border-indigo-600 bg-indigo-50/50 scale-[1.02]" : "border-neutral-200 group-hover:border-indigo-400 group-hover:bg-indigo-50/30"
                  )}>
                    <div className={cn(
                      "w-20 h-20 rounded-2xl flex items-center justify-center mx-auto mb-6 transition-all",
                      isDragging ? "bg-indigo-600 text-white scale-110" : "bg-neutral-100 text-neutral-400 group-hover:bg-indigo-100 group-hover:text-indigo-600 group-hover:scale-110"
                    )}>
                      <FileUp className="w-10 h-10" />
                    </div>
                    <div className="text-lg font-semibold mb-2">Click or drag Excel/Word Templates</div>
                    <div className="text-sm text-neutral-400">Excel (XLSX, XLS) or Word (DOCX)</div>
                  </div>
                </label>

                {targetFiles.length > 0 && (
                  <motion.div 
                    initial={{ opacity: 0, height: 0 }}
                    animate={{ opacity: 1, height: 'auto' }}
                    className="space-y-4"
                  >
                    <div className="bg-white p-6 rounded-3xl border border-neutral-100 shadow-sm text-left">
                      <p className="text-[10px] font-black uppercase tracking-widest text-neutral-400 mb-3 ml-1">Selected Templates</p>
                      <div className="space-y-2">
                        {targetFiles.map((file, i) => (
                          <div key={i} className="flex items-center gap-3 p-3 bg-neutral-50 rounded-xl border border-neutral-100 text-sm">
                            <FileText className="w-5 h-5 text-indigo-500" />
                            <span className="flex-1 truncate font-medium text-neutral-700">{file.name}</span>
                            <button 
                              onClick={() => setTargetFiles(prev => prev.filter((_, idx) => idx !== i))}
                              className="p-1.5 hover:bg-red-50 hover:text-red-500 rounded-lg transition-colors group/btn"
                            >
                              <X className="w-4 h-4 text-neutral-400 group-hover/btn:text-red-500" />
                            </button>
                          </div>
                        ))}
                      </div>
                    </div>

                    <button
                      onClick={() => processTargetFiles(targetFiles)}
                      className="w-full bg-indigo-600 text-white py-4 rounded-2xl font-bold flex items-center justify-center gap-2 hover:bg-black transition-all shadow-lg shadow-indigo-200"
                    >
                      Next Step <ArrowRight className="w-5 h-5" />
                    </button>
                  </motion.div>
                )}
              </div>
            </motion.div>
          )}

          {step === 'SOURCE' && (
            <motion.div 
              key="source"
              initial={{ opacity: 0, x: 20 }}
              animate={{ opacity: 1, x: 0 }}
              exit={{ opacity: 0, x: -20 }}
              className="max-w-2xl mx-auto"
            >
              <div className="text-center mb-10">
                <div className="flex items-center justify-center gap-3 mb-6">
                  <div className="bg-green-100 px-3 py-1 rounded-full text-green-700 text-xs font-bold uppercase tracking-wider flex items-center gap-1">
                    <CheckCircle2 className="w-3 h-3" /> Template Ready
                  </div>
                </div>
                <h2 className="text-4xl font-black text-neutral-900 mb-4 tracking-tight">
                  Now, provide the <span className="text-indigo-600">Source Files</span>
                </h2>
                <p className="text-neutral-500 text-lg">
                  Upload the documents containing the data (e.g. Works Orders, Emails, or Specs). 
                  AI will automatically extract the values.
                </p>
              </div>

              <div className="grid gap-4">
                <div className="flex items-center gap-4 p-4 bg-indigo-50/50 rounded-2xl border border-indigo-100">
                  <div className="w-12 h-12 bg-white rounded-xl shadow-sm flex items-center justify-center">
                    <FileText className="w-6 h-6 text-indigo-600" />
                  </div>
                  <div className="flex-1">
                    <p className="text-sm font-bold truncate">
                      {targetFiles.length > 1 ? `${targetFiles.length} Templates Selected` : targetFiles[0]?.name}
                    </p>
                    <p className="text-xs text-indigo-400">{placeholders.length} placeholders detected</p>
                  </div>
                  <X className="w-4 h-4 text-neutral-400 cursor-pointer hover:text-red-500" onClick={resetAll} />
                </div>

                <label 
                  className="group relative block cursor-pointer"
                  onDragOver={handleDragOver}
                  onDragLeave={handleDragLeave}
                  onDrop={(e) => handleDrop(e, 'SOURCE')}
                >
                  <input 
                    type="file" 
                    className="hidden" 
                    multiple 
                    accept=".pdf,image/*" 
                    onChange={handleSourceFileChange} 
                  />
                  <div className={cn(
                    "border-2 border-dashed rounded-2xl p-8 text-center transition-all",
                    isDragging ? "border-indigo-600 bg-indigo-50/50" : "border-neutral-200 group-hover:border-indigo-400 group-hover:bg-indigo-50/20"
                  )}>
                    <Plus className={cn(
                      "w-8 h-8 transition-colors mx-auto mb-3",
                      isDragging ? "text-indigo-600" : "text-neutral-300"
                    )} />
                    <div className="font-bold text-neutral-600">Add Source Documents</div>
                    <p className="text-xs text-neutral-400 mt-1">Select or drag files here</p>
                  </div>
                </label>

                {batchRecords.length > 0 && (
                  <div className="mt-6 space-y-6">
                    <div className="p-4 bg-white rounded-2xl border border-neutral-100 shadow-sm">
                      <p className="text-[10px] font-black uppercase tracking-widest text-neutral-400 mb-3 ml-1">Source Documents (Each will generate a separate file)</p>
                      <div className="space-y-2">
                        {batchRecords.map((record, i) => (
                          <div key={record.id} className="flex items-center gap-3 p-2.5 bg-neutral-50 rounded-xl border border-neutral-100 text-sm">
                            <FileText className="w-4 h-4 text-neutral-400" />
                            <span className="flex-1 truncate font-medium text-neutral-600">{record.files[0].name}</span>
                            <button 
                              onClick={() => setBatchRecords(prev => prev.filter((_, idx) => idx !== i))}
                              className="p-1 hover:bg-neutral-200 rounded-lg transition-colors"
                            >
                              <X className="w-3 h-3 text-neutral-400" />
                            </button>
                          </div>
                        ))}
                      </div>
                    </div>

                    <button
                      onClick={startProcessing}
                      disabled={isAnalyzing}
                      className="w-full bg-indigo-600 text-white py-4 rounded-2xl font-bold flex items-center justify-center gap-2 hover:bg-black transition-all shadow-lg shadow-indigo-200 disabled:opacity-50"
                    >
                      <ArrowRight className="w-5 h-5" /> Analyze & Fill Templates
                    </button>
                  </div>
                )}
              </div>
            </motion.div>
          )}

          {step === 'PROCESSING' && (
            <motion.div 
              key="processing"
              className="max-w-md mx-auto text-center py-20"
            >
              <Loader2 className="w-16 h-16 text-indigo-600 animate-spin mx-auto mb-8" />
              <h2 className="text-2xl font-black text-neutral-900 mb-3 tracking-tight">AI is Processing...</h2>
              <p className="text-neutral-500 text-sm mb-6 max-w-xs mx-auto">
                {processingStatus || "Analyzing documents and extracting data. This typically takes 5-20 seconds."}
              </p>
              <p className="text-xs text-neutral-400 italic">Please do not refresh or close this window.</p>
              
              <div className="mt-12 space-y-3">
                <div className="h-1 bg-neutral-100 rounded-full overflow-hidden">
                  <motion.div 
                    className="h-full bg-indigo-600"
                    initial={{ width: "0%" }}
                    animate={{ width: "90%" }}
                    transition={{ duration: 10, ease: "linear" }}
                  />
                </div>
                <div className="flex justify-between items-center text-[10px] font-bold text-neutral-400 uppercase tracking-widest">
                  <span>Extracting</span>
                  <span>Matching</span>
                  <span>Verifying</span>
                </div>
              </div>
            </motion.div>
          )}

          {step === 'REVIEW' && (
            <motion.div 
              key="review"
              initial={{ opacity: 0 }}
              animate={{ opacity: 1 }}
              className="space-y-8"
            >
              <div className="flex flex-col lg:flex-row gap-8 items-start">
                {/* Result Records Sidebar */}
                <div className="w-full lg:w-80 space-y-6 flex-shrink-0 order-2 lg:order-1">
                  <div className="bg-white p-6 rounded-3xl border shadow-xl shadow-neutral-200/50">
                    <h3 className="font-black text-xl mb-6 flex items-center gap-2">
                       Processing Results
                    </h3>
                    
                    <div className="space-y-2 mb-8 max-h-[300px] overflow-y-auto px-1">
                      {batchRecords.map((record, i) => (
                        <button
                          key={record.id}
                          onClick={() => setPreviewRecordIndex(i)}
                          className={cn(
                            "w-full text-left p-3 rounded-xl border transition-all flex items-center gap-3",
                            previewRecordIndex === i 
                              ? "bg-indigo-50 border-indigo-200 ring-2 ring-indigo-500/10 shadow-sm" 
                              : "bg-neutral-50 border-neutral-100 hover:border-indigo-200"
                          )}
                        >
                          <div className={cn(
                            "w-8 h-8 rounded-lg flex items-center justify-center shrink-0",
                            record.status === 'success' ? "bg-green-100 text-green-600" : "bg-red-100 text-red-600"
                          )}>
                            {record.status === 'success' ? <CheckCircle2 className="w-4 h-4" /> : <AlertCircle className="w-4 h-4" />}
                          </div>
                          <div className="flex-1 min-w-0">
                            <p className="text-xs font-bold truncate leading-none mb-1 text-neutral-700">{record.files[0].name}</p>
                            <p className="text-[10px] text-neutral-400 uppercase tracking-widest">
                              {record.status === 'success' ? 'Ready' : 'Error'}
                            </p>
                          </div>
                        </button>
                      ))}
                    </div>

                    <div className="pt-6 border-t space-y-4">
                      <div className="flex items-center justify-between px-1">
                         <span className="text-[10px] font-black uppercase text-neutral-400">Edit Selected Entry</span>
                         <span className="text-[10px] font-bold text-indigo-600 bg-indigo-50 px-2 py-0.5 rounded-full">
                           {previewRecordIndex + 1} / {batchRecords.length}
                         </span>
                      </div>
                      
                      <div className="space-y-4 max-h-[400px] overflow-y-auto px-1 pb-4">
                        {Array.from(new Set(placeholders.map(p => p.key))).map((key: any) => (
                          <div key={key}>
                            <label className="block text-[10px] font-black uppercase tracking-widest text-neutral-400 mb-1.5 ml-1">
                              {key}
                            </label>
                            <input 
                              type="text" 
                              value={batchRecords[previewRecordIndex]?.extractedData[key as string] || ""} 
                              onChange={(e) => {
                                const newVal = e.target.value;
                                setBatchRecords(prev => {
                                  const updated = [...prev];
                                  updated[previewRecordIndex] = {
                                    ...updated[previewRecordIndex],
                                    extractedData: {
                                      ...updated[previewRecordIndex].extractedData,
                                      [key as string]: newVal
                                    }
                                  };
                                  return updated;
                                });
                              }}
                              className="w-full bg-neutral-50 px-4 py-2 rounded-xl border border-neutral-100 text-sm focus:ring-2 focus:ring-indigo-500 outline-none transition-all"
                            />
                          </div>
                        ))}
                      </div>
                    </div>
                    
                    <div className="pt-6 border-t space-y-3">
                      <button 
                        onClick={() => downloadRecordFile(previewRecordIndex)}
                        className="w-full bg-indigo-600 text-white py-3.5 rounded-2xl font-bold flex items-center justify-center gap-2 hover:bg-black transition-all shadow-lg shadow-indigo-200"
                      >
                        <Download className="w-4 h-4" /> Download Selected
                      </button>
                      
                      {batchRecords.length > 1 && (
                        <button 
                          onClick={downloadAllRecords}
                          className="w-full bg-neutral-900 text-white py-3.5 rounded-2xl font-bold flex items-center justify-center gap-2 hover:bg-black transition-all shadow-lg"
                        >
                          <RefreshCw className="w-4 h-4" /> Download All ({batchRecords.length})
                        </button>
                      )}
                      
                      <button 
                        onClick={resetAll}
                        className="w-full text-neutral-400 text-sm font-semibold hover:text-neutral-900 transition-all py-2"
                      >
                        Start Over
                      </button>
                    </div>
                  </div>
                </div>

                {/* Document Preview Area */}
                <div className="flex-1 bg-white rounded-3xl border min-h-[600px] overflow-hidden order-1 lg:order-2 self-stretch">
                   <div className="p-4 border-b flex justify-between items-center bg-neutral-50/50">
                      <span className="text-xs font-bold text-neutral-400 uppercase tracking-widest">
                        Review: {batchRecords[previewRecordIndex]?.files[0].name}
                      </span>
                      <div className="flex items-center gap-2">
                         <span className="w-2 h-2 bg-green-500 rounded-full animate-pulse" />
                         <span className="text-[10px] font-bold">Matched Fields Highlighted</span>
                      </div>
                   </div>
                   
                    <div className="p-8 relative bg-neutral-100 flex items-center justify-center min-h-[800px]">
                      {isAllOffice ? (
                        <div className="relative w-full max-w-sm">
                           <div className="bg-white p-12 rounded-3xl shadow-2xl text-center">
                              <div className={cn(
                                "w-20 h-20 rounded-2xl flex items-center justify-center mx-auto mb-6",
                                targetFiles[previewFileIndex]?.name.match(/\.docx$/i) ? "bg-blue-100 text-blue-600" : "bg-green-100 text-green-600"
                              )}>
                                 {targetFiles[previewFileIndex]?.name.match(/\.docx$/i) ? <FileIconW className="w-10 h-10" /> : <Table className="w-10 h-10" />}
                              </div>
                              <h4 className="text-xl font-bold mb-1 truncate px-4">{targetFiles[previewFileIndex]?.name || 'Template'}</h4>
                              <p className="text-neutral-500 text-xs mb-6">
                                 Record {previewRecordIndex + 1} • {excelPlaceholders.filter(p => p.fileIndex === previewFileIndex).length} Fields
                              </p>
                              <div className="bg-indigo-50 p-4 rounded-xl inline-flex items-center gap-2 text-indigo-700 font-bold text-sm mb-6">
                                 <div className="w-2 h-2 bg-indigo-600 rounded-full animate-pulse" />
                                 Ready to Generate
                              </div>
                              <div className="space-y-2 text-left bg-neutral-50 p-4 rounded-xl border border-neutral-100 max-h-48 overflow-y-auto">
                                 {excelPlaceholders
                                   .filter(p => p.fileIndex === previewFileIndex)
                                   .map((p, i) => (
                                   <div key={i} className="text-[10px] flex flex-col gap-1 border-b border-neutral-200 pb-2 last:border-0 mb-2 last:mb-0">
                                      <div className="flex justify-between gap-4">
                                         <span className="font-bold text-neutral-400">{p.address} ({p.sheetName})</span>
                                         <span className="text-neutral-300 font-mono italic">{"{{"}{p.key}{"}}"}</span>
                                      </div>
                                      <div className="text-indigo-600 font-bold bg-white p-1.5 rounded-lg border border-indigo-100 break-words shadow-sm">
                                         {batchRecords[previewRecordIndex]?.extractedData[p.key] || "N/A"}
                                      </div>
                                   </div>
                                 ))}
                              </div>
                           </div>

                           {targetFiles.length > 1 && (
                             <div className="absolute top-1/2 -translate-y-1/2 -left-16 -right-16 flex justify-between px-4 pointer-events-none">
                               <button 
                                 onClick={() => setPreviewFileIndex(prev => Math.max(0, prev - 1))}
                                 disabled={previewFileIndex === 0}
                                 className="w-12 h-12 bg-white rounded-full shadow-lg flex items-center justify-center pointer-events-auto hover:bg-neutral-100 disabled:opacity-20 disabled:cursor-not-allowed transition-all"
                               >
                                 <ChevronLeft className="w-6 h-6 text-indigo-600" />
                               </button>
                               <button 
                                 onClick={() => setPreviewFileIndex(prev => Math.min(targetFiles.length - 1, prev + 1))}
                                 disabled={previewFileIndex === targetFiles.length - 1}
                                 className="w-12 h-12 bg-white rounded-full shadow-lg flex items-center justify-center pointer-events-auto hover:bg-neutral-100 disabled:opacity-20 disabled:cursor-not-allowed transition-all"
                               >
                                 <ChevronRight className="w-6 h-6 text-indigo-600" />
                               </button>
                             </div>
                           )}
                        </div>
                      ) : (
                        <div className="bg-white p-12 rounded-3xl shadow-xl text-center">
                           <p className="text-neutral-400 text-sm">Visual preview only available for Office templates in this view.</p>
                        </div>
                      )}
                   </div>
                </div>
              </div>
            </motion.div>
          )}
        </AnimatePresence>
      </main>

      {/* Footer Info */}
      <footer className="py-20 text-center opacity-30 mt-auto border-t">
        <p className="text-sm">Built with Gemini 3.5 Flash • Document AI Matcher</p>
      </footer>
    </div>
  );
}
