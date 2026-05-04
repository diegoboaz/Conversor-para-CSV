import React, { useState, useRef } from 'react';
import * as XLSX from 'xlsx';
import { Upload, FileSpreadsheet, Download, RefreshCw, CheckCircle, AlertCircle, FileText } from 'lucide-react';

interface FileData {
  name: string;
  size: number;
  type: string;
  workbook: XLSX.WorkBook;
}

const App: React.FC = () => {
  const [file, setFile] = useState<FileData | null>(null);
  const [isConverting, setIsConverting] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [sheets, setSheets] = useState<string[]>([]);
  const [selectedSheet, setSelectedSheet] = useState<string>('');
  const fileInputRef = useRef<HTMLInputElement>(null);

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const selectedFile = e.target.files?.[0];
    if (selectedFile) {
      processFile(selectedFile);
    }
  };

  const processFile = (file: File) => {
    setError(null);
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target?.result as ArrayBuffer);
        const workbook = XLSX.read(data, { type: 'array' });
        
        setFile({
          name: file.name,
          size: file.size,
          type: file.type,
          workbook: workbook
        });
        
        setSheets(workbook.SheetNames);
        setSelectedSheet(workbook.SheetNames[0]);
      } catch (err) {
        setError('Erro ao ler o arquivo Excel. Verifique se o arquivo não está corrompido.');
        console.error(err);
      }
    };
    reader.onerror = () => {
      setError('Erro ao carregar o arquivo.');
    };
    reader.readAsArrayBuffer(file);
  };

  const handleConvert = () => {
    if (!file || !selectedSheet) return;

    setIsConverting(true);
    setTimeout(() => {
      try {
        const worksheet = file.workbook.Sheets[selectedSheet];
        const csv = XLSX.utils.sheet_to_csv(worksheet, { FS: ',' });
        
        const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
        const url = URL.createObjectURL(blob);
        const link = document.createElement('a');
        
        const fileName = file.name.split('.').slice(0, -1).join('.');
        link.setAttribute('href', url);
        link.setAttribute('download', `${fileName}_${selectedSheet}.csv`);
        link.style.visibility = 'hidden';
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);
        
        setIsConverting(false);
      } catch (err) {
        setError('Erro durante a conversão.');
        setIsConverting(false);
      }
    }, 500);
  };

  const formatBytes = (bytes: number, decimals = 2) => {
    if (bytes === 0) return '0 Bytes';
    const k = 1024;
    const dm = decimals < 0 ? 0 : decimals;
    const sizes = ['Bytes', 'KB', 'MB', 'GB'];
    const i = Math.floor(Math.log(bytes) / Math.log(k));
    return parseFloat((bytes / Math.pow(k, i)).toFixed(dm)) + ' ' + sizes[i];
  };

  const reset = () => {
    setFile(null);
    setError(null);
    setSheets([]);
    setSelectedSheet('');
    if (fileInputRef.current) {
      fileInputRef.current.value = '';
    }
  };

  return (
    <div className="min-h-screen bg-slate-50 flex flex-col items-center justify-center p-4">
      <div className="max-w-2xl w-full bg-white rounded-2xl shadow-xl overflow-hidden">
        <div className="bg-indigo-600 p-8 text-white text-center">
          <h1 className="text-3xl font-bold mb-2">Excel para CSV</h1>
          <p className="text-indigo-100 opacity-90">Converta planilhas Excel para CSV delimitado por vírgula em segundos.</p>
        </div>

        <div className="p-8">
          {!file ? (
            <div 
              onClick={() => fileInputRef.current?.click()}
              onDragOver={(e) => e.preventDefault()}
              onDrop={(e) => {
                e.preventDefault();
                const droppedFile = e.dataTransfer.files[0];
                if (droppedFile) processFile(droppedFile);
              }}
              className="border-3 border-dashed border-slate-200 rounded-xl p-12 flex flex-col items-center justify-center cursor-pointer hover:border-indigo-400 hover:bg-indigo-50 transition-all group"
            >
              <div className="bg-indigo-100 p-4 rounded-full mb-4 group-hover:scale-110 transition-transform">
                <Upload className="w-8 h-8 text-indigo-600" />
              </div>
              <p className="text-lg font-medium text-slate-700">Clique ou arraste um arquivo Excel aqui</p>
              <p className="text-sm text-slate-400 mt-2">Suporta .xlsx, .xls e .csv</p>
              <input 
                type="file" 
                ref={fileInputRef}
                onChange={handleFileChange}
                accept=".xlsx,.xls,.csv"
                className="hidden"
              />
            </div>
          ) : (
            <div className="space-y-6">
              <div className="flex items-center p-4 bg-indigo-50 border border-indigo-100 rounded-lg">
                <div className="bg-indigo-600 p-2 rounded-lg mr-4">
                  <FileSpreadsheet className="w-6 h-6 text-white" />
                </div>
                <div className="flex-1">
                  <h3 className="font-semibold text-slate-800 truncate">{file.name}</h3>
                  <p className="text-xs text-slate-500 uppercase tracking-wider">{formatBytes(file.size)}</p>
                </div>
                <button 
                  onClick={reset}
                  className="text-slate-400 hover:text-red-500 transition-colors"
                >
                  <RefreshCw className="w-5 h-5" />
                </button>
              </div>

              {sheets.length > 1 && (
                <div>
                  <label className="block text-sm font-medium text-slate-700 mb-2">
                    Escolha a aba que deseja converter:
                  </label>
                  <div className="grid grid-cols-2 gap-2 sm:grid-cols-3">
                    {sheets.map((sheet) => (
                      <button
                        key={sheet}
                        onClick={() => setSelectedSheet(sheet)}
                        className={`px-3 py-2 text-sm rounded-md border transition-all truncate ${
                          selectedSheet === sheet
                            ? 'bg-indigo-600 border-indigo-600 text-white shadow-md'
                            : 'bg-white border-slate-200 text-slate-600 hover:border-indigo-300'
                        }`}
                      >
                        {sheet}
                      </button>
                    ))}
                  </div>
                </div>
              )}

              <button
                onClick={handleConvert}
                disabled={isConverting}
                className="w-full bg-indigo-600 hover:bg-indigo-700 disabled:bg-indigo-400 text-white py-4 px-6 rounded-xl font-bold text-lg flex items-center justify-center gap-2 shadow-lg hover:shadow-xl transition-all"
              >
                {isConverting ? (
                  <>
                    <RefreshCw className="w-6 h-6 animate-spin" />
                    Convertendo...
                  </>
                ) : (
                  <>
                    <Download className="w-6 h-6" />
                    Converter e Baixar CSV
                  </>
                )}
              </button>
            </div>
          )}

          {error && (
            <div className="mt-6 flex items-center gap-3 p-4 bg-red-50 border border-red-100 text-red-700 rounded-lg">
              <AlertCircle className="w-5 h-5 flex-shrink-0" />
              <p className="text-sm font-medium">{error}</p>
            </div>
          )}
        </div>

        <div className="bg-slate-50 border-t border-slate-100 px-8 py-4 flex flex-col sm:flex-row justify-between items-center text-xs text-slate-500 gap-4">
          <div className="flex items-center gap-1">
            <CheckCircle className="w-4 h-4 text-green-500" />
            Processado localmente no seu navegador
          </div>
          <div className="flex items-center gap-4">
            <span className="flex items-center gap-1"><FileText className="w-3 h-3" /> Separador: Vírgula (,)</span>
          </div>
        </div>
      </div>
      
      <p className="mt-8 text-slate-400 text-sm">
        Ferramenta de conversão segura e gratuita. Seus dados nunca saem do seu computador.
      </p>
    </div>
  );
};

export default App;
