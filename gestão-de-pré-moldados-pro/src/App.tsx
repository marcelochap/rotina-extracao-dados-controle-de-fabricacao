import { useState } from 'react';
import { Upload, FileText, Download, Loader2, CheckCircle2, AlertTriangle } from 'lucide-react';
import { motion } from 'motion/react';

export default function App() {
  const [file, setFile] = useState<File | null>(null);
  const [loading, setLoading] = useState(false);
  const [result, setResult] = useState<any>(null);

  const handleUpload = async () => {
    if (!file) return;
    setLoading(true);
    const formData = new FormData();
    formData.append('file', file);

    try {
      const res = await fetch('/api/upload', { method: 'POST', body: formData });
      const data = await res.json();
      if (data.dados) {
        setResult(data.dados);
      } else {
        alert("Erro na extração: Verifique o formato da planilha.");
      }
    } catch (error) {
      alert("Erro de conexão com o servidor.");
    } finally {
      setLoading(false);
    }
  };

  const handleDownload = async () => {
    if (!result) return;
    try {
      const res = await fetch('/api/download-excel', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ dados: result }),
      });
      const blob = await res.blob();
      const url = window.URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `EXTRACAO_${result.Produto || 'DADOS'}.xlsx`;
      a.click();
    } catch (error) {
      alert("Erro ao baixar arquivo.");
    }
  };

  return (
    <div className="min-h-screen bg-slate-50 flex items-center justify-center p-4">
      <div className="max-w-2xl w-full space-y-6">
        <header className="text-center space-y-2">
          <h1 className="text-3xl font-black text-slate-900 tracking-tighter uppercase italic">
            Extrator de Produção
          </h1>
          <p className="text-slate-500 font-medium">Carregue o controle e receba o Excel em linha</p>
        </header>

        <div className="card space-y-6">
          {/* Área de Upload */}
          <div 
            className={`border-4 border-dashed rounded-2xl p-10 text-center transition-all cursor-pointer
              ${file ? 'border-blue-500 bg-blue-50' : 'border-slate-200 hover:border-slate-300 bg-white'}`}
            onClick={() => document.getElementById('fileInput')?.click()}
          >
            <input 
              type="file" id="fileInput" className="hidden" accept=".xlsx"
              onChange={(e) => {
                setFile(e.target.files?.[0] || null);
                setResult(null);
              }}
            />
            <div className="flex flex-col items-center gap-3">
              {file ? (
                <>
                  <FileText className="w-16 h-16 text-blue-600" />
                  <span className="text-lg font-bold text-slate-700">{file.name}</span>
                </>
              ) : (
                <>
                  <Upload className="w-16 h-16 text-slate-300" />
                  <span className="text-slate-400 font-bold uppercase tracking-widest">Selecionar Planilha</span>
                </>
              )}
            </div>
          </div>

          {/* Botão de Ação */}
          {!result ? (
            <button 
              disabled={!file || loading}
              onClick={handleUpload}
              className="w-full btn-primary h-14 text-lg uppercase font-black italic tracking-widest disabled:opacity-30"
            >
              {loading ? <Loader2 className="animate-spin" /> : "Extrair Dados Agora"}
            </button>
          ) : (
            <motion.div initial={{ opacity: 0, scale: 0.9 }} animate={{ opacity: 1, scale: 1 }} className="space-y-4">
              <div className="bg-green-50 border-2 border-green-200 rounded-xl p-4 flex items-center gap-3 text-green-700">
                <CheckCircle2 className="w-6 h-6" />
                <span className="font-bold uppercase tracking-tight">Extração concluída com sucesso!</span>
              </div>
              
              <div className="bg-slate-100 rounded-xl p-4 text-xs font-mono overflow-x-auto whitespace-nowrap border border-slate-200">
                <span className="text-slate-400">DADOS DETECTADOS:</span><br/>
                {JSON.stringify(result, null, 2)}
              </div>

              <button 
                onClick={handleDownload}
                className="w-full bg-slate-900 text-white h-14 rounded-xl flex items-center justify-center gap-3 hover:bg-black transition-all uppercase font-black italic tracking-widest"
              >
                <Download className="w-6 h-6" />
                Baixar Excel (.xlsx)
              </button>

              <button 
                onClick={() => { setFile(null); setResult(null); }}
                className="w-full text-slate-400 font-bold uppercase text-xs hover:text-slate-600 transition-colors"
              >
                Limpar e carregar outro
              </button>
            </motion.div>
          )}
        </div>

        <footer className="flex items-center justify-center gap-2 text-slate-400 text-xs font-bold uppercase tracking-widest">
          <AlertTriangle className="w-4 h-4" />
          <span>Lógica de Fallback Ativa (Busca por Rótulo na Coluna A)</span>
        </footer>
      </div>
    </div>
  );
}
