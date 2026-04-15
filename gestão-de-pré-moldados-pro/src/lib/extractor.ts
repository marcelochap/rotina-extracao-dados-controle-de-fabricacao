import * as XLSX from 'xlsx';

export const STANDARD_COLUMNS = [
  "Produto", "Data", "Central", "Ponto de produção", "Matriz/Forma", "Peso", "PC/TABELA",
  "CIMENTO ARI Kg", "PEDRISCO KG", "AREIA FINA KG", "AREIA ARTIFICIAL KG", "PO DE BRITA KG",
  "BRITA 01 KG", "RECICLADO KG", "M.F. TRAÇO", "% MISTURADOR", "ADITIVO KG", "PIGMENTO KG", "AGUA",
  "Peso CA-60/50 KG", "Peso Tela KG", "Peso Fibra KG", "Espaçador UM", "Granitina KG/M2",
  "PC/TRACO", "PC/DIA", "PC/PLACA", "PC/PALETE", "TRACO/DIA", "PALETE/DIA",
  "RES 1 DIA", "RES 3 DIAS", "RES 7 DIAS",
  "Equipe Produção", "Equipe Armação", "Equipe Dobra",
  "Meta Produção", "Meta Armação", "Meta dobra",
  "Detalhe da dimensão", "Detalhe Armação",
];

export class FabricationExtractor {
  private workbook: XLSX.WorkBook;
  private sheet: XLSX.WorkSheet;

  constructor(buffer: Buffer) {
    this.workbook = XLSX.read(buffer, { type: 'buffer', cellDates: true });
    this.sheet = this.workbook.Sheets[this.workbook.SheetNames[0]];
  }

  private cleanNum(val: any): number {
    if (val === undefined || val === null) return 0;
    if (typeof val === 'number') return val;
    const s = String(val).toLowerCase().trim();
    if (['', 'x', '-', '–'].includes(s)) return 0;
    const cleaned = s.replace(',', '.').replace(/kg|ml|lt|%/g, '').trim();
    const match = cleaned.match(/-?\d+(\.\d+)?/);
    return match ? parseFloat(match[0]) : 0;
  }

  private findLabelInColA(labels: string[]): number | null {
    const range = XLSX.utils.decode_range(this.sheet['!ref'] || 'A1:A100');
    for (let r = range.s.r; r <= range.e.r; r++) {
      const cell = this.sheet[XLSX.utils.encode_cell({ r, c: 0 })];
      if (cell && cell.v) {
        const txt = String(cell.v).toLowerCase();
        if (labels.some(l => txt.includes(l.toLowerCase()))) return r;
      }
    }
    return null;
  }

  private getNum(addr: string, labels: string[]): number {
    const val = this.sheet[addr]?.v;
    const n = this.cleanNum(val);
    if (n !== 0) return n;
    const row = this.findLabelInColA(labels);
    return row !== null ? this.cleanNum(this.sheet[XLSX.utils.encode_cell({ r: row, c: 1 })]?.v) : 0;
  }

  private getTxt(addr: string, labels: string[]): string {
    const val = this.sheet[addr]?.v;
    if (val) return String(val).trim();
    const row = this.findLabelInColA(labels);
    return row !== null ? String(this.sheet[XLSX.utils.encode_cell({ r: row, c: 1 })]?.v || '').trim() : "";
  }

  extract(): Record<string, any> {
    const data: Record<string, any> = {};
    
    data["Produto"] = this.getTxt('B1', ['produto']) || "SEM NOME";
    data["Data"] = this.sheet['B2']?.v || 0;
    data["Central"] = 0;
    data["Ponto de produção"] = this.getTxt('B5', ['ponto']) || 0;
    data["Matriz/Forma"] = this.getTxt('F1', ['matriz', 'forma']) || 0;
    data["Peso"] = this.cleanNum(this.sheet['D2']?.v);
    data["PC/TABELA"] = 0;
    data["CIMENTO ARI Kg"] = this.getNum('B7', ['cimento']);
    data["PEDRISCO KG"] = this.getNum('B8', ['pedrisco']);
    data["AREIA FINA KG"] = this.getNum('B9', ['areia fina']);
    data["AREIA ARTIFICIAL KG"] = this.getNum('B10', ['areia artificial']);
    data["PO DE BRITA KG"] = this.getNum('B11', ['po de brita', 'pó de brita']);
    data["BRITA 01 KG"] = this.getNum('B12', ['brita 01', 'brita 1']);
    data["RECICLADO KG"] = this.getNum('B13', ['reciclado']);
    data["M.F. TRAÇO"] = this.getNum('B25', ['finura']);
    data["% MISTURADOR"] = this.getNum('B16', ['misturador']);
    
    let adRaw = this.sheet['B19']?.v;
    let aditivo = this.cleanNum(adRaw);
    if (typeof adRaw === 'string' && adRaw.toLowerCase().includes('ml')) aditivo /= 1000;
    data["ADITIVO KG"] = aditivo || this.getNum('B19', ['aditivo']);

    data["PIGMENTO KG"] = this.getNum('B20', ['pigmento']);
    data["AGUA"] = this.getNum('B21', ['agua', 'água']);
    data["Peso CA-60/50 KG"] = this.cleanNum(this.sheet['F2']?.v);
    data["Peso Tela KG"] = 0;
    data["Peso Fibra KG"] = 0;
    data["Espaçador UM"] = 0;
    data["Granitina KG/M2"] = 0;
    data["PC/TRACO"] = this.getNum('B18', ['pc/traco', 'por traço']);
    data["PC/DIA"] = this.getNum('B23', ['pc/dia', 'total produzido']);
    data["PC/PLACA"] = this.cleanNum(this.sheet['D16']?.v);
    data["PC/PALETE"] = this.cleanNum(this.sheet['D17']?.v);
    data["TRACO/DIA"] = this.cleanNum(this.sheet['B24']?.v);
    data["PALETE/DIA"] = this.cleanNum(this.sheet['D20']?.v);
    data["RES 1 DIA"] = this.cleanNum(this.sheet['D22']?.v) || this.cleanNum(this.sheet['E22']?.v);
    data["RES 3 DIAS"] = this.cleanNum(this.sheet['D23']?.v) || this.cleanNum(this.sheet['E23']?.v);
    data["RES 7 DIAS"] = this.cleanNum(this.sheet['D24']?.v) || this.cleanNum(this.sheet['E24']?.v);
    
    // Equipes (Soma linha 3 para produção)
    let equipeProd = 0;
    for (let c = 0; c < 20; c++) equipeProd += this.cleanNum(this.sheet[XLSX.utils.encode_cell({ r: 2, c })]?.v);
    data["Equipe Produção"] = equipeProd;
    data["Equipe Armação"] = this.cleanNum(String(this.sheet['A51']?.v || '').split('-')[0]);
    data["Equipe Dobra"] = 0;
    
    // Metas
    const parseMeta = (v: any) => {
      const m = String(v || '').match(/meta\D*(\d+)/i);
      return m ? parseFloat(m[1]) : 0;
    };
    data["Meta Produção"] = parseMeta(this.sheet['A49']?.v);
    data["Meta Armação"] = parseMeta(this.sheet['A51']?.v);
    data["Meta dobra"] = 0;
    
    data["Detalhe da dimensão"] = `${this.sheet['A29']?.v || ''}: ${this.sheet['B29']?.v || ''}`;
    data["Detalhe Armação"] = `${this.sheet['A36']?.v || ''} ${this.sheet['B36']?.v || ''}`.trim();

    return data;
  }
}
