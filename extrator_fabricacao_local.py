\
from __future__ import annotations

import argparse
import glob
import math
import re
import datetime
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, List, Sequence, Tuple

import pandas as pd
from openpyxl import load_workbook


STANDARD_COLUMNS = [
    "Produto", "Data", "Central", "Ponto de produção", "Matriz/Forma", "Peso", "PC/TABELA",
    "CIMENTO ARI Kg", "PEDRISCO KG", "AREIA FINA KG", "AREIA ARTIFICIAL KG", "PO DE BRITA KG",
    "BRITA 01 KG", "RECICLADO KG", "M.F. TRAÇO", "% MISTURADOR", "ADITIVO KG", "PIGMENTO KG", "AGUA",
    "Peso CA-60/50 KG", "Peso Tela KG", "Peso Fibra KG", "Espaçador UM", "Granitina KG/M2",
    "PC/TRACO", "PC/DIA", "PC/PLACA", "PC/PALETE", "TRACO/DIA", "PALETE/DIA",
    "RES 1 DIA", "RES 3 DIAS", "RES 7 DIAS",
    "Equipe Produção", "Equipe Armação", "Equipe Dobra",
    "Meta Produção", "Meta Armação", "Meta dobra",
    "Detalhe da dimensão", "Detalhe Armação",
]


@dataclass
class ExtractionResult:
    source_file: str
    output_file: str
    row: Dict[str, Any]
    logs: List[str]


class FabricationExtractor:
    def __init__(self, workbook_path: str | Path):
        self.workbook_path = Path(workbook_path)
        self.wb = load_workbook(self.workbook_path, data_only=True)
        self.ws = self.wb.active
        self.logs: List[str] = []

    def log(self, message: str) -> None:
        self.logs.append(message)

    @staticmethod
    def normalize_text(value: Any) -> str:
        if value is None:
            return ""
        return re.sub(r"\s+", " ", str(value)).strip()

    def cell(self, addr: str) -> Any:
        return self.ws[addr].value

    def clean_number(self, value: Any) -> float:
        if value is None:
            return 0.0
        if isinstance(value, (int, float)) and not (isinstance(value, float) and math.isnan(value)):
            return float(value)

        s = self.normalize_text(value).lower()
        if s in {"", "x", "-", "–"}:
            return 0.0

        for token in ["kgs", "kg", "lts", "lt"]:
            s = s.replace(token, "")
        s = s.replace("ml", " ml")
        s = s.replace("%", "")
        s = s.replace("traços", "").replace("traço", "").replace("tracos", "").replace("traco", "")
        s = s.replace(",", ".")

        m = re.search(r"-?\d+(?:\.\d+)?", s)
        return float(m.group()) if m else 0.0

    def find_label_in_col_a(self, labels: Sequence[str], max_rows: int = 250) -> int | None:
        labels = [self.normalize_text(x).lower() for x in labels]
        for row in range(1, min(self.ws.max_row, max_rows) + 1):
            val = self.ws.cell(row, 1).value
            if val is None:
                continue
            txt = self.normalize_text(val).lower()
            if any(label in txt for label in labels):
                return row
        return None

    def get_num_primary_or_label(self, addr: str, labels: Sequence[str], field_name: str) -> float:
        raw = self.cell(addr)
        n = self.clean_number(raw)
        if n != 0 or (isinstance(raw, (int, float)) and raw == 0):
            self.log(f"{field_name}: endereço primário {addr}")
            return n

        row = self.find_label_in_col_a(labels)
        if row:
            val = self.ws.cell(row, 2).value
            self.log(f"{field_name}: fallback por rótulo na linha {row}")
            return self.clean_number(val)

        self.log(f"{field_name}: não encontrado, preenchido com 0")
        return 0.0

    def get_text_primary_or_label(self, addr: str, labels: Sequence[str], field_name: str) -> str:
        raw = self.cell(addr)
        text = self.normalize_text(raw)
        if text:
            self.log(f"{field_name}: endereço primário {addr}")
            return text

        row = self.find_label_in_col_a(labels)
        if row:
            val = self.ws.cell(row, 2).value
            self.log(f"{field_name}: fallback por rótulo na linha {row}")
            return self.normalize_text(val)

        self.log(f"{field_name}: não encontrado, preenchido com 0")
        return ""

    def find_in_header(self, labels: Sequence[str], default_addr: str = "") -> Any:
        labels = [l.lower() for l in labels]
        for r in range(1, 10):
            for c in range(1, 10):
                val = self.normalize_text(self.ws.cell(r, c).value).lower()
                # Use exact match or contains depending on length to avoid partial mismatches
                # Actually, simply checking if `lab in val` is fine since labels are specific enough
                if any(lab in val for lab in labels):
                    # It might be in the same cell separated by ":"
                    if ":" in val:
                        parts = self.normalize_text(self.ws.cell(r, c).value).split(":", 1)
                        if len(parts) > 1 and parts[1].strip():
                            return parts[1].strip()
                    ans = self.ws.cell(r, c+1).value
                    if ans is not None and str(ans).strip() != "":
                        return ans
        if default_addr:
            return self.cell(default_addr)
        return None

    def get_product(self) -> str:
        # Check new format in A1 maybe
        a1 = self.normalize_text(self.cell("A1"))
        if a1 and "produto" in a1.lower():
            self.log("Produto: A1 com rótulo")
            return re.sub(r"(?i)^produto:\s*", "", a1)
            
        b1 = self.normalize_text(self.cell("B1"))
        if b1:
            self.log("Produto: B1")
            return b1

        for c in range(1, min(self.ws.max_column, 50) + 1):
            v = self.ws.cell(1, c).value
            if v and "produto" in self.normalize_text(v).lower():
                value = self.normalize_text(self.ws.cell(1, c + 1).value)
                if value:
                    self.log("Produto: linha 1 por rótulo")
                    return value

        for r in range(1, 80):
            for c in range(1, 20):
                v = self.ws.cell(r, c).value
                if v:
                    txt = self.normalize_text(v)
                    if len(txt) >= 3 and not re.fullmatch(r"[\d\.,]+", txt):
                        self.log("Produto: primeiro texto significativo")
                        return txt

        self.log("Produto: fallback nome do arquivo")
        return self.workbook_path.stem

    def parse_meta(self, value: Any) -> float:
        txt = self.normalize_text(value)
        m = re.search(r"meta\D*(-?\d+(?:[.,]\d+)?)", txt, flags=re.I)
        return self.clean_number(m.group(1)) if m else 0.0

    def parse_before_dash(self, value: Any) -> float:
        txt = self.normalize_text(value)
        m = re.search(r"(-?\d+(?:[.,]\d+)?)\s*-", txt)
        return self.clean_number(m.group(1)) if m else 0.0

    def sum_row_numbers(self, row: int, max_cols: int = 80) -> float:
        total = 0.0
        for c in range(1, min(self.ws.max_column, max_cols) + 1):
            total += self.clean_number(self.ws.cell(row, c).value)
        return total

    def get_resistance(self, d_addr: str, e_addr: str, f_addr: str, field_name: str) -> float:
        d = self.clean_number(self.cell(d_addr))
        if d != 0:
            self.log(f"{field_name}: {d_addr}")
            return d

        e = self.clean_number(self.cell(e_addr))
        if e != 0:
            self.log(f"{field_name}: {e_addr}")
            return e
            
        f_val = self.clean_number(self.cell(f_addr))
        if f_val != 0:
            self.log(f"{field_name}: {f_addr}")
            return f_val

        self.log(f"{field_name}: não encontrado, preenchido com 0")
        return 0.0

    def find_obs(self, max_rows: int = 260, max_cols: int = 30) -> str:
        obs_list: List[str] = []
        for r in range(1, min(self.ws.max_row, max_rows) + 1):
            for c in range(1, min(self.ws.max_column, max_cols) + 1):
                v = self.ws.cell(r, c).value
                if isinstance(v, str) and "obs:" in v.lower():
                    item = self.normalize_text(v).split("obs:", 1)[-1].strip()
                    if item:
                        obs_list.append(item)

        unique: List[str] = []
        seen = set()
        for item in obs_list:
            if item not in seen:
                seen.add(item)
                unique.append(item)
        return " | ".join(unique)

    def build_dimension_detail(self) -> str:
        obs = self.find_obs()
        start = 29
        for _ in range(10):
            end = start + 5
            parts: List[str] = []
            has_any = False
            for r in range(start, min(end, self.ws.max_row) + 1):
                a = self.normalize_text(self.ws.cell(r, 1).value)
                b = self.normalize_text(self.ws.cell(r, 2).value)
                c = self.normalize_text(self.ws.cell(r, 3).value)
                d = self.normalize_text(self.ws.cell(r, 4).value)

                if any([a, b, c, d]):
                    has_any = True
                if a and b:
                    parts.append(f"{a}: {b}")
                if c and d:
                    parts.append(f"{c}: {d}")

            if has_any and parts:
                text = " | ".join(parts)
                if obs:
                    text += f" | OBS: {obs}"
                return text
            start += 6

        return f"OBS: {obs}" if obs else ""

    def build_armature_detail(self) -> str:
        parts: List[str] = []
        for r in range(36, 49):
            row_items: List[str] = []
            for c in range(1, 7):
                txt = self.normalize_text(self.ws.cell(r, c).value)
                if txt:
                    row_items.append(txt)
            if row_items:
                parts.append(" ".join(row_items))
        return " | ".join(parts)

    def get_equipe_producao(self) -> float:
        total = 0.0
        found = False
        track_labels = ["colaboradores classificados", "não classificados", "nao classificados", "meio oficial", "auxiliar de pd", "operador"]
        for r in range(1, 10):
            for c in range(1, 10):
                val = self.normalize_text(self.ws.cell(r, c).value).lower()
                for label in track_labels:
                    if label in val:
                        ans = self.ws.cell(r, c+1).value
                        total += self.clean_number(ans)
                        found = True
        return total if found else self.sum_row_numbers(3)

    def get_meta_producao(self) -> float:
        for r in range(1, 10):
            for c in range(1, 6):
                val = self.normalize_text(self.ws.cell(r, c).value).lower()
                if "meta" in val and ("fabric" in val or "produ" in val):
                    return self.clean_number(self.ws.cell(r, c+1).value)
        return self.parse_meta(self.cell("A49"))

    def get_meta_armacao(self) -> float:
        for r in range(1, 10):
            for c in range(1, 6):
                val = self.normalize_text(self.ws.cell(r, c).value).lower()
                if "meta" in val and ("arma" in val):
                    return self.clean_number(self.ws.cell(r, c+1).value)
        return self.parse_meta(self.cell("A51"))
        
    def get_equipe_armacao(self) -> float:
        for r in range(1, 10):
            for c in range(1, 6):
                val = self.normalize_text(self.ws.cell(r, c).value).lower()
                if "armador" in val and "meta" not in val:
                    res = self.clean_number(self.ws.cell(r, c+1).value)
                    if res != 0: return res
        return self.parse_before_dash(self.cell("A51"))

    def extract(self) -> Dict[str, Any]:
        produto = self.get_product()
        
        ad_label = self.normalize_text(self.cell("A19")).lower()
        ad_raw = self.cell("B19")
        aditivo = self.get_num_primary_or_label("B19", ["aditivo"], "ADITIVO KG")
        if "ml" in ad_label or (isinstance(ad_raw, str) and "ml" in ad_raw.lower()):
            aditivo = aditivo / 1000.0

        row = {
            "Produto": produto,
            "Data": self.find_in_header(["data de fabricação", "data", "data de fabricacao"], "B2") or 0,
            "Central": 0,
            "Ponto de produção": self.find_in_header(["ponto de produção", "ponto de producao", "ponto de trabalho", "ponto"], "B5") or self.get_text_primary_or_label("B5", ["ponto de produção", "ponto de producao", "ponto"], "Ponto de produção") or 0,
            "Matriz/Forma": self.find_in_header(["matriz", "forma"], "F1") or self.get_text_primary_or_label("F1", ["matriz", "forma"], "Matriz/Forma") or 0,
            "Peso": self.clean_number(self.find_in_header(["peso da peça", "peso da peca", "peso unitário", "peso unitario"], "D2")),
            "PC/TABELA": 0,
            "CIMENTO ARI Kg": self.get_num_primary_or_label("B7", ["cimento", "kg de cimento"], "CIMENTO ARI Kg"),
            "PEDRISCO KG": self.get_num_primary_or_label("B8", ["pedrisco"], "PEDRISCO KG"),
            "AREIA FINA KG": self.get_num_primary_or_label("B9", ["areia fina"], "AREIA FINA KG"),
            "AREIA ARTIFICIAL KG": self.get_num_primary_or_label("B10", ["areia artificial"], "AREIA ARTIFICIAL KG"),
            "PO DE BRITA KG": self.get_num_primary_or_label("B11", ["po de brita", "pó de brita"], "PO DE BRITA KG"),
            "BRITA 01 KG": self.get_num_primary_or_label("B12", ["brita 01", "brita 1"], "BRITA 01 KG"),
            "RECICLADO KG": self.get_num_primary_or_label("B13", ["reciclado"], "RECICLADO KG"),
            "M.F. TRAÇO": self.get_num_primary_or_label("B25", ["modo de finura", "finura"], "M.F. TRAÇO"),
            "% MISTURADOR": self.get_num_primary_or_label("B16", ["misturador", "fator misturador"], "% MISTURADOR"),
            "ADITIVO KG": aditivo,
            "PIGMENTO KG": self.get_num_primary_or_label("B20", ["pigmento", "kg de pigmento"], "PIGMENTO KG"),
            "AGUA": self.get_num_primary_or_label("B21", ["agua", "água", "água/traço", "agua/traço"], "AGUA"),
            "Peso CA-60/50 KG": self.clean_number(self.find_in_header(["peso da armação", "peso da armacao"], "F2")),
            "Peso Tela KG": 0,
            "Peso Fibra KG": 0,
            "Espaçador UM": 0,
            "Granitina KG/M2": 0,
            "PC/TRACO": self.get_num_primary_or_label("B18", ["producao por traco", "produção por traço", "pc/traco"], "PC/TRACO"),
            "PC/DIA": self.get_num_primary_or_label("B23", ["total produzido", "total produzido no dia", "pc/dia", "total"], "PC/DIA"),
            "PC/PLACA": self.clean_number(self.cell("D16")),
            "PC/PALETE": self.clean_number(self.cell("D17")),
            "TRACO/DIA": self.clean_number(self.cell("B24")),
            "PALETE/DIA": self.clean_number(self.cell("D20")),
            "RES 1 DIA": self.get_resistance("D22", "E22", "F22", "RES 1 DIA"),
            "RES 3 DIAS": self.get_resistance("D23", "E23", "F23", "RES 3 DIAS"),
            "RES 7 DIAS": self.get_resistance("D24", "E24", "F24", "RES 7 DIAS"),
            "Equipe Produção": self.get_equipe_producao(),
            "Equipe Armação": self.get_equipe_armacao(),
            "Equipe Dobra": 0,
            "Meta Produção": self.get_meta_producao(),
            "Meta Armação": self.get_meta_armacao(),
            "Meta dobra": 0,
            "Detalhe da dimensão": self.build_dimension_detail() or 0,
            "Detalhe Armação": self.build_armature_detail() or 0,
        }
        return row


def sanitize_filename(name: str) -> str:
    safe = re.sub(r"[^\w\-]+", "_", str(name)).strip("_")
    return safe[:80] or "SEM_PRODUTO"


def expand_inputs(patterns: Sequence[str]) -> List[str]:
    files: List[str] = []
    for pattern in patterns:
        matches = glob.glob(pattern)
        if matches:
            files.extend(matches)
        else:
            p = Path(pattern)
            if p.exists() and p.is_file():
                files.append(str(p))
    # preserve order, remove duplicates
    unique = []
    seen = set()
    for f in files:
        if f not in seen:
            seen.add(f)
            unique.append(f)
    return unique


def export_single(row: Dict[str, Any], source_file: str, output_dir: Path) -> str:
    output_dir.mkdir(parents=True, exist_ok=True)
    produto = sanitize_filename(row["Produto"])
    agora = datetime.datetime.now().strftime("%Y-%m-%d")
    out_path = output_dir / f"{agora}_EXTRACAO_{produto}.xlsx"
    df = pd.DataFrame([[row.get(col, 0) for col in STANDARD_COLUMNS]], columns=STANDARD_COLUMNS)
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="EXTRACAO")
    return str(out_path)


def export_consolidated(results: Sequence[ExtractionResult], output_dir: Path) -> str:
    output_dir.mkdir(parents=True, exist_ok=True)
    agora = datetime.datetime.now().strftime("%Y-%m-%d")
    out_path = output_dir / f"{agora}_CONSOLIDADO_EXTRACOES.xlsx"

    rows = []
    logs = []
    for res in results:
        item = {col: res.row.get(col, 0) for col in STANDARD_COLUMNS}
        item["Arquivo origem"] = Path(res.source_file).name
        rows.append(item)
        for log in res.logs:
            logs.append({"Arquivo origem": Path(res.source_file).name, "Log": log})

    df_rows = pd.DataFrame(rows)
    df_logs = pd.DataFrame(logs if logs else [{"Arquivo origem": "", "Log": "Sem logs"}])

    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        df_rows.to_excel(writer, index=False, sheet_name="EXTRACOES")
        df_logs.to_excel(writer, index=False, sheet_name="LOGS")

    return str(out_path)


def process_files(files: Sequence[str], output_dir: Path, consolidated: bool = False, move_processed_to: Path | None = None) -> Tuple[List[ExtractionResult], str | None]:
    results: List[ExtractionResult] = []

    for file_path in files:
        extractor = FabricationExtractor(file_path)
        row = extractor.extract()
        
        if row.get("Peso", 0) <= 0:
            print(f"[{Path(file_path).name}] AVISO: Peso da peça não preenchido (0).")
            extractor.log("AVISO: Peso da peça não preenchido (0). Verifique a planilha original.")

        output_file = export_single(row, file_path, output_dir)
        results.append(ExtractionResult(
            source_file=str(file_path),
            output_file=output_file,
            row=row,
            logs=extractor.logs
        ))
        
        # Mover o arquivo para pasta de Lançados caso a opção esteja ativada
        if move_processed_to:
            try:
                move_processed_to.mkdir(parents=True, exist_ok=True)
                import shutil
                dest = move_processed_to / Path(file_path).name
                shutil.move(str(file_path), str(dest))
            except Exception as e:
                extractor.logs.append(f"Erro ao mover o arquivo para lançados: {e}")

    consolidated_path = export_consolidated(results, output_dir) if consolidated and results else None
    return results, consolidated_path


def main() -> None:
    parser = argparse.ArgumentParser(description="Extrator local de controle de fabricação")
    parser.add_argument("--input", nargs="+", required=True, help="Arquivos, padrões glob ou caminhos")
    parser.add_argument("--output-dir", default="saida", help="Diretório de saída")
    parser.add_argument("--consolidated", action="store_true", help="Gerar consolidado")
    parser.add_argument("--move-processed-to", help="Diretório de destino (ex: Lançados) para mover os arquivos originais ao concluir")
    args = parser.parse_args()

    files = expand_inputs(args.input)
    if not files:
        raise SystemExit("Nenhum arquivo encontrado para processar.")

    output_dir = Path(args.output_dir)
    move_dir = Path(args.move_processed_to) if args.move_processed_to else None
    results, consolidated_path = process_files(files, output_dir, consolidated=args.consolidated, move_processed_to=move_dir)

    print("\nPROCESSAMENTO CONCLUÍDO")
    for res in results:
        print(f"- {Path(res.source_file).name} -> {res.output_file}")

    if consolidated_path:
        print(f"- Consolidado -> {consolidated_path}")


if __name__ == "__main__":
    main()
