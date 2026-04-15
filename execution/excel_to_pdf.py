import argparse
import os
import sys
from pathlib import Path

def convert_excel_to_pdf(input_dir: str, output_dir: str):
    try:
        import win32com.client
    except ImportError:
        print("Erro: A biblioteca pypiwin32 ou pywin32 não está instalada. Rode: pip install pywin32")
        sys.exit(1)
        
    input_path = Path(input_dir).resolve()
    output_path = Path(output_dir).resolve()
    
    output_path.mkdir(parents=True, exist_ok=True)
    
    excel_files = list(input_path.glob("*.xlsx"))
    # Also ignore temp files like ~$
    excel_files = [f for f in excel_files if not f.name.startswith("~$")]
    
    if not excel_files:
        print(f"Nenhum arquivo .xlsx encontrado em {input_path}")
        return
        
    print(f"Encontrados {len(excel_files)} arquivos para converter.")
    
    # Start Excel application
    try:
        excel = win32com.client.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
    except Exception as e:
        print(f"Erro ao iniciar o Excel via COM: {e}")
        sys.exit(1)
        
    try:
        for file in excel_files:
            pdf_path = output_path / f"{file.stem}.pdf"
            if pdf_path.exists():
                print(f"Pulando {file.name}, PDF já existe.")
                continue
                
            print(f"Convertendo {file.name} para PDF...")
            try:
                wb = excel.Workbooks.Open(str(file))
                # 0 represents xlTypePDF setting
                wb.ExportAsFixedFormat(0, str(pdf_path))
                print(f"Sucesso: {pdf_path.name}")
                wb.Close(False)
            except Exception as e:
                print(f"Erro ao converter {file.name}: {e}")
    finally:
        excel.Quit()

def main():
    parser = argparse.ArgumentParser(description="Converte planilhas Excel para PDF")
    parser.add_argument("--input-dir", required=True, help="Diretório de entrada com arquivos .xlsx")
    parser.add_argument("--output-dir", required=True, help="Diretório de saída para os arquivos .pdf")
    args = parser.parse_args()
    
    convert_excel_to_pdf(args.input_dir, args.output_dir)

if __name__ == "__main__":
    main()
