import express from "express";
import { createServer as createViteServer } from "vite";
import path from "path";
import multer from "multer";
import cors from "cors";
import * as XLSX from 'xlsx';
import db from "./src/lib/db.ts";
import { FabricationExtractor, STANDARD_COLUMNS } from "./src/lib/extractor.ts";

const upload = multer({ storage: multer.memoryStorage() });

async function startServer() {
  const app = express();
  const PORT = 3000;

  app.use(cors());
  app.use(express.json());

  // API: Upload e Extração
  app.post("/api/upload", upload.single('file'), async (req, res) => {
    if (!req.file) return res.status(400).json({ error: "Arquivo ausente" });
    try {
      const extractor = new FabricationExtractor(req.file.buffer);
      const dados = extractor.extract();
      res.json({ status: "success", dados });
    } catch (error) {
      res.status(500).json({ error: "Falha na extração" });
    }
  });

  // API: Gerar Excel para Download
  app.post("/api/download-excel", (req, res) => {
    const { dados } = req.body;
    try {
      const wb = XLSX.utils.book_new();
      
      // Criar objeto ordenado conforme STANDARD_COLUMNS
      const orderedRow = STANDARD_COLUMNS.reduce((acc, col) => {
        acc[col] = dados[col] !== undefined ? dados[col] : 0;
        return acc;
      }, {} as any);

      const ws = XLSX.utils.json_to_sheet([orderedRow], { header: STANDARD_COLUMNS });
      XLSX.utils.book_append_sheet(wb, ws, "Extração");
      const buffer = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
      
      res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
      res.setHeader('Content-Disposition', `attachment; filename=EXTRACAO.xlsx`);
      res.send(buffer);
    } catch (error) {
      res.status(500).send("Erro ao gerar Excel");
    }
  });

  if (process.env.NODE_ENV !== "production") {
    const vite = await createViteServer({ server: { middlewareMode: true }, appType: "spa" });
    app.use(vite.middlewares);
  } else {
    const distPath = path.join(process.cwd(), 'dist');
    app.use(express.static(distPath));
    app.get('*', (req, res) => res.sendFile(path.join(distPath, 'index.html')));
  }

  app.listen(PORT, "0.0.0.0", () => console.log(`Server: http://localhost:${PORT}`));
}

startServer();
