import Database from 'better-sqlite3';

const db = new Database('database.db');

db.exec(`
  CREATE TABLE IF NOT EXISTS produtos_tabela (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    codigo TEXT,
    descricao TEXT
  );
`);

const count = db.prepare('SELECT count(*) as count FROM produtos_tabela').get() as { count: number };
if (count.count === 0) {
  const insert = db.prepare('INSERT INTO produtos_tabela (codigo, descricao) VALUES (?, ?)');
  const data = [
    ['3164', 'ABRIGO DE PROTECAO P/ CX DE REGISTRO 60X55X22X3.5'],
    ['3165', 'ABRIGO DE PROTECAO P/ CX DE REGISTRO 70X58X30X04CM'],
    ['3166', 'ABRIGO PARA HIDROMETRO 0,60X1,00X0,15 LD DIREITO'],
    ['3167', 'ABRIGO PARA HIDROMETRO 0,60X1,00X0,15 LD ESQUERDO'],
    ['3170', 'ADUELA DE CONC ARMADA MACHO E FEMEA 600X 300MM'],
    ['1189', 'ADUELA DE CONC ARMADA MACHO E FEMEA 600X 400MM'],
    ['2064', 'BLOQUETE RETANGULAR NATURAL'],
    ['1138', 'BLOCO (MEIA CANALETA) 09X19X19CM 4,5MPA'],
    ['1118', 'BLOCO (MEIO BLOCO) 09X19X19CM 4,5MPA']
  ];
  for (const [cod, desc] of data) insert.run(cod, desc);
}

export default db;
