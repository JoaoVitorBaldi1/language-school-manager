# LinguaFlow Manager

Aplicação web demonstrativa para gerenciamento de alunos, professores,
empresas parceiras e carga mensal de aulas de uma escola de idiomas.

> Todos os nomes, empresas, valores e horários presentes neste repositório
> são fictícios e foram criados exclusivamente para demonstração.

## Funcionalidades

- Cadastro, edição, cancelamento, reativação e exclusão de alunos
- Cadastro de professores e empresas
- Controle de dias, horários, duração e valor
- Relatório mensal de horas por professor
- Persistência em planilha Excel
- Interface web responsiva consumindo uma API Flask

## Tecnologias

- Python
- Flask
- Flask-CORS
- OpenPyXL
- HTML, CSS e JavaScript

## Como executar

```bash
python -m venv .venv
```

Windows:

```bash
.venv\Scripts\activate
```

Linux/macOS:

```bash
source .venv/bin/activate
```

Depois:

```bash
pip install -r requirements.txt
python main.py
```

Abra `http://localhost:5000`.

Na primeira execução, a aplicação copia `data/sample_data.xlsx` para
`data/app_data.xlsx`. A cópia de trabalho é ignorada pelo Git e pode ser
alterada sem modificar a base de demonstração.

## Privacidade

A versão original foi criada para resolver uma necessidade real de gestão.
Esta versão pública foi generalizada: identidade visual, nomes, empresas e
dados operacionais foram substituídos. As planilhas originais não fazem parte
do repositório.

## Estrutura

```text
Language_School_Manager/
├── data/
│   └── sample_data.xlsx
├── static/
│   └── index.html
├── main.py
├── aluno.py
├── teacher.py
├── requirements.txt
├── .env.example
├── .gitignore
└── README.md
```
