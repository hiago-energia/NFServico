# LeitorNF

Extração automática de dados de Notas Fiscais de Serviço (NFS-e) com Google Gemini.

## Deploy no Vercel (recomendado)

1. Faça upload desta pasta no GitHub (repositório público ou privado)
2. Acesse [vercel.com](https://vercel.com) e clique em **"Add New Project"**
3. Importe o repositório GitHub
4. Clique em **Deploy** — sem configuração extra necessária
5. Acesse a URL gerada pelo Vercel

## Rodar localmente

```bash
npm install
npm run dev
```

Acesse: http://localhost:3000

## Como usar

1. Obtenha uma chave Gemini gratuita em https://aistudio.google.com/app/apikey
2. Cole a chave no campo "Passo 1" e clique em "Confirmar chave"
3. Arraste os PDFs/imagens das NFs
4. Clique em "Extrair dados com IA"
5. Corrija o que precisar na tabela
6. Exporte para .xlsx

## Campos extraídos

- Número da NF
- Competência (mês/ano)
- Data de emissão
- Prestador de serviço
- CNPJ/CPF
- Tomador
- Descrição do serviço
- Valor
- ISS (%)
- Dados bancários: banco, agência, conta, favorecido
