# Testes do Gerador

Sempre com dados **fictícios**. Nunca colocar planilhas reais aqui (a pasta `testes/saida/` é ignorada pelo git).

## Teste automático (para o Claude, outra IA ou quem tiver Python)
Na raiz do repositório:

```
pip install playwright openpyxl
python -m playwright install chromium
python testes/teste_automatico.py
```

O script cria uma planilha fictícia, abre o `index.html` num navegador invisível e confere:
carregamento da planilha, aviso quando os cabeçalhos da linha 3 não batem (colunas trocadas), PDF do certificado, do histórico e de todos, folha de controle com 3 mesas,
Painel de Consulta sem e-mails, termo ou turma, ordem por premiações (Ranking, medalhas que contam, "só os N primeiros" e empate),
título do certificado, assinatura única, texto do histórico e premiações com complemento ("Prata Nacional") (v11.9), tamanho de cada rubrica sem gravar a imagem no navegador (v11.12/v11.13), data automática sem o dia (v11.14), predefinições salvas: salvar, aplicar, exportar, excluir e importar (v12.1), envio em massa com PDF em anexo: pacote .ZIP e envio com um clique pela pasta do OneDrive, escondido por padrão (v12.3/v12.4), certificado de monitoria (aba Monitoria: linhas com erro, filtros, texto, horas por extenso, PDF, .ZIP e e-mails) (v12), nada de aluno gravado no navegador, celular sem rolagem
lateral, proteção contra HTML vindo da planilha e console sem erros.
Termina com **TUDO CERTO** ou com a lista de falhas. Os PDFs e as imagens ficam em `testes/saida/`
para conferir o visual a olho.

## Teste manual (sem instalar nada)
Seguir o checklist da documentação interna (seção 6.6) com uma cópia do modelo vazio da planilha
preenchida com 5 a 10 linhas inventadas.
