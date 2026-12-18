"""Teste automático do Gerador CTO com dados FICTÍCIOS.

Uso (na raiz do repositório):
    pip install playwright openpyxl
    python -m playwright install chromium
    python testes/teste_automatico.py

O teste cria uma planilha fictícia em testes/saida/ (nunca usar dados reais),
abre o index.html local num navegador invisível, servindo as bibliotecas de vendor/,
e confere: carregamento, PDFs (certificado, histórico, todos), folha de controle com
3 mesas, Painel de Consulta sem e-mails/termo/turma, nada gravado no navegador,
janela de e-mails com escolha de olimpíadas, filtro de várias olimpíadas no painel,
ordem por premiações (v11.9), título/assinatura única/texto do histórico (v11.9), certificado e e-mails de monitoria (v12), celular sem rolagem lateral, proteção contra HTML vindo da planilha e console sem erros.
Termina com "TUDO CERTO" ou com a lista de falhas.
"""
import asyncio, json, os, re, sys
from pathlib import Path

import openpyxl
from playwright.async_api import async_playwright

RAIZ = Path(__file__).resolve().parent.parent
SAIDA = RAIZ / 'testes' / 'saida'
SAIDA.mkdir(parents=True, exist_ok=True)
URL_VENDOR = 'https://ctomackenziebrasilia.github.io/gerador-cto/vendor/'

CABECALHO = ['STATUS', 'TERMO', 'E-MAIL ALUNO', 'ALUNO', 'S/T', 'OLIMPÍADA', 'SIGLA', 'ANO',
             'PREMIAÇÃO', 'E-MAIL 1', 'E-MAIL 2', 'OBSERVAÇÃO']
OBMEP = 'Olimpíada Brasileira de Matemática das Escolas Públicas'
LINHAS = [
    ('realizada', 'aceito', 12345, 'Ana Fictícia Souza', '1A', OBMEP, 'OBMEP', 2026, 'Ouro', 'resp1@exemplo.invalid', 'resp2@exemplo.invalid', ''),
    ('realizada', 'pendente', 23456, 'Bruno Teste Lima', '2B', 'Olimpíada Brasileira de Física', 'OBF', 2026, 'Prata', 'b@exemplo.invalid', '', ''),
    ('aguardando', 'revogado', 34567, 'Carla <b>Exemplo</b>', '3C', 'Olimpíada Brasileira de Química', 'OBQ', 2025, 'Bronze', '', '', ''),
    ('aguardando', 'aceito', 45678, 'Daniel Modelo', '1A', OBMEP, 'OBMEP', 2026, 'Menção Honrosa', 'd@exemplo.invalid', '', ''),
    ('realizada', 'aceito', 12345, 'Ana Fictícia Souza', '1A', 'Olimpíada Brasileira de Física', 'OBF', 2025, 'Bronze', 'resp1@exemplo.invalid', '', ''),
    ('realizada', 'aceito', 56789, 'Eduardo Ficção', '2A', 'Olimpíada Brasileira de Informática', 'OBI', 2026, '', '', '', ''),
    ('realizada', 'aceito', 67890, 'Fernanda Simulada', '3A', 'Olimpíada Brasileira de Biologia', 'OBB', 2026, 'Ouro', 'f@exemplo.invalid', '', ''),
    ('realizada', 'aceito', 78901, 'Gabriel Inventado', '2C', 'Olimpíada Brasileira de Astronomia', 'OBA', 2026, 'Prata', 'g@exemplo.invalid', 'g2@exemplo.invalid', ''),
    ('realizada', 'pendente', 89012, 'Helena Hipotética', '1B', OBMEP, 'OBMEP', 2026, 'Bronze', 'h@exemplo.invalid', '', ''),
    ('realizada', 'aceito', 90123, 'Igor Imaginário', '3B', 'Olimpíada Brasileira de Física', 'OBF', 2026, 'Ouro', 'i@exemplo.invalid', '', ''),
]


OIMSF = 'Olimpíada Internacional Matemática Sem Fronteiras'
# v11.9: premiações com complemento (Nacional/Regional) para a planilha de ordenação
LINHAS_OIMSF = [
    ('realizada', 'aceito', 12345, 'Ana Fictícia Souza', '1A', OIMSF, 'OIMSF', 2026, 'Prata Nacional', '', '', ''),
    ('realizada', 'aceito', 12345, 'Ana Fictícia Souza', '1A', OIMSF, 'OIMSF', 2026, 'Prata Regional', '', '', ''),
    ('realizada', 'aceito', 90123, 'Igor Imaginário', '3B', OIMSF, 'OIMSF', 2026, 'Ouro Regional', '', '', ''),
    ('realizada', 'pendente', 23456, 'Bruno Teste Lima', '2B', OIMSF, 'OIMSF', 2026, 'Bronze Nacional', '', '', ''),
]


def criar_planilha(trocar_colunas=False, extras=None):
    """trocar_colunas=True cria uma planilha com OLIMPÍADA e PREMIAÇÃO trocadas (para testar o aviso)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Geral'
    ws['A1'] = 'Planilha FICTÍCIA de teste'
    cab = list(CABECALHO)
    if trocar_colunas:
        cab[5], cab[8] = cab[8], cab[5]
    for j, h in enumerate(cab, 1):
        ws.cell(row=3, column=j, value=h)
    for i, linha in enumerate(LINHAS + (extras or [])):
        linha = list(linha)
        if trocar_colunas:
            linha[5], linha[8] = linha[8], linha[5]
        for j, v in enumerate(linha, 1):
            ws.cell(row=4 + i, column=j, value=v)
    caminho = SAIDA / ('planilha_colunas_trocadas.xlsx' if trocar_colunas else
                       'planilha_ficticia_oimsf.xlsx' if extras else 'planilha_ficticia.xlsx')
    wb.save(caminho)
    return str(caminho)


# v12: aba Monitoria (uma linha por aluno, atividade e ano). Linhas 8 a 10 têm erro de propósito.
CAB_MONITORIA = ['E-MAIL ALUNO', 'ALUNO', 'ATIVIDADE', 'INÍCIO', 'FIM', 'HORAS', 'E-MAIL 1', 'E-MAIL 2', 'OBSERVAÇÃO']


def criar_planilha_monitoria():
    import datetime as dt
    wb = openpyxl.load_workbook(criar_planilha())
    ws = wb.create_sheet('Monitoria')
    ws['A1'] = 'Planilha FICTÍCIA de teste'
    for j, h in enumerate(CAB_MONITORIA, 1):
        ws.cell(row=3, column=j, value=h)
    linhas = [
        (12345, 'Ana Fictícia Souza', 'Monitoria Acadêmica', dt.date(2025, 3, 10), dt.date(2025, 11, 19), 105, 'resp1@exemplo.invalid', 'resp2@exemplo.invalid'),
        (12345, 'Ana Fictícia Souza', 'Monitoria Acadêmica', dt.date(2026, 3, 2), dt.date(2026, 11, 27), 120, 'resp1@exemplo.invalid', ''),
        (23456, 'Bruno Teste Lima', 'Monitoria de Xadrez', dt.date(2025, 4, 1), dt.date(2025, 11, 28), 40.5, '', 'b@exemplo.invalid'),
        (34567, 'Carla <b>Exemplo</b>', 'Monitoria de Xadrez', '05/05/2025', '30/06/2025', '21', '', ''),
        (45678, 'Daniel Modelo', 'Monitoria Acadêmica', dt.date(2025, 11, 10), dt.date(2026, 3, 20), 60, '', ''),  # anos diferentes
        (56789, 'Eduardo Ficção', 'Monitoria Acadêmica', dt.date(2025, 6, 1), dt.date(2025, 5, 1), 10, '', ''),   # FIM antes
        (23456, 'Bruno Teste Lima', 'Monitoria de Xadrez', dt.date(2025, 4, 1), dt.date(2025, 11, 28), 40, '', ''),  # repetida
    ]
    for i, linha in enumerate(linhas):
        for j, v in enumerate(linha, 1):
            c = ws.cell(row=4 + i, column=j, value=v)
            if isinstance(v, dt.date):
                c.number_format = 'dd/mm/yyyy'
    caminho = SAIDA / 'planilha_ficticia_monitoria.xlsx'
    wb.save(caminho)
    return str(caminho)


async def main():
    xlsx = criar_planilha()
    falhas, avisos, info = [], [], {}

    def checar(cond, msg):
        if not cond:
            falhas.append(msg)

    async with async_playwright() as p:
        navegador = await p.chromium.launch()

        async def rota(r):
            u = r.request.url
            if u.startswith(URL_VENDOR):
                await r.fulfill(path=str(RAIZ / 'vendor' / u.rsplit('/', 1)[1]),
                                headers={'Content-Type': 'application/javascript', 'Access-Control-Allow-Origin': '*'})
            elif u.startswith(('http://teste.local/', 'http://localhost/')):
                await r.fulfill(path=str(RAIZ / 'index.html'), headers={'Content-Type': 'text/html'})
            elif 'fonts.g' in u:
                await r.fulfill(body='', headers={'Content-Type': 'text/css', 'Access-Control-Allow-Origin': '*'})
            else:
                await r.abort()

        async def nova_pagina(arquivo=None, url='http://teste.local/index.html', **kw):
            ctx = await navegador.new_context(accept_downloads=True, **kw)
            pg = await ctx.new_page()
            await pg.route('**/*', rota)
            pg.on('pageerror', lambda e: falhas.append(f'Erro de JavaScript: {e}'))
            pg.on('console', lambda m: avisos.append(m.text) if m.type == 'error' else None)
            await pg.goto(url)
            await pg.wait_for_timeout(1200)
            await pg.set_input_files('#GlobalQuickFileInput', arquivo or xlsx)
            await pg.wait_for_timeout(1500)
            return pg

        async def baixar(pg, seletor, nome, menu=False):
            try:
                async with pg.expect_download(timeout=180000) as d:
                    if menu:
                        await pg.click('#btnMoreMenu')
                        await pg.wait_for_timeout(300)
                    await pg.click(seletor)
                arq = await d.value
                destino = SAIDA / f'{nome}_{arq.suggested_filename}'
                await arq.save_as(destino)
                tam = destino.stat().st_size
                info[nome] = f'{arq.suggested_filename} ({tam // 1024} KB)'
                checar(tam > 1000, f'{nome}: arquivo vazio')
                return destino
            except Exception as e:
                falhas.append(f'{nome}: não baixou ({e})')

        pg = await nova_pagina(viewport={'width': 1400, 'height': 900})
        await pg.wait_for_timeout(600)
        checar(not await pg.is_visible('#dataSourceModal'),
               'Planilha correta: a janela de aviso de cabeçalhos abriu sem motivo')
        # Planilha com colunas trocadas: deve carregar, mas avisar.
        await pg.set_input_files('#GlobalQuickFileInput', criar_planilha(trocar_colunas=True))
        await pg.wait_for_timeout(1500)
        aviso = await pg.inner_text('#modalFeedbackMsg') if await pg.is_visible('#modalFeedbackMsg') else ''
        info['aviso_cabecalhos'] = aviso[:160]
        checar('F3 deveria ser' in aviso and 'I3 deveria ser' in aviso,
               'Colunas trocadas: não apareceu o aviso de cabeçalhos')
        pg = await nova_pagina(viewport={'width': 1400, 'height': 900})
        checar(not await pg.evaluate("!!document.querySelector('#studentList b')"),
               'HTML da planilha foi interpretado (falha no escapeHtml)')
        await pg.screenshot(path=str(SAIDA / '1_certificado.png'))
        await baixar(pg, '#btnPrintSingle', 'certificado')
        await pg.click('#tabModeHist')
        await pg.wait_for_timeout(800)
        await pg.screenshot(path=str(SAIDA / '2_historico.png'))
        await baixar(pg, '#btnPrintSingle', 'historico')
        await baixar(pg, '#btnPrintAllFiltered', 'todos', menu=True)

        pg = await nova_pagina(viewport={'width': 1400, 'height': 900})
        await pg.click('#btnMoreMenu')
        await pg.click('#btnOpenControlSheet')
        await pg.wait_for_timeout(600)
        mesas = pg.locator('#csMesas')
        if await mesas.evaluate('e => e.tagName') == 'SELECT':
            await mesas.select_option('3')
        else:
            await mesas.fill('3')
        await pg.wait_for_timeout(500)
        resumo = await pg.inner_text('#csSummary')
        info['folha_resumo'] = resumo.replace('\n', ' | ')
        checar(len(re.findall(r'Mesa \d+', resumo)) == 3, 'Folha de controle: não formou 3 mesas')
        await baixar(pg, '#btnConfirmControlSheet', 'folha_controle')

        pg = await nova_pagina(viewport={'width': 1400, 'height': 900})
        await pg.click('#btnMoreMenu')
        await pg.click('#btnOpenExportPanel')
        await pg.wait_for_timeout(500)
        painel = await baixar(pg, '#btnConfirmExportPanel', 'painel')
        if painel:
            txt = painel.read_text(encoding='utf-8')
            m = re.search(r'window\.CTO_READONLY = (\{.*?\});?\s*</script>', txt, re.S)
            dados = m.group(1) if m else txt
            checar('exemplo.invalid' not in dados, 'Painel contém e-mails')
            checar('"termo"' not in dados and '"st"' not in dados, 'Painel contém termo ou S/T')
            checar('revogado' not in dados and '3C' not in dados, 'Painel contém termo ou S/T')
        guardado = await pg.evaluate(
            "JSON.stringify([Object.entries(localStorage), Object.entries(sessionStorage)])")
        checar('Ana' not in guardado and 'exemplo' not in guardado, 'Dados de aluno gravados no navegador')

        # v11.6: janela de e-mails com escolha de olimpíadas
        pg = await nova_pagina(viewport={'width': 1400, 'height': 900})
        await pg.click('#btnOpenEmailModal')
        await pg.wait_for_timeout(500)
        await pg.click('#emailOlympDetails summary')
        n_olimp = await pg.locator('#emailOlympList input').count()
        checar(n_olimp == 5, f'E-mails: lista deveria ter 5 olimpíadas com premiação (tem {n_olimp})')
        pos = await pg.inner_text('#sendPosLabel')
        checar(pos.endswith('de 8'), f'E-mails: fila inicial deveria ter 8 alunos premiados ({pos})')
        await pg.click('#emailOlympSelNone')
        await pg.wait_for_timeout(200)
        checar((await pg.inner_text('#sendPosLabel')) == '0 de 0', 'E-mails: "Limpar" não esvaziou a fila')
        checar(await pg.is_disabled('#btnLaunchOutlookWeb'), 'E-mails: botão do Outlook ativo com a fila vazia')
        await pg.fill('#emailOlympSearch', 'publicas')
        await pg.wait_for_timeout(200)
        visiveis = await pg.evaluate("[...document.querySelectorAll('#emailOlympList label')].filter(l => l.style.display !== 'none').length")
        checar(visiveis == 1, f'E-mails: pesquisa "publicas" deveria mostrar 1 olimpíada ({visiveis})')
        await pg.click('#emailOlympSelAll')
        await pg.wait_for_timeout(200)
        pos = await pg.inner_text('#sendPosLabel')
        checar(pos.endswith('de 3'), f'E-mails: só OBMEP deveria dar 3 alunos ({pos})')
        corpo = await pg.input_value('#emailBodyField')
        checar('Matemática' in corpo and 'Física' not in corpo, 'E-mails: mensagem cita olimpíada não marcada')
        info['email_obmep'] = f'{pos} | rótulo: {await pg.inner_text("#emailOlympLabel")}'
        # v11.7: o botão do Outlook usa o endereço novo (outlook.cloud.microsoft) com assunto e mensagem
        await pg.evaluate("""() => { window.__abertos = []; window.open = function (u, n) { window.__abertos.push(String(u)); return {}; }; }""")
        await pg.click('#btnLaunchOutlookWeb')
        abertos = await pg.evaluate('window.__abertos.map(String)')
        url_ok = bool(abertos) and abertos[0].startswith('https://outlook.cloud.microsoft/mail/deeplink/compose?to=') \
            and '&subject=' in abertos[0] and '&body=' in abertos[0]
        checar(url_ok, f'E-mails: link do Outlook inesperado ({abertos[:1]})')
        await pg.click('#btnSendMarkNext')
        await pg.wait_for_timeout(200)
        checar((await pg.inner_text('#sendSentCount')) == '1', 'E-mails: contador de enviados não subiu')
        await pg.click('#btnSendPrev')
        await pg.wait_for_timeout(200)
        checar('Enviado em' in await pg.inner_text('#sendStatusBadge'), 'E-mails: aluno enviado não mostra "Enviado em"')
        guardado = await pg.evaluate("JSON.stringify(Object.entries(localStorage))")
        checar('Ana' not in guardado and 'exemplo' not in guardado and 'Matem' not in guardado,
               'E-mails: dados gravados no navegador')
        await pg.screenshot(path=str(SAIDA / '4_emails.png'))

        # v12.3: pacote para o envio em massa (PDF em anexo, pelo Power Automate)
        import zipfile
        pg = await nova_pagina(viewport={'width': 1400, 'height': 900})
        perguntas = []
        async def aceitar(d):
            perguntas.append(d.message)
            await d.accept()
        pg.on('dialog', aceitar)
        await pg.evaluate("""() => {  // casos difíceis: nome de arquivo repetido, e-mail inválido e dois e-mails na mesma célula
            const b = rawRecords.find(r => r.aluno === 'Bruno Teste Lima');
            rawRecords.push({ ...b, aluno: 'Bruno Testé Lima', email: 'x@exemplo.invalid', email1: 'sem-arroba', email2: 'y@exemplo.invalid; z@exemplo.invalid' });
            rawRecords.push({ ...b, aluno: 'Zeca Sem Correio', email: '', email1: 'errado@', email2: '' });
            setDocMode('historico'); applyFilters(); }""")
        await pg.click('#btnOpenEmailModal')
        checar(not await pg.is_visible('#bulkDetails'), 'Envio em massa: deveria ficar escondido para quem não ligou')
        await pg.click('#btnCloseEmailModal') if await pg.query_selector('#btnCloseEmailModal') else await pg.evaluate('closeEmailComposerModal()')
        await pg.evaluate("location.hash = '#envio'")
        await pg.wait_for_timeout(300)
        await pg.click('#btnOpenEmailModal')
        await pg.click('#bulkDetails summary')
        await pg.wait_for_timeout(300)
        checar((await pg.inner_text('#bulkCount')) == '10', 'Pacote: deveria contar 10 alunos na fila')
        checar((await pg.inner_text('#bulkDocLabel')) == 'Histórico Olímpico', 'Pacote: documento errado na janela')
        await pg.screenshot(path=str(SAIDA / '4b_pacote.png'))
        await pg.click('#btnSendMarkNext')  # um aluno já enviado fica fora do pacote
        async with pg.expect_download(timeout=180000) as baixado:
            await pg.click('#btnBulkPackage')
        arq = SAIDA / 'pacote_envio.zip'
        await (await baixado.value).save_as(str(arq))
        with zipfile.ZipFile(arq) as z:
            nomes = z.namelist()
            bruto = z.read('Envio_CTO/lista.json')
            lista = json.loads(bruto)
            itens = lista['itens']
            checar(all(b < 128 for b in bruto), 'Pacote: lista.json com caractere fora do ASCII')
            checar(lista['total'] == len(itens) == 8, f'Pacote: deveria ter 8 e-mails (tem {len(itens)})')
            checar('Envio_CTO/enviados/LEIA-ME.txt' in nomes, 'Pacote: falta a pasta enviados')
            checar(len({i['pdf'].lower() for i in itens}) == 8, 'Pacote: nomes de PDF repetidos')
            checar(all(z.read('Envio_CTO/pdfs/' + i['pdf'])[:5] == b'%PDF-' for i in itens), 'Pacote: PDF ausente ou inválido')
            por = {i['aluno']: i for i in itens}
            checar(por['Bruno Testé Lima']['para'] == 'x@exemplo.invalid;y@exemplo.invalid;z@exemplo.invalid', 'Pacote: destinatários errados')
            checar('&lt;b&gt;' in por['Carla <b>Exemplo</b>']['corpo'], 'Pacote: mensagem sem escapeHtml')
            checar('segue em anexo' in itens[0]['corpo'], 'Pacote: mensagem não cita o anexo')
            conf = z.read('Envio_CTO/conferencia.csv').decode('utf-8-sig')
            checar('Zeca Sem Correio' in conf and 'NÃO VAI' in conf, 'Pacote: conferência não lista quem ficou de fora')
            checar('Zeca Sem Correio' not in por, 'Pacote: aluno sem e-mail entrou na lista')
        guardado = await pg.evaluate("JSON.stringify([Object.entries(localStorage), Object.entries(sessionStorage)])")
        checar('Bruno' not in guardado and 'exemplo' not in guardado, 'Pacote: dados gravados no navegador')
        info['pacote'] = perguntas[-1].replace('\n', ' | ')

        # v12.4: envio com um clique. A pasta do OneDrive é trocada por uma pasta interna do navegador (OPFS).
        pg = await nova_pagina(url='http://localhost/index.html#envio', viewport={'width': 1400, 'height': 950})
        respostas = []
        async def responder(d):
            respostas.append(d.message)
            await (d.accept('ENVIAR') if d.type == 'prompt' else d.accept())
        pg.on('dialog', responder)
        await pg.evaluate("""() => { window.__nome = 'Outra';
            window.showDirectoryPicker = async () => (await navigator.storage.getDirectory()).getDirectoryHandle(window.__nome, { create: true });
            window.__tudo = async () => { const o = {}; const anda = async (d, c) => { for await (const [n, h] of d.entries()) {
                if (h.kind === 'directory') await anda(h, c + n + '/');
                else { const b = new Uint8Array(await (await h.getFile()).arrayBuffer()); let t = ''; for (const x of b) t += String.fromCharCode(x); o[c + n] = btoa(t); } } };
              await anda(await (await navigator.storage.getDirectory()).getDirectoryHandle('Envio_CTO_Automatico'), '/Envio_CTO_Automatico/'); return o; };
            setDocMode('historico'); applyFilters(); }""")
        checar('#envio' not in pg.url, 'Envio automático: o endereço deveria perder o #envio')
        await pg.click('#btnOpenEmailModal')
        await pg.click('#bulkDetails summary')
        await pg.click('#btnBulkConnect')
        await pg.wait_for_timeout(400)
        checar(not await pg.is_visible('#bulkReady'), 'Envio automático: aceitou pasta com outro nome')
        await pg.evaluate("window.__nome = 'Envio_CTO_Automatico'")
        await pg.click('#btnBulkConnect')
        await pg.wait_for_timeout(600)
        checar(await pg.is_visible('#bulkReady'), 'Envio automático: pasta não conectou')
        await pg.click('#btnBulkTest')
        await pg.wait_for_timeout(300)
        checar(len(json.loads(__import__('base64').b64decode((await pg.evaluate('__tudo()'))['/Envio_CTO_Automatico/pedido.json']))) == 1, 'Envio automático: pediu envio sem e-mail preenchido')
        await pg.fill('#bulkMail', 'equipe@exemplo.invalid')
        async def esperar(cond, limite=180):  # a CSP impede o wait_for_function
            for _ in range(limite * 5):
                if await pg.evaluate(cond):
                    return
                await pg.wait_for_timeout(200)
            falhas.append(f'Envio automático: tempo esgotado ({cond})')
        async def pedir(botao, nome):
            await pg.click(botao)
            await esperar("!bulkBusy && document.getElementById('btnBulkSend').disabled")
            (SAIDA / nome).write_text(json.dumps(await pg.evaluate('__tudo()')), encoding='utf-8')
        async def situacao(novo):
            await pg.evaluate("async o => { const p = await bulkRead('pedido.json'); await bulkWrite('pedido.json', bulkJson({ ...p, ...o })); await bulkRefresh(); }", novo)
            return await pg.inner_text('#bulkStatus')
        await pedir('#btnBulkTest', 'auto_teste.json')
        checar(not respostas, 'Envio automático: o teste não deveria pedir confirmação')
        await pg.screenshot(path=str(SAIDA / '4c_automatico.png'))
        checar('3 enviados' in await situacao({'status': 'concluido', 'enviados': 3, 'falhas': [], 'sem_pdf': []}), 'Envio automático: resultado do teste não aparece')
        await pedir('#btnBulkSend', 'auto_envio.json')
        checar('ENVIO REAL' in respostas[-1], 'Envio automático: envio real sem confirmação')
        pedido = await pg.evaluate("bulkRead('pedido.json')")
        checar(pedido['status'] == 'novo' and pedido['total'] == 8, f'Envio automático: pedido errado ({pedido})')
        # o fluxo enviou 6, falhou em 1 e não achou 1: a nova tentativa leva só esses 2
        itens = (await pg.evaluate("p => bulkRead(`lotes/${p}/lista.json`)", pedido['lote']))['itens']
        await pg.evaluate("""async a => { const d = await (await (await bulkDir.getDirectoryHandle('lotes')).getDirectoryHandle(a.l)).getDirectoryHandle('pdfs');
            for (const n of a.n) await d.removeEntry(n); }""", {'l': pedido['lote'], 'n': [i['pdf'] for i in itens[:6]]})
        texto = await situacao({'status': 'concluido', 'enviados': 6, 'falhas': [itens[6]['pdf']], 'sem_pdf': [itens[7]['pdf']]})
        checar('6 enviados, 1 com falha, 1 sem PDF' in texto and await pg.is_visible('#btnBulkResume'), f'Envio automático: situação errada ({texto})')
        await pg.click('#btnBulkResume')
        await esperar("!bulkBusy && document.getElementById('btnBulkSend').disabled")
        pedido = await pg.evaluate("bulkRead('pedido.json')")
        checar(pedido['total'] == 2 and pedido['rodada'] == 2, f'Envio automático: nova tentativa errada ({pedido})')
        # cancelar no meio não deixa pedido nem arquivos
        await situacao({'status': 'concluido', 'enviados': 2, 'falhas': [], 'sem_pdf': []})
        antes = len(await pg.evaluate('__tudo()'))
        await pg.click('#btnBulkSend')
        await pg.wait_for_selector('#btnCancelZip', state='visible')
        await pg.click('#btnCancelZip')
        await esperar('!bulkBusy')
        checar(len(await pg.evaluate('__tudo()')) == antes, 'Envio automático: cancelar deixou arquivos')
        checar((await pg.evaluate("bulkRead('pedido.json')"))['status'] == 'concluido', 'Envio automático: cancelar mudou o pedido')
        guardado = await pg.evaluate("JSON.stringify(Object.entries(localStorage))")
        checar('Bruno' not in guardado and 'Ana' not in guardado, 'Envio automático: dados de aluno no navegador')
        await pg.click('#btnBulkHide')
        await pg.wait_for_timeout(300)
        checar(not await pg.is_visible('#bulkDetails'), 'Envio automático: não escondeu')
        info['envio_automatico'] = texto

        # v11.8: filtro de olimpíadas do painel lateral com várias escolhas
        pg = await nova_pagina(viewport={'width': 1400, 'height': 900})
        total_inicial = await pg.inner_text('#studentCounterBadge')
        await pg.click('#filterOlympBtn')
        await pg.wait_for_timeout(200)
        checar(await pg.is_visible('#filterOlympPanel'), 'Filtro de olimpíadas: a lista não abriu')
        await pg.fill('#filterOlympSearch', 'publicas')
        await pg.wait_for_timeout(150)
        await pg.click('#filterOlympAll')
        await pg.fill('#filterOlympSearch', 'obf')
        await pg.wait_for_timeout(150)
        await pg.click('#filterOlympAll')
        await pg.wait_for_timeout(300)
        qualquer = await pg.inner_text('#studentCounterBadge')
        checar(qualquer.startswith('5 '), f'Filtro "qualquer uma" (OBMEP, OBF) deveria dar 5 alunos ({qualquer})')
        await pg.check('input[name="filterOlympMode"][value="all"]')
        await pg.wait_for_timeout(300)
        todas = await pg.inner_text('#studentCounterBadge')
        checar(todas.startswith('1 '), f'Filtro "todas" (OBMEP + OBF) deveria dar 1 aluno ({todas})')
        rotulo = await pg.inner_text('#filterOlympLabel')
        checar(rotulo == 'OBF + OBMEP', f'Filtro: rótulo inesperado ({rotulo})')
        info['filtro_olimpiadas'] = f'início {total_inicial} | qualquer uma: {qualquer} | todas: {todas} | rótulo: {rotulo}'
        await pg.click('#filterOlympClose')
        await pg.screenshot(path=str(SAIDA / '5_filtro_olimpiadas.png'))
        await pg.click('#btnMoreMenu')
        await pg.click('#btnOpenControlSheet')
        await pg.wait_for_timeout(400)
        marcadas = await pg.evaluate("document.querySelectorAll('#csOlympiadList input:checked').length")
        checar(marcadas == 2, f'Folha de controle deveria abrir com as 2 olimpíadas do painel ({marcadas})')

        # v11.9: ordem por premiações, medalhas que contam, título, frase, uma assinatura, texto do histórico e "Prata Nacional"
        pg = await nova_pagina(criar_planilha(extras=LINHAS_OIMSF), viewport={'width': 1400, 'height': 900})
        await pg.select_option('#filterYear', '2026')
        await pg.select_option('#sortMode', 'medals')
        await pg.wait_for_timeout(300)
        nomes = await pg.evaluate("[...document.querySelectorAll('#studentListContainer .stu-name')].map(e => e.textContent.trim())")
        checar(len(nomes) >= 3 and nomes[0].startswith('1ºAna') and nomes[1].startswith('2ºIgor') and nomes[2].startswith('3ºBruno'),
               f'Ordem por premiações inesperada ({nomes[:3]})')
        await pg.fill('#topNInput', '3')
        await pg.wait_for_timeout(300)
        checar((await pg.inner_text('#studentCounterBadge')).startswith('3 '), 'Só os 3 primeiros: contagem errada')
        for t in ('bronze', 'mencao'):
            await pg.uncheck(f'.medal-count-chk[value="{t}"]')
        await pg.fill('#topNInput', '')
        await pg.wait_for_timeout(300)
        so_op = await pg.inner_text('#studentCounterBadge')
        checar(so_op.startswith('5 '), f'Só Ouro e Prata: deveria mostrar 5 alunos ({so_op})')
        await pg.fill('#topNInput', '4')
        await pg.wait_for_timeout(300)
        empate = await pg.inner_text('#sortInfo')
        checar((await pg.inner_text('#studentCounterBadge')).startswith('5 ') and 'Empate na 4' in empate,
               f'Empate na 4ª posição não apareceu ({empate})')
        info['ordem_premiacoes'] = f'{nomes[:4]} | só ouro/prata: {so_op} | {empate.splitlines()[-1]}'
        await pg.screenshot(path=str(SAIDA / '6_ordem_premiacoes.png'))
        for t in ('bronze', 'mencao'):
            await pg.check(f'.medal-count-chk[value="{t}"]')
        await pg.fill('#topNInput', '')
        await pg.wait_for_timeout(300)
        await pg.click('[data-view-target="config"]')
        await pg.fill('#cfgCertTitle', 'Certificado de Destaque Olímpico – 2026')
        await pg.fill('#cfgCertPreName', 'O Centro de Treinamento Olímpico certifica que')
        await pg.check('#cfgUseCustomText')
        await pg.fill('#cfgCustomText', 'recebe este certificado em reconhecimento à sua dedicação, ao seu empenho e à excelência '
                      'demonstrada em sua trajetória nas Olimpíadas do Conhecimento ao longo do ano de {ANO}.\n'
                      'Como reconhecimento de seu desempenho, destacamos as seguintes conquistas:')
        await pg.check('#cfgSingleSig')
        checar(not await pg.is_visible('#sig2Card'), 'Uma assinatura: o quadro da 2ª assinatura continua visível')
        await pg.fill('#cfgSig1Name', 'Professora Fictícia de Teste')
        await pg.fill('#cfgSig1Role', 'Professora Orientadora das Olimpíadas do Conhecimento')
        data_padrao = await pg.input_value('#cfgLocationDate')
        checar(re.match(r'^Brasília - DF, [a-zç]+ de \d{4}$', data_padrao) is not None,
               f'v11.14: a data automática não deveria ter o dia ({data_padrao})')
        info['data_padrao'] = data_padrao
        await pg.fill('#cfgLocationDate', 'Brasília, dezembro de 2026')
        await pg.fill('#cfgHistIntro', 'Este documento apresenta o histórico de participação do(a) estudante nas Olimpíadas do '
                      'Conhecimento realizadas ao longo do ano de {ANO}, registrando as competições das quais participou e as respectivas premiações obtidas.')
        # v11.12/v11.13: tamanho da rubrica (1ª assinatura) (imagem fictícia de 1 pixel, só para o teste)
        import base64
        rub = SAIDA / 'rubrica_ficticia.png'
        rub.write_bytes(base64.b64decode('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=='))
        await pg.set_input_files('#InputUploadSig1', str(rub))
        await pg.evaluate("() => { const e = document.getElementById('cfgSig1Scale'); e.value = 150; e.dispatchEvent(new Event('input')); }")
        await pg.wait_for_timeout(500)
        alt = await pg.evaluate("[...document.querySelectorAll('#previewScaleContainer img')].map(i => i.style.height).filter(h => h)")
        checar('60px' in alt and (await pg.inner_text('#cfgSig1ScaleLabel')) == '150%',
               f'Tamanho da rubrica: 150% deveria dar 60 px ({alt})')
        info['tamanho_rubrica'] = f'150% → {sorted(set(alt))}'
        doc = await pg.inner_text('#previewScaleContainer')
        checar('Destaque Olímpico' in doc.title() or 'DESTAQUE OLÍMPICO' in doc.upper(), 'Título do certificado não mudou')
        checar('certifica que' in doc and 'PRATA NACIONAL' in doc.upper() and 'PRATA REGIONAL' in doc.upper(),
               'Certificado: frase acima do nome ou "Prata Nacional/Regional" não apareceram')
        checar('Direção Pedagógica'.upper() not in doc.upper(), 'Uma assinatura: a 2ª assinatura continua no documento')
        await pg.screenshot(path=str(SAIDA / '7_certificado_destaque.png'))
        await baixar(pg, '#btnPrintSingle', 'certificado_destaque')
        await pg.click('[data-view-target="alunos"]')
        await pg.click('#tabModeHist')
        await pg.wait_for_timeout(800)
        doc = await pg.inner_text('#previewScaleContainer')
        checar('Este documento apresenta' in doc and 'ano de 2026' in doc, 'Histórico: texto de apresentação não apareceu')
        await pg.screenshot(path=str(SAIDA / '8_historico_texto.png'))
        await baixar(pg, '#btnPrintSingle', 'historico_texto')
        await pg.click('#btnMoreMenu')
        await pg.click('#btnOpenControlSheet')
        await pg.wait_for_timeout(400)
        await baixar(pg, '#btnConfirmControlSheet', 'folha_oimsf')
        guardado = await pg.evaluate("JSON.stringify([Object.entries(localStorage), Object.entries(sessionStorage)])")
        checar('Ana' not in guardado and 'Igor' not in guardado, 'v11.9: dados de aluno gravados no navegador')
        checar('Destaque' in guardado, 'v11.9: o título do certificado não ficou salvo nos ajustes')
        checar('data:image' not in guardado, 'v11.12: a rubrica foi gravada no navegador')

        # v12.1: predefinições salvas (salvar, trocar, aplicar, exportar, excluir, importar)
        await pg.click('[data-view-target="config"]')
        await pg.fill('#presetName', 'Teste Destaque')
        await pg.click('#btnPresetSave')
        await pg.wait_for_timeout(300)
        await pg.fill('#cfgCertTitle', 'Outro título qualquer')
        await pg.select_option('#presetSelect', 'Teste Destaque')
        await pg.click('#btnPresetApply')
        await pg.wait_for_timeout(500)
        tit = await pg.input_value('#cfgCertTitle')
        checar(tit.startswith('Certificado de Destaque'), f'v12.1: aplicar a predefinição não voltou o título ({tit})')
        checar(await pg.is_checked('#cfgUseCustomText') and 'reconhecimento' in await pg.input_value('#cfgCustomText'),
               'v12.1: a predefinição não guardou o texto manual do certificado')
        async with pg.expect_download() as dl:
            await pg.click('#btnPresetExport')
        arq = SAIDA / 'predefinicoes_teste.json'
        await (await dl.value).save_as(str(arq))
        conteudo = arq.read_text(encoding='utf-8')
        checar('Teste Destaque' in conteudo and 'data:image' not in conteudo and 'Ana' not in conteudo,
               'v12.1: arquivo exportado com conteúdo inesperado (rubrica ou aluno)')
        pg.once('dialog', lambda d: asyncio.ensure_future(d.accept()))
        await pg.click('#btnPresetDelete')
        await pg.wait_for_timeout(300)
        n_opc = await pg.evaluate("document.getElementById('presetSelect').options.length")
        checar(n_opc == 1, f'v12.1: excluir não removeu a predefinição ({n_opc} opções)')
        await pg.set_input_files('#presetImportInput', str(arq))
        await pg.wait_for_timeout(500)
        n_opc = await pg.evaluate("document.getElementById('presetSelect').options.length")
        checar(n_opc == 2, f'v12.1: importar não trouxe a predefinição de volta ({n_opc} opções)')
        await pg.select_option('#presetSelect', '__padrao__')
        await pg.click('#btnPresetApply')
        await pg.wait_for_timeout(400)
        checar((await pg.input_value('#cfgCertTitle')) == 'Certificado de Mérito Olímpico', 'v12.1: "Padrão do Gerador" não restaurou o título')
        guardado = await pg.evaluate("JSON.stringify([Object.entries(localStorage), Object.entries(sessionStorage)])")
        checar('Ana' not in guardado and 'data:image' not in guardado, 'v12.1: dados de aluno ou rubrica gravados com as predefinições')
        info['predefinicoes'] = 'salvar, aplicar, exportar, excluir, importar e padrão OK'
        await pg.select_option('#presetSelect', 'Teste Destaque')
        await pg.click('#btnPresetApply')
        await pg.wait_for_timeout(400)
        await pg.click('[data-view-target="alunos"]')


        # v12: certificado de monitoria (aba Monitoria)
        pg = await nova_pagina(criar_planilha_monitoria(), viewport={'width': 1400, 'height': 900})
        badge = await pg.text_content('#syncText')
        checar('4 de monitoria' in badge, f'Monitoria: o indicador da planilha não mostra as linhas de monitoria ({badge})')
        await pg.click('#tabModeMon')
        await pg.wait_for_timeout(600)
        cont = await pg.inner_text('#studentCounterBadge')
        checar(cont.startswith('4 '), f'Monitoria: deveriam aparecer 4 certificados ({cont})')
        problemas = await pg.inner_text('#monIssuesBox')
        checar('3 linhas' in problemas and 'Linha 8' in problemas and 'anos diferentes' in problemas
               and 'FIM antes' in problemas and 'repete a linha 6' in problemas,
               f'Monitoria: aviso das linhas com problema incompleto ({problemas[:200]})')
        checar(not await pg.is_visible('#filterOlympBtn') and not await pg.is_visible('#sortMode') and await pg.is_visible('#filterAtividade'),
               'Monitoria: filtros de olimpíada/ranking visíveis ou filtro de atividade escondido')
        checar(not await pg.evaluate("!!document.querySelector('#studentListContainer b')"),
               'Monitoria: HTML da planilha foi interpretado (falha no escapeHtml)')
        doc = (await pg.inner_text('#previewScaleContainer')).replace('\xa0', ' ')
        checar('CERTIFICADO DE MONITORIA' in doc.upper() and 'de 10 de março a 19 de novembro de 2025' in doc
               and '105 (cento e cinco) horas' in doc and 'monitoria acadêmica' in doc and 'Presbiteriano Mackenzie Brasília certifica que' in doc,
               f'Monitoria: texto do certificado inesperado ({doc[:300]})')
        await pg.screenshot(path=str(SAIDA / '9_monitoria.png'))
        await baixar(pg, '#btnPrintSingle', 'monitoria_certificado')
        checar('Certificado_Monitoria_Ana_Ficticia_Souza_Academica_2025' in info.get('monitoria_certificado', ''),
               f'Monitoria: nome do PDF inesperado ({info.get("monitoria_certificado")})')
        cargas = await pg.evaluate("[monCargaText(1), monCargaText(221), monCargaText(40.5), monCargaText(1000), monPeriodText({y:2025,m:3,d:1},{y:2025,m:3,d:28}).replace(/\u00a0/g, ' ')]")
        checar(cargas == ['1 (uma) hora', '221 (duzentas e vinte e uma) horas', '40,5 (quarenta horas e trinta minutos)',
                          '1000 (mil) horas', 'de 1º a 28 de março de 2025'], f'Monitoria: extenso/período inesperado ({cargas})')
        info['monitoria_extenso'] = ' | '.join(cargas)
        await pg.select_option('#filterYear', '2025')
        await pg.select_option('#filterAtividade', 'Monitoria de Xadrez')
        await pg.wait_for_timeout(400)
        cont = await pg.inner_text('#studentCounterBadge')
        checar(cont.startswith('2 '), f'Monitoria: 2025 + Xadrez deveria dar 2 certificados ({cont})')
        doc = await pg.inner_text('#previewScaleContainer')
        checar('40,5 (quarenta horas e trinta minutos)' in doc and 'monitoria de xadrez' in doc,
               'Monitoria: horas com fração ou atividade de xadrez fora do texto')
        await pg.screenshot(path=str(SAIDA / '10_monitoria_xadrez.png'))
        await pg.select_option('#filterAtividade', 'Todas')
        await pg.wait_for_timeout(300)
        await baixar(pg, '#btnExportZip', 'monitoria_zip', menu=True)
        # e-mails da monitoria
        await pg.click('#btnOpenEmailModal')
        await pg.wait_for_timeout(500)
        checar(not await pg.is_visible('#emailOlympDetails'), 'Monitoria: escolha de olimpíadas apareceu na janela de e-mails')
        pos = await pg.inner_text('#sendPosLabel')
        checar(pos.endswith('de 3'), f'Monitoria: fila de e-mails de 2025 deveria ter 3 certificados ({pos})')
        para = await pg.input_value('#emailToField')
        assunto = await pg.input_value('#emailSubjectField')
        corpo = await pg.input_value('#emailBodyField')
        checar('12345@mackenzista.com.br' in para.replace('000', '') or '00012345@mackenzista.com.br' in para, f'Monitoria: e-mail do aluno ausente ({para})')
        checar('resp1@exemplo.invalid' in para and 'resp2@exemplo.invalid' in para, f'Monitoria: responsáveis ausentes ({para})')
        checar(assunto.startswith('Certificado de Monitoria — Ana'), f'Monitoria: assunto inesperado ({assunto})')
        checar('105 (cento e cinco) horas' in corpo and '10 de março a 19 de novembro de 2025' in corpo and 'monitoria acadêmica' in corpo,
               'Monitoria: mensagem do e-mail sem período, horas ou atividade')
        info['monitoria_email'] = f'{pos} | {assunto}'
        await pg.click('#btnSendMarkNext')
        await pg.wait_for_timeout(200)
        checar((await pg.inner_text('#sendSentCount')) == '1', 'Monitoria: contador de enviados não subiu')
        await pg.screenshot(path=str(SAIDA / '11_monitoria_email.png'))
        await pg.click('#btnCloseEmailModal')
        # a marcação da monitoria não pode marcar a Ana nas premiações
        await pg.click('#tabModeCert')
        await pg.wait_for_timeout(500)
        cont = await pg.inner_text('#studentCounterBadge')
        checar(cont.startswith('9 ') or 'aluno' in cont, f'Voltar ao Certificado: lista inesperada ({cont})')
        checar(await pg.is_visible('#filterOlympBtn') and not await pg.is_visible('#monIssuesBox'),
               'Voltar ao Certificado: filtros não voltaram ao normal')
        enviados = await pg.evaluate("groupedStudents.filter(isStudentSent).map(s => s.aluno)")
        checar(not enviados, f'Monitoria: marcação de envio vazou para as premiações ({enviados})')
        guardado = await pg.evaluate("JSON.stringify([Object.entries(localStorage), Object.entries(sessionStorage)])")
        checar('Ana' not in guardado and 'Bruno' not in guardado and 'exemplo' not in guardado and 'Xadrez' not in guardado,
               'Monitoria: dados de aluno gravados no navegador')
        checar('Certificado de Monitoria' not in guardado or 'monTitle' in guardado, 'Monitoria: armazenamento inesperado')
        # Painel de Consulta não leva a monitoria e não mostra o botão
        await pg.click('#btnMoreMenu')
        await pg.click('#btnOpenExportPanel')
        await pg.wait_for_timeout(400)
        painel = await baixar(pg, '#btnConfirmExportPanel', 'painel_monitoria')
        if painel:
            txt = painel.read_text(encoding='utf-8')
            m = re.search(r'window\.CTO_READONLY = (\{.*?\});?\s*</script>', txt, re.S)
            checar(m and 'Xadrez' not in m.group(1) and 'Monitoria' not in m.group(1), 'Painel: levou dados da monitoria')

        cel = await nova_pagina(viewport={'width': 390, 'height': 844}, is_mobile=True, has_touch=True)
        checar(not await cel.evaluate('document.documentElement.scrollWidth > window.innerWidth'),
               'Celular: rolagem lateral')
        await cel.screenshot(path=str(SAIDA / '3_celular.png'))
        await navegador.close()

    for k, v in info.items():
        print(f'- {k}: {v}')
    erros_console = [a for a in avisos if 'favicon' not in a]
    if erros_console:
        falhas.append('Erros no console: ' + json.dumps(erros_console, ensure_ascii=False))
    print()
    if falhas:
        print('FALHAS:')
        for f in falhas:
            print(' -', f)
        sys.exit(1)
    print(f'TUDO CERTO. Arquivos gerados em {SAIDA} (confira o visual dos PDFs e das imagens).')


if __name__ == '__main__':
    asyncio.run(main())
