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
ordem por premiações (v11.9), título/assinatura única/texto do histórico (v11.9), celular sem rolagem lateral, proteção contra HTML vindo da planilha e console sem erros.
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
            elif u.startswith('http://teste.local/'):
                await r.fulfill(path=str(RAIZ / 'index.html'), headers={'Content-Type': 'text/html'})
            elif 'fonts.g' in u:
                await r.fulfill(body='', headers={'Content-Type': 'text/css', 'Access-Control-Allow-Origin': '*'})
            else:
                await r.abort()

        async def nova_pagina(arquivo=None, **kw):
            ctx = await navegador.new_context(accept_downloads=True, **kw)
            pg = await ctx.new_page()
            await pg.route('**/*', rota)
            pg.on('pageerror', lambda e: falhas.append(f'Erro de JavaScript: {e}'))
            pg.on('console', lambda m: avisos.append(m.text) if m.type == 'error' else None)
            await pg.goto('http://teste.local/index.html')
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
