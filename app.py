def valor_decimal(s):
    s = str(s).strip().removeprefix('R$').strip()
    if not re.fullmatch(r'(?:\d{1,3}(?:\.\d{3})+|\d+),\d{2}|\d+(?:\.\d{1,2})?', s):
        raise ValueError('Informe um valor como 1.959,22.')
    v = Decimal(s.replace('.', '').replace(',', '.') if ',' in s else s)
    if v <= 0:
        raise ValueError('O valor deve ser positivo.')
    return v


def rateio(v):
    cents = int(v * 100)
    total = sum(USUARIOS)
    parts = [q*cents//total for q in USUARIOS]
    order = sorted(range(len(parts)), key=lambda i: -(USUARIOS[i]*cents % total))
    for i in order[:cents-sum(parts)]:
        parts[i] += 1
    return [Decimal(c)/100 for c in parts]


def gerar_pdf(n, nf, boletos):
    with fitz.open() as out:
        for data in [nf, *boletos]:
            with fitz.open(stream=data, filetype='pdf') as src:
                if not src.is_pdf or src.needs_pass or not len(src):
                    raise ValueError('PDF inválido ou protegido.')
                out.insert_pdf(src)
        page = out.new_page(width=595.32, height=841.92)
        page.insert_image(page.rect, filename=str(ROOT/'modelo.png'))
        def campo(x, y, s, direita=False):
            size = 8
            if direita:
                x -= fitz.get_text_length(s, fontsize=size)
            page.insert_text((x, y), s, fontsize=size)
        campo(143, 165, n['numero'])
        campo(143, 180, n['emissao'])
        campo(501, 180, moeda(n['valor']), True)
        for i, v in enumerate(rateio(n['valor'])):
            campo(498, 237+i*14.27, moeda(v) if v else '-', True)
        campo(498, 451.2, moeda(n['valor']), True)
        campo(72, 580, datetime.now().strftime('%d/%m/%Y'))
        return out.tobytes(deflate=True)


def texto(data):
    with fitz.open(stream=data, filetype='pdf') as doc:
        if not doc.is_pdf or doc.needs_pass:
            raise ValueError('Documento inválido ou protegido.')
        return '\n'.join(page.get_text(sort=True) for page in doc)


def sugestoes(body, nf):
    return dados_nf(leitura(nf), body)


@st.cache_data(show_spinner=False, persist=False, ttl=900)
def sugestoes_sessao(sessao, pdf, boleto=False, corpo=''):
    def extrair(texto_pdf):
        return dados_boleto(texto_pdf) if boleto else dados_nf(texto_pdf, corpo)
    campos = extrair(leitura(pdf))
    if all(campos) or not shutil.which('tesseract'):
        return campos
    segunda_leitura = extrair(leitura(pdf, forcar_ocr=True))
    return tuple(original or alternativo for original, alternativo in zip(campos, segunda_leitura))


def quadro(notas):
    rows = ''.join('<tr>'+''.join('<td>'+escape(str(n[k]))+'</td>' for k in ('numero','emissao','vencimento','total','obs'))+'</tr>' for n in notas)
    return '<p>Prezados, seguem as notas fiscais TOTVS com os boletos e rateios.</p><table border="1"><tr><th>NF</th><th>Emissão</th><th>Vencimento(s)</th><th>Valor da NF</th><th>Observações</th></tr>'+rows+'</table>'


def eml(notas):
    m = EmailMessage()
    m['Subject'] = ASSUNTO
    m.set_content('Seguem as notas fiscais TOTVS, com boletos e rateios.')
    m.add_alternative(quadro(notas), subtype='html')
    for n in notas:
        p = LOTE/n['numero']/n.get('versao', '')/'documento.pdf'
        m.add_attachment(p.read_bytes(), maintype='application', subtype='pdf', filename=f"NF_{n['numero']}.pdf")
    return m.as_bytes()


def mensagem_valida(remetente, assunto):
    return parseaddr(remetente)[1].lower() == REMETENTE and bool(re.search(r'nota fiscal|faturamento', assunto, re.I))


def atomico(path, data):
    tmp = path.with_name('.' + uuid4().hex)
    try:
        tmp.write_bytes(data)
        tmp.replace(path)
    finally:
        tmp.unlink(missing_ok=True)


def tipo(s):
    if re.search(r'\bpix\b|\brps\b|guia de atendimento', s, re.I):
        return ''
    if re.search(r'boleto|parcela\s*\d+|recibo do (?:pagador|sacado)|ficha de compensa', s, re.I):
        return 'boleto'
    if re.search(r'danfse|danfs-e|danfe|nota fiscal|\bnfs?-?e?\b', s.replace('_',' '), re.I):
        return 'nf'
    return ''


def links(html):
    soup = BeautifulSoup(html, 'html.parser')
    result = []
    for a in soup.select('a[href]'):
        label = a.get_text(' ', strip=True)
        classe = tipo(label)
        if not classe and re.fullmatch(r'(?:clique\s+)?aqui', label, re.I):
            # O texto logo após cada âncora distingue NF, RPS e guia.
            trecho = ''
            for sibling in a.next_siblings:
                if getattr(sibling,'name',None) in ('a','br','p','div'):
                    break
                trecho += ' '+(sibling.get_text(' ',strip=True) if hasattr(sibling,'get_text') else str(sibling))
                if len(trecho)>180: break
            classe = tipo(trecho[:180])
        item = (classe, a['href'].strip())
        if classe and item not in result: result.append(item)
    return result


def baixar(url, nivel=0):
    hosts = (ROOT/'dominios.txt').read_text(encoding='utf8').lower().splitlines()
    for _ in range(5):
        u = urlsplit(url)
        if u.scheme!='https' or not u.hostname or u.username or u.password or u.port not in (443,None) or not any(u.hostname==h or u.hostname.endswith('.'+h) for h in hosts if h.strip()):
            raise ValueError('Confira o domínio do documento ('+str(u.hostname)+') e, se autorizado, inclua-o em dominios.txt.')
        with requests.get(url, allow_redirects=False, timeout=(8,25), stream=True) as r:
            if r.is_redirect:
                url=urljoin(url,r.headers['Location'])
                continue
            r.raise_for_status()
            buf=bytearray()
            for b in r.iter_content(65536):
                buf.extend(b)
                if len(buf)>35_000_000: raise ValueError('Documento excede 35 MB.')
            if bytes(buf[:1024]).find(b'%PDF-')>=0:
                texto(bytes(buf))
                return bytes(buf)
            if nivel==0:
                soup=BeautifulSoup(bytes(buf),'html.parser')
                candidatos=[a['href'] for a in soup.select('a[href]') if re.search(r'pdf|baixar|download|imprimir',a.get_text(' ',strip=True)+' '+a['href'],re.I)]
                if len(set(candidatos))==1:
                    return baixar(urljoin(url,candidatos[0]),1)
            raise ValueError('Página sem PDF direto. Abra o link no Outlook e carregue o PDF na conferência.')
    raise ValueError('Excesso de redirecionamentos.')


def importar_dados(uid, remetente, assunto, html, anexos):
    if not mensagem_valida(remetente, assunto): raise ValueError('O remetente ou assunto não corresponde a um faturamento da TOTVS.')
    pasta=FILA/sha256(uid.encode()).hexdigest()
    pasta.mkdir(parents=True,exist_ok=True)
    if (pasta/'pronto.json').exists(): return pasta
    body=BeautifulSoup(html,'html.parser').get_text(' ',strip=True)
    erros=[]
    grupos={'nf':[], 'boleto':[], 'outro':[]}
