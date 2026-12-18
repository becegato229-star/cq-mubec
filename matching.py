"""
Casamento de itens do ERP com a base técnica (aba Composição).

Ordem:
  1. 'Alternativo do Item' cadastrado na base
  2. 'Item' cadastrado na base (quando o alternativo não está)
  3. Família: mesma bitola + mesma linha (normal/leve) + mesma rosca (NC/WW/métrica),
     só para hastes roscadas (SUPORTE RT/RP, SUPORTE DOBRADO, BARRA).
     O comprimento do corte, o acabamento (GE/GF/NAT...) e o tipo RT/RP não mudam
     Ø/FPP/carga. Só usa a família quando um valor domina (>= 85% dos cadastros).

Itens fora disso (porca, arruela, abraçadeira, chumbador...) ficam sem spec.
"""
import re
from collections import Counter, defaultdict

DOMINANCIA_MIN = 0.85

_RE_FAMILIA = re.compile(
    r'^(SUPORTE\b.*?|BARRA\b.*?)\s+'
    r'(GE|GF|NAT|BICRO|GEOMET|CAD|INOX(?:\s+304L?|\s+316L?)?|ZB|ZA)\s+'
    r'(M\d+|\d+\s+\d+/\d+|\d+/\d+|\d+)\b'
)


def chave_familia(descricao):
    """('5/8', '', 'NC') para 'SUPORTE RT GE 5/8 X 165'. None se não for haste roscada."""
    d = ' '.join(str(descricao or '').upper().split())
    m = _RE_FAMILIA.match(d)
    if not m:
        return None
    bitola = m.group(3)
    leve = 'LEVE' if ('LINHA LEVE' in d or re.search(r'\bBX\b', d)) else ''
    if bitola.startswith('M'):
        rosca = 'MET'
    elif re.search(r'\bWW\b', d):
        rosca = 'WW'
    else:
        rosca = 'NC'  # NC e UNC são a mesma coisa
    return (bitola, leve, rosca)


def _vazio(v):
    return v is None or str(v).strip() in ('', 'nan', 'None')


def montar_familias(produtos):
    """chave -> {'composicao','fpp','kgf','n','total'} com o valor dominante."""
    cont = defaultdict(Counter)
    for p in produtos.values():
        k = chave_familia(p.get('desc', ''))
        if not k or _vazio(p.get('composicao')):
            continue
        # NaN != NaN: normaliza vazio para None, senão cadastros iguais viram "diferentes"
        spec = tuple(None if _vazio(v) else v for v in (p.get('composicao'), p.get('fpp'), p.get('kgf')))
        cont[k][spec] += 1
    familias = {}
    for k, c in cont.items():
        (spec, n), total = c.most_common(1)[0], sum(c.values())
        if n / total >= DOMINANCIA_MIN:
            familias[k] = {'composicao': spec[0], 'fpp': spec[1], 'kgf': spec[2],
                           'n': n, 'total': total}
    return familias


_familias_cache = {'id': None, 'fam': None}


def get_familias(produtos):
    if _familias_cache['id'] != id(produtos):
        _familias_cache['fam'] = montar_familias(produtos)
        _familias_cache['id'] = id(produtos)
    return _familias_cache['fam']


_DIM = re.compile(r'\b\d+\s\d+/\d+\b|\b\d+/\d+\b|\bM\d+\b|\b\d+(?:[.,]\d+)?\b')


def _norm(s):
    return ' '.join(str(s or '').upper().split())


def _tipo(desc):
    """Tipo do produto = 1ª palavra da descrição, ignorando 'KIT'
    (KIT ABRACADEIRA COMPLETO U ... é a mesma abraçadeira U)."""
    palavras = [w for w in _norm(desc).split() if w != 'KIT']
    return palavras[0] if palavras else ''


def mesmo_produto(desc_erp, desc_base):
    """Para itens que não são suporte/barra: a base só vale se descrever o mesmo
    tipo de produto (arruela = arruela) com as mesmas medidas (1/2, 2 X 3/8...)."""
    return (_tipo(desc_erp) == _tipo(desc_base)
            and _DIM.findall(_norm(desc_erp)) == _DIM.findall(_norm(desc_base)))


def resolver_item(item, alternativo, descricao, produtos, cods_validos):
    """Devolve dict {codigo, composicao, fpp, kgf, desc_base, origem} ou None.
    origem: 'alternativo' | 'item' | 'familia'."""
    k_erp = chave_familia(descricao)
    for cod, origem in ((alternativo, 'alternativo'), (item, 'item')):
        if cod and cod in cods_validos:
            p = produtos.get(cod, {})
            # Proteção contra falso-positivo: o código bate, mas a base descreve
            # outro produto (ex.: alternativo ou código da base apontando para outro item).
            desc_base = _norm(p.get('desc', ''))
            k_base = chave_familia(desc_base)
            if k_erp:
                eh_haste_base = bool(re.match(r'^(SUPORTE|BARRA)\b', desc_base))
                # base de outro tipo de produto (olhal, kit, porca...) ou haste diferente
                if not eh_haste_base or (k_base and k_base != k_erp):
                    continue
            elif not mesmo_produto(descricao, desc_base):
                # arruela, parafuso, porca, abraçadeira... apontando para outro produto
                continue
            return {'codigo': cod, 'composicao': p.get('composicao', ''),
                    'fpp': p.get('fpp', ''), 'kgf': p.get('kgf', ''),
                    'desc_base': p.get('desc', ''), 'origem': origem}
    k = k_erp
    if k:
        f = get_familias(produtos).get(k)
        if f:
            return {'codigo': item or alternativo, 'composicao': f['composicao'],
                    'fpp': f['fpp'], 'kgf': f['kgf'],
                    'desc_base': f'família {k[0]} {k[1]} {k[2]}'.replace('  ', ' '),
                    'origem': 'familia'}
    return None
