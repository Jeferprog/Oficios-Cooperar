#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Gera a versão unificada de instalação manual em dist/ a partir de src/:
  - dist/Codigo.gs  : todos os .gs concatenados (CFG primeiro)
  - dist/Index.html : Index com os includes de ui/ embutidos

Uso:  python3 tools/build_dist.py   (na raiz do repositório)
"""
import io
import os
import re
import sys

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

# Ordem de concatenação: Config define CFG; LogoPadrao define a constante do logo.
ORDEM_GS = ['Config.gs', 'LogoPadrao.gs', 'Usuarios.gs', 'Codigo.gs', 'Setup.gs',
            'Oficios.gs', 'Documento.gs', 'Assinaturas.gs', 'Email.gs', 'Atas.gs', 'Ouvidoria.gs']

CABECALHO_GS = """/**
 * ============================================================================
 *  Portal de Ofícios — CÓDIGO DO SERVIDOR (arquivo único)
 * ============================================================================
 *  Este arquivo é a CONCATENAÇÃO de todos os arquivos .gs de /src, gerado por
 *  tools/build_dist.py para facilitar a instalação MANUAL: basta colar TODO
 *  este conteúdo em um único arquivo de Script (ex.: "Codigo.gs") no editor
 *  do Apps Script.
 *
 *  Assim, a constante CFG e todas as funções ficam no mesmo projeto e o erro
 *  "CFG is not defined" não ocorre.
 *
 *  (Quem usa clasp deve usar os arquivos modulares em /src, não este bundle.)
 * ============================================================================
 */
"""

AVISO_HTML = ("<!--\n  Portal de Ofícios — INTERFACE (arquivo único).\n"
              "  Gerado por tools/build_dist.py a partir de /src/ui/*. Para instalação\n"
              "  MANUAL, crie no editor do Apps Script UM arquivo HTML chamado exatamente\n"
              "  ui/Index  e cole todo este conteúdo.\n"
              "  (Quem usa clasp deve usar os arquivos modulares em /src/ui.)\n-->\n")


def ler(caminho):
    return io.open(caminho, encoding='utf-8').read()


def build_gs():
    partes = [CABECALHO_GS]
    for nome in ORDEM_GS:
        caminho = os.path.join(RAIZ, 'src', nome)
        partes.append('\n// ===================== [ ' + nome + ' ] =====================\n')
        partes.append(ler(caminho).rstrip() + '\n')
    destino = os.path.join(RAIZ, 'dist', 'Codigo.gs')
    io.open(destino, 'w', encoding='utf-8').write('\n'.join(partes))
    return destino


def build_html():
    src_ui = os.path.join(RAIZ, 'src', 'ui')
    index = ler(os.path.join(src_ui, 'Index.html'))

    def incluir(m):
        nome = m.group(1).split('/')[-1] + '.html'
        return ler(os.path.join(src_ui, nome))

    index = re.sub(r"<\?!=\s*include\('([^']+)'\);?\s*\?>", incluir, index)
    if "include('ui/" in index:
        raise SystemExit('ERRO: sobrou include não resolvido no Index.')
    destino = os.path.join(RAIZ, 'dist', 'Index.html')
    io.open(destino, 'w', encoding='utf-8').write(AVISO_HTML + index)
    return destino


def main():
    os.makedirs(os.path.join(RAIZ, 'dist'), exist_ok=True)
    gs = build_gs()
    html = build_html()
    print('gerado:', os.path.relpath(gs, RAIZ), '(%d bytes)' % os.path.getsize(gs))
    print('gerado:', os.path.relpath(html, RAIZ), '(%d bytes)' % os.path.getsize(html))


if __name__ == '__main__':
    main()
