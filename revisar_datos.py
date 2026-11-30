#!/usr/bin/env python3
"""Busca datos personales o bancarios antes de subir cambios a este repositorio.

Este repositorio es público y GitHub Pages publica todos sus archivos.
Uso:  python3 revisar_datos.py
Sale con código 1 si encuentra algo. Los valores se muestran recortados.
Revisa RFC, CURP, CLABE válidas y correos. Los nombres de clientes no se pueden
detectar solos: esos hay que revisarlos a mano, también en la descripción del cambio.
"""
import os, re, sys

RAIZ = os.path.dirname(os.path.abspath(__file__))
OMITIR = ('.wasm', '.wasm.js', '.b64.txt', '.min.js', '.png', '.jpg', '.jpeg', '.gif', '.ico', '.pdf')
# RFC de instituciones que las herramientas usan para reconocer bancos y procesadores (datos públicos)
# y la CLABE inventada del ejemplo que muestra el Validador al abrirse.
PERMITIDOS = set(['BII931004P61', 'BRM940216EQ6', 'PLA120807BK0', '012180001234567899'])
CORREOS_OK = ('noreply.github.com', 'anthropic.com', 'example.com')

BORDE_I = r'(?<![A-Za-z0-9+/=])'
BORDE_D = r'(?![A-Za-z0-9+/=])'
RFC = re.compile(BORDE_I + r'([A-ZÑ&]{3,4})(\d{2})(\d{2})(\d{2})([A-Z0-9]{3})' + BORDE_D)
CURP = re.compile(BORDE_I + r'[A-Z]{4}\d{6}[HM][A-Z]{5}[A-Z0-9]\d' + BORDE_D)
CLABE = re.compile(r'(?<![\d.])\d{18}(?![\d.])')
CORREO = re.compile(r'(?<![A-Za-z0-9._%+-])[A-Za-z0-9._%+-]{2,}@[A-Za-z0-9-]+\.[A-Za-z0-9.-]*[A-Za-z]{2,}(?![A-Za-z0-9])')


def clabe_valida(n):
    pesos = [3, 7, 1] * 6
    suma = sum((int(c) * pesos[i]) % 10 for i, c in enumerate(n[:17]))
    return (10 - suma % 10) % 10 == int(n[17])


def recorta(v):
    return v[:3] + '…' + v[-2:]


def revisar(texto):
    hallazgos = []
    for m in RFC.finditer(texto):
        if 1 <= int(m.group(3)) <= 12 and 1 <= int(m.group(4)) <= 31 and m.group(0) not in PERMITIDOS:
            hallazgos.append(('RFC', m.group(0)))
    hallazgos += [('CURP', v) for v in CURP.findall(texto)]
    hallazgos += [('CLABE', v) for v in CLABE.findall(texto) if clabe_valida(v) and v not in PERMITIDOS]
    hallazgos += [('Correo', v) for v in CORREO.findall(texto) if not v.lower().endswith(CORREOS_OK)]
    return hallazgos


def main():
    total = 0
    for carpeta, subcarpetas, archivos in os.walk(RAIZ):
        subcarpetas[:] = [d for d in subcarpetas if d != '.git']
        for nombre in archivos:
            ruta = os.path.join(carpeta, nombre)
            if nombre.lower().endswith(OMITIR) or ruta == os.path.abspath(__file__):
                continue
            with open(ruta, encoding='utf8', errors='ignore') as f:
                hallazgos = sorted(set(revisar(f.read())))
            for tipo, valor in hallazgos:
                print(f'{os.path.relpath(ruta, RAIZ)}: {tipo} {recorta(valor)}')
            total += len(hallazgos)
    if total:
        print(f'\n{total} posible(s) dato(s) real(es). Quítalos antes de subir.')
        sys.exit(1)
    print('Sin RFC, CURP, CLABE ni correos fuera de lo permitido.')


if __name__ == '__main__':
    main()
