# Operador de painel para corridas

Sistema para mostrar nome, tempo e colocação dos atletas no painel de LED das corridas.
O operador digita o número de peito, o sistema busca o atleta no site do resultado e escreve
os dados em cima da arte da corrida.

![Tela do operador](tela-operador.png)

## O que faz

- Busca atletas no RaceTag e no ChipTiming; outros sites são lidos pelo navegador (Playwright).
- Cada corrida tem o seu link, a sua arte e o seu contador de buscas.
- A arte entra por PowerPoint ou imagem. No PowerPoint, ele acha sozinho as linhas `ATLETA:`, `TEMPO:` e `1º LUGAR`.
- Prévia antes de mandar: nada vai para o painel sem clicar.
- A colocação no pódio é opcional.

![Tela de configurar](tela-configurar.png)

## Como abrir (Windows)

1. Instale o [Python](https://www.python.org/downloads/), marcando "Add python.exe to PATH".
2. Baixe este repositório e abra a pasta `operador-corridas`.
3. Dê dois cliques em `iniciar-operador.bat`. Na primeira vez ele instala o que falta.

Operador: <http://127.0.0.1:5000> · Painel do LED: <http://127.0.0.1:5000/painel>

Para ler PowerPoint, o Microsoft PowerPoint precisa estar instalado. Sem ele, envie a arte como imagem.
O passo a passo completo está em [LEIA-ME.txt](operador-corridas/LEIA-ME.txt).

## Pastas

| Pasta ou arquivo | O que é |
|---|---|
| `operador-corridas/` | O sistema |
| `editor-podio.html` | Editor da arte do pódio (nomes, tempos e logos dos patrocinadores) |
| `png/`, `png-16x9/`, `pdf/`, `svg/` | Artes de exemplo do pódio |

Os dados dos atletas ficam só no computador (`operador-corridas/corridas/`) e não vêm para o repositório.
