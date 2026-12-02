# fake_o_cert

Joc de fact-checking per a l'aula: **«Verifica la notícia: verdadera o falsa?»**

Els alumnes han d'endevinar si cada notícia projectada és verdadera o falsa, argumentant-ho abans de votar. Després de cada vot es mostren les pistes i la font que verifica la notícia.

## Contingut del joc (38 diapositives)

| Bloc | Contingut | Diapositives |
|------|-----------|--------------|
| — | Portada i normes del joc | 1–2 |
| 1 | Salut, consum i estafes quotidianes (5 buls) | 3–8 |
| 2 | Eleccions del 29N i vida política (10 buls) | 9–19 |
| 3 | Migracions, emergències i medi ambient (5 buls) | 20–25 |
| 4 | Notícies verdaderes (i sorprenents) (5) | 26–31 |
| 5 | Verdaderes amb titular *clickbait* (5) | 32–37 |
| — | Debat final: *clickbait* no és *fake news* | 38 |

## Fitxers

- `joc_verifica_la_noticia.pptx` — la presentació a projectar (16:9, en català).
- `build_joc_bulos.py` — script en Python (`python-pptx`) que genera el PowerPoint. Per regenerar-lo després de canviar qualsevol notícia:

  ```bash
  pip install python-pptx
  python3 build_joc_bulos.py
  ```

  Totes les notícies (buls, verdaderes i *clickbait*) estan definides com a llistes de diccionaris a l'inici de l'script: `BULOS`, `VERDADERES` i `CLICKBAIT`. És tan senzill com editar aquestes llistes per afegir, canviar o reordenar notícies i tornar a executar l'script.

## Fonts de verificació dels buls

Maldita.es · VerificaRTVE · Newtral · El Periódico de la Energía · Factchequeado. Cada diapositiva de bul inclou l'enllaç de la verificació al peu.

## Com jugar

1. Es projecta una notícia: els equips decideixen si és **VERDADERA** o **FALSA** (i per què).
2. Temps fix per argumentar abans de votar.
3. Es mostren les **PISTES** i la font.
4. Hi ha tres tipus de notícies amagades: buls, verdaderes sorprenents i verdaderes amb titular *clickbait*.
5. Es puntua encertar, però també justificar la resposta amb arguments verificables.

**Idees clau per al debat final:** no tot el que té un titular exagerat és fals, i no tot el que és fals sembla una bogeria. El *clickbait* busca el clic i l'emoció ràpida; la *fake news* busca enganyar o desinformar.
