# fake_o_cert

Joc de fact-checking per a l'aula: **«Verifica la notícia: verdadera o falsa?»**

Els alumnes han d'endevinar si cada notícia projectada és verdadera o falsa, argumentant-ho abans de votar.

## Com funciona

Les **30 notícies estan barrejades** (20 buls + 10 verdaderes) i **no hi ha cap ordenació temàtica**: mai no se sap què tocarà. Cada notícia té **dues diapositives**:

1. **La notícia**: tal com va circular per internet (titular, mitjà o canal on va circular, data) — sense cap pista. Els alumnes discuteixen i voten.
2. **La solució**: el veredicte (FALSA en vermell / VERDADERA en verd / VERDADERA amb titular *clickbait* en taronja), les pistes que ho demostren i l'enllaç de verificació.

Hi ha tres tipus de notícies amagades:

- **Buls** (20): mostren el missatge, vídeo o foto tal com circulava.
- **Verdaderes sorprenents** (5): bisontes a Guadalajara, «dia sense ombra», eines d'ossos de balena, tomba megalítica, quadre de Rubens.
- **Verdaderes amb titular *clickbait*** (5): planetà enà, tresor celta, suplent de mesa electoral, detonació a Iowa, multa per foto d'ós amb IA.

## Fitxers

- `joc_verifica_la_noticia.pptx` — la presentació a projectar (16:9, en català, 63 diapositives).
- `build_joc_bulos.py` — script en Python (`python-pptx`) que genera el PowerPoint. Per regenerar-lo després de canviar qualsevol notícia:

  ```bash
  pip install python-pptx
  python3 build_joc_bulos.py
  ```

  Totes les notícies estan definides com a llista de diccionaris a l'inici de l'script (`NOTICIES`). L'ordre es barreja aleatòriament però amb llavor fixa (`random.Random(42)`), de manera que el resultat és sempre el mateix: si vols un ordre nou, només cal canviar la llavor.

## Fonts de verificació

Maldita.es · VerificaRTVE · Newtral · El Periódico de la Energía · Factchequeado. Cada diapositiva de solució inclou l'enllaç de verificació al peu.

## Consell: capturades reals

Les diapositives de notícia simulen una publicació (titular + mitjà + data). Si vols fer-les encara més reals, pots inserir a sobre una captura de pantalla de la notícia o el vídeo original (menú *Insertar > Imagen* sobre la targeta blanca).

## Com jugar

1. Apareix la notícia: els equips decideixen si és **VERDADERA** o **FALSA** (i per què).
2. Temps fix per argumentar abans de votar.
3. Diapositiva següent: el **VEREDICTE** amb les pistes i la font.
4. Es puntua encertar, però també justificar la resposta amb arguments verificables.

**Idees clau per al debat final:** no tot el que té un titular exagerat és fals, i no tot el que és fals sembla una bogeria. El *clickbait* busca el clic i l'emoció ràpida; la *fake news* busca enganyar o desinformar.
