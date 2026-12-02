# -*- coding: utf-8 -*-
"""Genera el joc "Verifica la notícia: verdadera o falsa?" en format .pptx."""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

# ---------------------------------------------------------------- paleta
COL_FOSC = RGBColor(0x14, 0x1B, 0x34)
COL_BLANC = RGBColor(0xFF, 0xFF, 0xFF)
COL_GROC = RGBColor(0xFF, 0xC8, 0x45)
COL_TEXT = RGBColor(0x26, 0x2B, 0x33)
COL_GRIS = RGBColor(0x6B, 0x72, 0x80)
COL_FALSA = RGBColor(0xC0, 0x39, 0x2B)
COL_VERDADERA = RGBColor(0x1E, 0x8E, 0x3E)

CAT1 = {"nom": "Salut, consum i estafes quotidianes", "col": RGBColor(0x0E, 0x7C, 0x7B), "fons": RGBColor(0xE6, 0xF4, 0xF3)}
CAT2 = {"nom": "Eleccions del 29N i vida política", "col": RGBColor(0x6A, 0x3D, 0x9A), "fons": RGBColor(0xF1, 0xEC, 0xF8)}
CAT3 = {"nom": "Migracions, emergències i medi ambient", "col": RGBColor(0x2E, 0x7D, 0x32), "fons": RGBColor(0xE8, 0xF5, 0xE9)}
CAT4 = {"nom": "Notícies verdaderes (i sorprenents)", "col": RGBColor(0x1D, 0x6F, 0xB0), "fons": RGBColor(0xE8, 0xF1, 0xF9)}
CAT5 = {"nom": "Verdaderes amb titular clickbait", "col": RGBColor(0xE0, 0x7A, 0x1F), "fons": RGBColor(0xFD, 0xF2, 0xE3)}

# ---------------------------------------------------------------- 20 buls
BULOS = [
    dict(cat=CAT1, titol="Falsos metges creats amb IA a Instagram",
         desc="Vídeos de suposats metges generats amb intel·ligència artificial que promocionen productes sense autorització sanitària.",
         pistes=["Els suposats metges no apareixen a cap col·legi professional ni registre oficial.",
                 "Mira-hi de prop: mans, orelles i fons de la consulta tenen errors típics de la IA (dits de més, text distorsionat).",
                 "Els productes que recomanen no tenen autorització sanitària."],
         font="Maldita.es", url="https://maldita.es/investigaciones/20260727/medicos-generados-con-ia-instagram-productos-sin-autorizacion/"),
    dict(cat=CAT1, titol="Correu fals de la Seguretat Social sobre pensions",
         desc="Missatges fraudulents que suplanten la Seguretat Social anunciant una modificació a l'expedient de pensió.",
         pistes=["El remitent imita la Seguretat Social però l'adreça no és oficial.",
                 "Usa urgència i amenaces («modificació a l'expedient de pensió») perquè cliquis l'enllaç.",
                 "La TGSS no demana mai dades personals ni bancàries a través d'enllaços en correus."],
         font="Maldita.es", url="https://maldita.es/desinfo/20261116/correo-electronico-de-la-seguridad-social-alertando-de-una-modificacion-en-el-expediente-de-pension/"),
    dict(cat=CAT1, titol="Falsa web de la Seguretat Social per a l'«adaptació energètica 2026»",
         desc="Engany que avisa d'una suposada prestació pendent per atreure usuaris a una pàgina falsa.",
         pistes=["L'SMS diu: «Seg Social: Tiene una actualización pendiente».",
                 "La web falsa demana primer el DNI i després les dades bancàries.",
                 "La TGSS no gestiona ajuts d'energia: els gestionen les comunitats autònomes (alerta INCIBE-2026-566)."],
         font="Maldita.es", url="https://maldita.es/desinfo/20261001/la-seguridad-social-avisa-de-una-actualizacion-pendiente-para-la-adaptacion-energetica-2026/"),
    dict(cat=CAT1, titol="Falsa revisió de prestació de 300 euros",
         desc="Pàgina que suplanta la Seguretat Social amb l'excusa de resoldre una prestació pendent de revisió.",
         pistes=["El missatge inclou un import exacte (305,85 €) per semblar creïble.",
                 "La web demana dades bancàries per «abonar» la prestació: mai cal fer això.",
                 "Comprova sempre l'adreça real: la seu oficial és seguridad-social.es."],
         font="Maldita.es", url="https://maldita.es/desinfo/20260820/hemos-localizado-una-prestacion-pendiente-de-revision-consulte-el-detalle-de-la-estimacion-antes-de-solicitar-el-abono/"),
    dict(cat=CAT1, titol="Alarma sense confirmar sobre estafes amb cables USB-C",
         desc="Difusió d'un suposat frau generalitzat amb aquest tipus de cables que no s'ha detectat a Espanya.",
         pistes=["Cap font oficial (INCIBE, policies) ha confirmat casos d'aquesta estafa a Espanya.",
                 "El bulo circula amb capturades i missatges en cadena sense fonts verificables.",
                 "Abans de compartir una alarma, busca-la a fonts oficials o a verificadors (VerificaRTVE, Maldita, Newtral)."],
         font="VerificaRTVE", url="https://www.rtve.es/noticias/20261106/estafa-cables-usb-espana-baiting-protegerte/17303009.shtml"),
    dict(cat=CAT2, titol="El bulo recurrent que Indra fa el recompte dels vots",
         desc="Afirmació falsa de «pucherazo» assegurant que l'empresa fa el recompte electoral.",
         pistes=["El recompte el fan les meses electorals amb els seus interventors (LOREG, art. 95).",
                 "Indra només transmet les dades que les meses fan públiques.",
                 "Aquest mateix bulo apareix a cada elecció des de fa anys."],
         font="VerificaRTVE", url="https://www.rtve.es/noticias/20261008/elecciones-generales-29n-bulo-indra-votos-adelanto/17259465.shtml"),
    dict(cat=CAT2, titol="La falsa prohibició de fer foto a les actes electorals",
         desc="Missatges que diuen que no es pot fotografiar l'acta electoral.",
         pistes=["L'acta es pot fotografiar un cop és pública i penjada a l'exterior del col·legi electoral (LOREG, art. 98.1).",
                 "Els missatges amb aquesta «prohibició» no citen cap norma ni font oficial."],
         font="VerificaRTVE", url="https://www.rtve.es/noticias/20261129/desinformacion-29n-falsa-retencion-resultados-bulo-indra-teorias/17336109.shtml"),
    dict(cat=CAT2, titol="Suposada col·locació intencionada de paperetes per confondre",
         desc="Afirmació que les paperetes es posen per induir a error els votants.",
         pistes=["L'ordre de les paperetes sobre la taula segueix l'ordre de proclamació oficial de les candidatures.",
                 "Que hi hagi més paperetes d'una candidatura és normal: cada elector hi posa les que vol."],
         font="VerificaRTVE", url="https://www.rtve.es/noticias/20261129/desinformacion-29n-falsa-retencion-resultados-bulo-indra-teorias/17336109.shtml"),
    dict(cat=CAT2, titol="Falses enquestes atribuïdes a Le Monde",
         desc="Difusió d'enquestes electorals falses que suposadament publicava Le Monde donant la victòria al PSOE.",
         pistes=["Le Monde no ha publicat cap enquesta així: la captura no coincideix amb el web real del diari.",
                 "A Espanya, els sondejos no es poden publicar els darrers dies abans de la votació.",
                 "Comprova sempre l'origen de les captures: cap mitjà citat reconeix la publicació."],
         font="Newtral / VerificaRTVE", url="https://www.newtral.es/bulo-le-monde-psoe-elecciones/20261129/"),
    dict(cat=CAT2, titol="Vídeo fals d'una entrevista de laSexta generat amb IA",
         desc="Gravació manipulada amb intel·ligència artificial d'una dona suposadament socialista dient que votaria en blanc.",
         pistes=["El micròfon no té el logo oficial de laSexta.",
                 "El vídeo el va pujar el compte «Jaranor Films», no cap mitjà.",
                 "La pròpia eina de Meta indica que el vídeo ha estat generat amb IA."],
         font="Newtral", url="https://www.newtral.es/mujer-voto-blanco/20261118/"),
    dict(cat=CAT2, titol="Geolocalització del mòbil per saber el sentit del vot",
         desc="Bulo que assegura que l'Estat pot saber qui va a votar i què vota mitjançant la ubicació del telèfon mòbil.",
         pistes=["El vot és secret: no existeix cap registre que connecti una persona amb la seva papereta.",
                 "El vot presencial es fa amb paper, sense cap identificació digital.",
                 "Cap llei ni informe oficial recolza aquesta afirmació."],
         font="Newtral", url="https://www.newtral.es/geolocalizacion-moviles-votos/20261127/"),
    dict(cat=CAT2, titol="Foto manipulada d'Ibai Llanos amb una samarreta del PSOE",
         desc="Imatge antiga i alterada reutilitzada en campanya per fer creure que l'streamer mostrava aquest suport.",
         pistes=["La foto original és de la Gamergy de desembre de 2014, amb la samarreta roja oficial de l'esdeveniment.",
                 "Les sigles del PSOE no s'ajusten a les arrugues de la roba: és un muntatge digital."],
         font="Newtral", url="https://www.newtral.es/ibai-psoe-imagen-elecciones-29n/20261128/"),
    dict(cat=CAT2, titol="Vídeo modificat de Marcos Llorente renunciant a votar",
         desc="Muntatge a partir d'un vídeo de TikTok d'una altra persona per simular que el futbolista rebutjava votar el 29N.",
         pistes=["El vídeo original és d'una altra persona a TikTok.",
                 "La cara i la veu han estat substituïdes: és un deepfake.",
                 "Cap mitjà esportiu va recollir cap declaració així del futbolista."],
         font="Newtral", url="https://www.newtral.es/video-marcos-llorente-voto-29n-falso/20261130/"),
    dict(cat=CAT2, titol="Abascal enviant «voluntaris» a combatre amb Israel a l'Iran",
         desc="Afirmació falsa acompanyada d'una foto d'arxiu que no té res a veure amb cap declaració.",
         pistes=["La foto és real però és de maig de 2024: Santiago Abascal amb Benjamí Netanyahu.",
                 "El muntatge imita el disseny d'una portada d'El País.",
                 "No existeix cap declaració d'Abascal enviant «voluntaris» espanyols."],
         font="Maldita.es", url="https://maldita.es/desinfo/20261120/abascal-enviar-voluntarios-espanoles-combatir-israel-iran-vox-gana-elecciones-2027/"),
    dict(cat=CAT2, titol="Vídeo d'un toro destrossant una furgoneta del PSOE",
         desc="Imatges alterades que van circular per xarxes com si fossin reals i recents.",
         pistes=["El vídeo original és d'un festeig taurí a Peñalver (Guadalajara), el novembre de 2016.",
                 "Al vídeo original la furgoneta és negra, no duu cap sigla del PSOE."],
         font="Newtral", url="https://www.newtral.es/toro-furgoneta-psoe-29n/20261129/"),
    dict(cat=CAT3, titol="Vídeo descontextualitzat del port de Beni Ensar",
         desc="Imatges gravades a un quilòmetre de la frontera de Melilla reutilitzades per desinformar sobre l'arribada de persones migrants a Ceuta.",
         pistes=["El vídeo es va gravar al port de Beni Ensar (Nador, Marroc), no a Ceuta.",
                 "Es va reutilitzar fora de context durant la crisi migratòria de juliol de 2026.",
                 "Compara sempre lloc i data: busca imatges d'arxiu de la zona."],
         font="Maldita.es (especial Ceuta)", url="https://maldita.es/desinfo/20260731/bulos-desinformaciones-y-contexto-sobre-la-crisis-migratoria-en-ceuta-en-julio-de-2026/"),
    dict(cat=CAT3, titol="Foto editada d'una suposada construcció de «dues plantes» a Ceuta",
         desc="Imatge retallada i manipulada a partir d'una fotografia d'agència del setembre de 2026.",
         pistes=["La foto és una manipulació a partir d'una imatge d'EFE de la platja del Trampolí (6 de setembre de 2026).",
                 "Comparar-la amb la foto original d'agència revela l'edició.",
                 "Les versions manipulades solen perdre resolució i tenir vores mal retallades."],
         font="Maldita.es (recopilatori Ceuta)", url="https://maldita.es/desinfo/20260731/bulos-desinformaciones-y-contexto-sobre-la-crisis-migratoria-en-ceuta-en-julio-de-2026/"),
    dict(cat=CAT3, titol="Portada falsa d'El País del 24 de juliol de 2026 sobre incendis",
         desc="Muntatge que altera la portada real d'aquell dia per difondre informació enganyosa en el context dels incendis d'estiu.",
         pistes=["La portada real del 24/7/2026 parlava d'una altra informació.",
                 "Les xifres del muntatge (423 M€ davant 181 M€) no estan recolzades per cap font.",
                 "Pots comprovar les portades reals a les hemeroteques digitals dels diaris."],
         font="Maldita.es", url="https://maldita.es/desinfo/20260727/portada-de-el-pais-dice-que-el-estado-recorta-mas-de-la-mitad-su-aportacion-a-la-prevencion-de-incendios/"),
    dict(cat=CAT3, titol="Desinformació sobre les renovables: incendis i apagades",
         desc="Narratives que atribueixen falsament incendis, danys agraris o apagades a les energies renovables per generar rebuig.",
         pistes=["Incendis, danys a l'olivar i apagades s'usen com a «palanques» per fabricar buls contra les renovables.",
                 "Busca sempre les dades oficials (Red Eléctrica, AEMET) abans de creure les atribucions.",
                 "Compara el que diu el bulo amb els informes tècnics de la zona."],
         font="El Periódico de la Energía", url="https://elperiodicodelaenergia.com/incendios-olivos-y-apagones-principales-palancas-para-fabricar-desinformaciones-y-bulos-contra-las-renovables/"),
    dict(cat=CAT3, titol="El suposat «refredament» del planeta",
         desc="Afirmacions que neguen o tergiversen dades climàtiques per sembrar dubtes sobre l'escalfament global.",
         pistes=["La NOAA i l'OMM confirmen que la temperatura global continua pujant.",
                 "2025 és un dels anys més càlids registrats: no hi ha cap «refredament».",
                 "Distingeix temps (un mes fred) de clima (tendència de dècades)."],
         font="Factchequeado", url="https://factchequeado.com/verificaciones/20250701/falso-planeta-enfriando-cambio-climatico-no-funciona/"),
]

# ---------------------------------------------------------------- 5 verdaderes sorprenents
VERDADERES = [
    dict(cat=CAT4, titol="Bisontes per ajudar a prevenir incendis a Guadalajara",
         desc="A Recuenco (Guadalajara), un municipi d'uns 80 habitants, utilitzen bisontes per gestionar el terreny i fer front als incendis forestals.",
         pistes=["El bisont europeu va habitar la península Ibèrica fins fa segles: la seva reintroducció està documentada.",
                 "Pasturant i trepitjant el sotabosc, redueixen el combustible que alimenta els grans incendis.",
                 "La notícia és d'un mitjà especialitzat en natura i cita fonts locals verificables."],
         font="Revista Jara y Sedal", url="https://revistajaraysedal.es/bisontes-recuenco-guadalajara-incendios/"),
    dict(cat=CAT4, titol="El «dia sense ombra»",
         desc="Quan el sol passa exactament pel zenit, els objectes no projecten cap ombra visible: és un fenomen astronòmic real i calculable.",
         pistes=["És un fet astronòmic predictible: passa en dates concretes segons la latitud de cada lloc.",
                 "Es pot comprovar experimentalment el mateix dia amb un pal i un cronòmetre.",
                 "L'article explica la física del fenomen: no és cap esdeveniment inexplicable ni profètic."],
         font="OKDIARIO – Ciencia", url="https://okdiario.com/ciencia/dia-sin-sombra-mayo-2026-16797894"),
    dict(cat=CAT4, titol="Eines fetes amb ossos de balena de fa 20.000 anys",
         desc="Un equip internacional ha identificat al golf de Biscaia les eines més antigues conegudes fabricades amb ossos de balena.",
         pistes=["L'estudi (UAB, CNRS i Universitat de Columbia Britànica) usa datació per radiocarboni i espectrometria de masses (ZooMS).",
                 "S'han analitzat 83 eines òssies i uns 90 ossos més en coves i abrics del golf de Biscaia.",
                 "S'hi han identificat almenys cinc espècies de cetacis; els humans les aprofitaven de balenes varades."],
         font="Muy Interesante", url="https://www.muyinteresante.com/historia/descubren-herramientas-paleoliticas-huesos-ballena-costa-cantabrica.html"),
    dict(cat=CAT4, titol="Tomba megalítica de 5.000 anys amb ivori, ambre i petxines",
         desc="Al sud d'Espanya s'ha excavat una tomba megalítica de fa 5.000 anys amb ofrenes d'ivori, ambre i petxines.",
         pistes=["El jaciment ha estat excavat per arqueòlegs professionals, amb datacions documentades.",
                 "Els materials exòtics (ivori, ambre) són coherents amb les xarxes d'intercanvi del III mil·lenni aC.",
                 "Troballes semblants estan documentades en altres monuments megalítics del sud d'Europa."],
         font="¡HOLA!", url="https://www.hola.com/al-dia/20260524889331/el-sorprendente-hallazgo-arqueologico-en-espana-una-tumba-de-5000-anios-con-tesoros/"),
    dict(cat=CAT4, titol="Un quadre de Rubens comprat en una subhasta online",
         desc="Una persona compra una pintura en una subhasta en línia per intuïció i descobreix que és un Rubens.",
         pistes=["L'obra va ser analitzada per experts i documentada abans de confirmar-ne l'atribució.",
                 "Històries semblants de «tresors» trobats en subhastes online estan documentades a la història de l'art.",
                 "La notícia cita fonts de la casa de subhastes i d'especialistes."],
         font="El Confidencial", url="https://www.elconfidencial.com/cultura/2026-01-12/sorprendente-hallazgo-subasta-online-compra-pintura-descubre-rubens-1qrt_4282477/"),
]

# ---------------------------------------------------------------- 5 verdaderes clickbait
CLICKBAIT = [
    dict(cat=CAT5, titol="«Los astrónomos no dan crédito: descubren un posible planeta enano... que llevaba 10 años saliendo en las fotos sin que nadie lo notase»",
         desc="Titular amb expressió de xoc («no dan crédito») per explicar el descobriment real de l'objecte 2026 ED138, d'un diàmetre estimat de fins a 1.500 km.",
         pistes=["«No dan crédito» és un recurs emocional, però l'article cita l'objecte, el seu diàmetre i les dades tècniques.",
                 "Trobar objectes en imatges d'arxiu és habitual en astronomia: el cel és enorme i els objectes són lents.",
                 "Hi ha signatura i font científica: la notícia no demana compartir ni espanta ningú."],
         font="OKDIARIO – Ciencia", url="https://okdiario.com/ciencia/astronomos-no-dan-credito-descubren-posible-planeta-enano-hasta-1500-km-diametro-que-llevaba-10-anos-saliendo-fotos-sin-que-nadie-lo-notase-21283895/amp"),
    dict(cat=CAT5, titol="«Los arqueólogos no dan crédito: desentierran en una obra en Hungría un tesoro Celta de monedas de plata de hace 2.000 años»",
         desc="Torna a repetir el recurs emocional («no dan crédito», «tesoro») per presentar una excavació arqueològica real.",
         pistes=["L'excavació amb monedes de plata de fa 2.000 anys a Hongria és real i documentada.",
                 "«Tesoro» i «no dan crédito» atreuen clics, però la informació és contrastable.",
                 "La diferència amb un bulo: hi ha lloc, data, investigadors i institució que ho recolza."],
         font="Vozpópuli – Ciencia", url="https://www.vozpopuli.com/ciencia/los-arqueologos-no-dan-credito-desentierran-en-una-obra-en-hungria-un-tesoro-celta-de-monedas-de-plata-de-hace-2000-anos.html"),
    dict(cat=CAT5, titol="«Es oficial: esto es lo que pasa si te ha tocado como suplente en una mesa electoral»",
         desc="La fórmula «Es oficial: això és el que passa si...» reté la informació per forçar el clic.",
         pistes=["«Es oficial:» és un patró clàssic de clickbait que amaga el contingut darrere del titular.",
                 "Darrere hi ha una explicació normativa real sobre les meses electorals del 29N.",
                 "Davant d'aquests titulars, cal preguntar-se: què passa exactament? i qui ho diu?"],
         font="La Razón – Actualidad", url="https://www.larazon.es/actualidad/oficial-esto-que-pasa-tocado-como-suplente-mesa-electoral-acudes-citacion-29n-p7m_202611176afacdfcd3bddc0868b31513.html"),
    dict(cat=CAT5, titol="«EE UU analiza los posibles daños tras la detonación de todas sus reservas de un compuesto explosivo en Iowa»",
         desc="El volum de la frase («totes les reserves», «compost explosiu», «possibles danys») pot sonar a catàstrofe imminent.",
         pistes=["Es tracta d'una detonació CONTROLADA per seguretat, davant el risc de deteriorament del material.",
                 "Titular gran i paraules fortes poden fer semblar un accident el que és una decisió planificada.",
                 "El mitjà és contrastat i l'article contextualitza la decisió militar: llegir més enllà del titular és clau."],
         font="El País – Internacional", url="https://elpais.com/us/2026-11-25/el-ejercito-de-estados-unidos-se-prepara-para-detonar-sus-reservas-de-un-compuesto-explosivo-en-iowa.html"),
    dict(cat=CAT5, titol="Multa per fer circular la foto d'un ós bru feta amb intel·ligència artificial",
         desc="Sembla l'argument d'una fake news o d'una broma viral amb IA, però és un cas real amb sanció.",
         pistes=["És un cas real comentat a la secció «Real o fals?» d'El matí (3Cat, 05/11/2026).",
                 "El segment explica l'origen de la imatge i la sanció aplicada.",
                 "Lliçó actual: difondre imatges generades amb IA presentades com a reals pot tenir conseqüències legals."],
         font="3Cat – El matí (05/11/2026)", url="https://www.3cat.cat/3cat/el-mati-de-7-a-8-h-hora-informativa-05112026/audio/1296551/"),
]

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]


def fons(slide, color):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = color


def caja(slide, x, y, w, h):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tb.text_frame.word_wrap = True
    return tb.text_frame


def paragraf(tf, text, mida, color, bold=False, first=False, space_after=6, align=PP_ALIGN.LEFT):
    p = tf.paragraphs[0] if first else tf.add_paragraph()
    p.alignment = align
    p.space_after = Pt(space_after)
    r = p.add_run()
    r.text = text
    r.font.size = Pt(mida)
    r.font.bold = bold
    r.font.color.rgb = color
    return p


# ---------------------------------------------------------------- 1. Portada
s = prs.slides.add_slide(BLANK)
fons(s, COL_FOSC)
tf = caja(s, 1.0, 2.2, 11.3, 3.2)
paragraf(tf, "Verifica la notícia", 54, COL_BLANC, bold=True, first=True, align=PP_ALIGN.CENTER)
paragraf(tf, "Verdadera o falsa?", 40, COL_GROC, bold=True, align=PP_ALIGN.CENTER)
tf2 = caja(s, 1.0, 5.6, 11.3, 1.0)
paragraf(tf2, "Joc de fact-checking per a l'aula · 20 buls reals verificats + 10 notícies verdaderes (5 sorprenents i 5 amb titular clickbait)",
         18, RGBColor(0xB8, 0xC0, 0xD0), first=True, align=PP_ALIGN.CENTER)

# ---------------------------------------------------------------- 2. Normes
s = prs.slides.add_slide(BLANK)
fons(s, RGBColor(0xF7, 0xF8, 0xFA))
tf = caja(s, 0.9, 0.5, 11.5, 0.9)
paragraf(tf, "Com funcionarà el joc", 32, COL_TEXT, bold=True, first=True)
tf = caja(s, 0.9, 1.6, 11.5, 5.4)
normes = [
    "1. Es projectarà una notícia: els equips han de decidir si és VERDADERA o FALSA (i per què).",
    "2. Cada grup disposa d'un temps fix per argumentar la seva decisió abans de votar.",
    "3. Després de la votació, es mostren les PISTES i la font que verifica la notícia.",
    "4. Hi ha tres tipus de notícies amagades: buls, notícies verdaderes sorprenents i notícies VERDADERES amb titular clickbait.",
    "5. Es puntua encertar, però també justificar bé la resposta amb arguments verificables.",
    "",
    "Consells de detectiu de desinformació:",
    "· Pregunta't QUI ho publica i amb quina intenció.",
    "· Comprova la DATA i el LLOC: molts buls són imatges velles o d'altres llocs.",
    "· Busca la notícia a mitjans de verificació: Maldita.es, VerificaRTVE, Newtral, Factchequeado, EFE Verifica.",
    "· Desconfia de la urgència, les majúscules i les cadenes de WhatsApp.",
    "· Recorda: un titular exagerat no sempre vol dir que la notícia sigui falsa!",
]
first = True
for n in normes:
    if n == "":
        first = False
        continue
    bold = n.endswith(":") or (n[0].isdigit())
    paragraf(tf, n, 18, COL_TEXT, bold=bold, first=first, space_after=8)
    first = False


# ---------------------------------------------------------------- dividers
def diapositiva_categoria(cat, num):
    s = prs.slides.add_slide(BLANK)
    fons(s, cat["col"])
    tf = caja(s, 1.0, 2.6, 11.3, 2.2)
    paragraf(tf, f"Bloc {num}", 26, RGBColor(0xE8, 0xE8, 0xE8), bold=True, first=True, align=PP_ALIGN.CENTER)
    paragraf(tf, cat["nom"], 40, COL_BLANC, bold=True, align=PP_ALIGN.CENTER)


# ---------------------------------------------------------------- diapositives de notícies
def diapositiva_noticia(i, n):
    cat = n["cat"]
    verdadera = cat in (CAT4, CAT5)
    s = prs.slides.add_slide(BLANK)
    fons(s, cat["fons"])
    bar = s.shapes.add_shape(1, Inches(0), Inches(0), prs.slide_width, Inches(0.55))
    bar.fill.solid()
    bar.fill.fore_color.rgb = cat["col"]
    bar.line.fill.background()
    tfb = bar.text_frame
    tfb.word_wrap = True
    paragraf(tfb, f"  Notícia {i} · {cat['nom']}", 13, COL_BLANC, bold=True, first=True)

    mida_titol = 28 if len(n["titol"]) < 90 else 21
    tf = caja(s, 0.7, 0.85, 11.9, 1.5)
    paragraf(tf, n["titol"], mida_titol, COL_TEXT, bold=True, first=True)

    tf = caja(s, 0.7, 2.25, 11.9, 1.4)
    paragraf(tf, n["desc"], 18, COL_GRIS, first=True)

    etiqueta = "PISTES per descobrir el bulo" if not verdadera else "PISTES: per què és verdadera?"
    tf = caja(s, 0.7, 3.55, 11.9, 2.6)
    paragraf(tf, etiqueta, 17, cat["col"], bold=True, first=True)
    for pist in n["pistes"]:
        paragraf(tf, "· " + pist, 16, COL_TEXT, space_after=5)

    veredicte = "VEREDICTE: FALSA" if not verdadera else "VEREDICTE: VERDADERA"
    color_veredicte = COL_FALSA if not verdadera else COL_VERDADERA
    if verdadera and cat is CAT5:
        veredicte = "VEREDICTE: VERDADERA (titular clickbait)"
    tf = caja(s, 0.7, 6.35, 11.9, 0.95)
    p = tf.paragraphs[0]
    p.space_after = Pt(2)
    r = p.add_run()
    r.text = veredicte + "   ·   Font: "
    r.font.size = Pt(15)
    r.font.bold = True
    r.font.color.rgb = color_veredicte
    r2 = p.add_run()
    r2.text = n["font"]
    r2.font.size = Pt(15)
    r2.font.bold = True
    r2.font.color.rgb = COL_TEXT
    p2 = tf.add_paragraph()
    r3 = p2.add_run()
    r3.text = n["url"]
    r3.font.size = Pt(12)
    r3.font.color.rgb = COL_GRIS


nums = {CAT1["nom"]: 1, CAT2["nom"]: 2, CAT3["nom"]: 3, CAT4["nom"]: 4, CAT5["nom"]: 5}
last_cat = None
num = 0
for b in BULOS:
    if b["cat"] is not last_cat:
        diapositiva_categoria(b["cat"], nums[b["cat"]["nom"]])
        last_cat = b["cat"]
    num += 1
    diapositiva_noticia(num, b)
for b in VERDADERES:
    if b["cat"] is not last_cat:
        diapositiva_categoria(b["cat"], nums[b["cat"]["nom"]])
        last_cat = b["cat"]
    num += 1
    diapositiva_noticia(num, b)
for b in CLICKBAIT:
    if b["cat"] is not last_cat:
        diapositiva_categoria(b["cat"], nums[b["cat"]["nom"]])
        last_cat = b["cat"]
    num += 1
    diapositiva_noticia(num, b)

# ---------------------------------------------------------------- debat final: clickbait vs fake news
s = prs.slides.add_slide(BLANK)
fons(s, CAT5["col"])
tf = caja(s, 0.9, 0.7, 11.5, 1.0)
paragraf(tf, "Per debatre a classe: clickbait no és fake news", 30, COL_BLANC, bold=True, first=True)
tf = caja(s, 0.9, 1.9, 11.5, 5.0)
conclusio = [
    "· No tot el que té un titular exagerat és fals, i no tot el que és fals sembla una bogeria.",
    "· El CLICKBAIT busca el clic i l'emoció ràpida (curiositat, por, indignació).",
    "· La FAKE NEWS busca enganyar o desinformar, encara que el titular sembli creïble.",
    "· Llegir més enllà del titular i mirar qui signa la notícia ajuda a no caure ni en l'un ni en l'altre.",
    "",
    "Preguntes guia per al debat:",
    "1. Quina emoció et vol fer sentir aquest titular? (curiositat, por, indignació...)",
    "2. Qui signa la notícia i quines fonts cita? Hi ha lloc, data i experts?",
    "3. Si llegíssiu més enllà del titular, canviaria la vostra primera impressió?",
    "4. Com es diferencia una notícia estranya però verdadera d'un bulo ben disfressat?",
]
first = True
for c in conclusio:
    if c == "":
        first = False
        continue
    bold = c.endswith(":") or (c[0].isdigit() and "." in c[:2])
    paragraf(tf, c, 20, COL_BLANC, bold=bold, first=first, space_after=10)
    first = False

out = "joc_verifica_la_noticia.pptx"
prs.save(out)
print("OK:", out, "| diapositives:", len(prs.slides._sldIdLst))
