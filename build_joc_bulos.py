# -*- coding: utf-8 -*-
"""Genera el joc «Verifica la notícia: verdadera o falsa?» en format .pptx.

Mecànica: 30 notícies BARREJADES (20 buls + 10 verdaderes). Cada notícia té
2 diapositives: la primera la mostra tal com va circular (sense pistes) i la
següent en mostra la solució. L'ordre és aleatori però fix (llavor 42) perquè
el resultat sigui reproduïble.
"""

import random

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE

# ---------------------------------------------------------------- paleta
COL_FOSC = RGBColor(0x14, 0x1B, 0x34)
COL_BLANC = RGBColor(0xFF, 0xFF, 0xFF)
COL_GROC = RGBColor(0xFF, 0xC8, 0x45)
COL_TEXT = RGBColor(0x26, 0x2B, 0x33)
COL_GRIS = RGBColor(0x6B, 0x72, 0x80)
COL_FALSA = RGBColor(0xC0, 0x39, 0x2B)
COL_VERDADERA = RGBColor(0x1E, 0x8E, 0x3E)
COL_CLICKBAIT = RGBColor(0xE0, 0x7A, 0x1F)
COL_PREGUNTA = RGBColor(0x1D, 0x6F, 0xB0)

FONS_NOTICIA = RGBColor(0xF2, 0xF3, 0xF5)
FONS_FALSA = RGBColor(0xFB, 0xEA, 0xE8)
FONS_VERDADERA = RGBColor(0xE8, 0xF5, 0xE9)
FONS_CLICKBAIT = RGBColor(0xFD, 0xF2, 0xE3)

# ---------------------------------------------------------------- 30 notícies
# verdict: "FALSA" | "VERDADERA" | "CLICKBAIT" (verdadera amb titular clickbait)


def N(verdict, titular, canal, data, resum, pistes, font, url):
    return dict(verdict=verdict, titular=titular, canal=canal, data=data,
                resum=resum, pistes=pistes, font=font, url=url)


NOTICIES = [
    # ---------- 20 buls (mostrats com circulaven)
    N("FALSA",
      "«Com a metge, recomano aquest producte natural a tots els meus pacients»",
      "Vídeo viral a Instagram", "estiu 2026",
      "Un suposat metge recomana un producte sense autorització sanitària en un vídeo amb milers de reproduccions.",
      ["Els suposats metges no apareixen a cap col·legi professional ni registre oficial.",
       "Mira-hi de prop: mans, orelles i fons de la consulta tenen errors típics de la IA (dits de més, text distorsionat).",
       "Els productes que recomanen no tenen autorització sanitària."],
      "Maldita.es", "https://maldita.es/investigaciones/20260727/medicos-generados-con-ia-instagram-productos-sin-autorizacion/"),
    N("FALSA",
      "«Seguridad Social: tiene una modificación pendiente en su expediente de pensión»",
      "Correu electrònic", "novembre 2026",
      "Un correu que imita la Seguretat Social demana obrir un enllaç per «revisar» l'expedient de pensió.",
      ["El remitent imita la Seguretat Social però l'adreça no és oficial.",
       "Usa urgència i amenaces perquè cliquis l'enllaç.",
       "La TGSS no demana mai dades personals ni bancàries a través d'enllaços en correus."],
      "Maldita.es", "https://maldita.es/desinfo/20261116/correo-electronico-de-la-seguridad-social-alertando-de-una-modificacion-en-el-expediente-de-pension/"),
    N("FALSA",
      "«Seg Social: Tiene una actualización pendiente para la adaptación energética 2026»",
      "SMS", "octubre 2026",
      "Un SMS porta a una web falsa que demana el DNI i després les dades bancàries per atorgar una «prestació» energètica.",
      ["La web falsa demana primer el DNI i després les dades bancàries.",
       "La TGSS no gestiona ajuts d'energia: els gestionen les comunitats autònomes (alerta INCIBE-2026-566).",
       "Comprova sempre l'adreça real: la seu oficial és seguridad-social.es."],
      "Maldita.es", "https://maldita.es/desinfo/20261001/la-seguridad-social-avisa-de-una-actualizacion-pendiente-para-la-adaptacion-energetica-2026/"),
    N("FALSA",
      "«Hemos localizado una prestación pendiente de revisión: consulte el detalle antes de solicitar el abono (305,85 €)»",
      "SMS i correu electrònic", "agost 2026",
      "Missatge que suplanta la Seguretat Social amb un import exacte per fer-lo creïble i robar les dades bancàries.",
      ["El missatge inclou un import exacte (305,85 €) per semblar creïble.",
       "La web demana dades bancàries per «abonar» la prestació: mai cal fer això.",
       "Cap administració et demana dades bancàries per un enllaç d'SMS."],
      "Maldita.es", "https://maldita.es/desinfo/20260820/hemos-localizado-una-prestacion-pendiente-de-revision-consulte-el-detalle-de-la-estimacion-antes-de-solicitar-el-abono/"),
    N("FALSA",
      "«ALERTA: nova estafa amb cables USB-C per tota Espanya! Difon-ho als teus grups»",
      "Missatge en cadena", "novembre 2026",
      "Una alarma viral sobre un frau generalitzat amb cables USB-C que cap font oficial ha confirmat a Espanya.",
      ["Cap font oficial (INCIBE, policies) ha confirmat casos d'aquesta estafa a Espanya.",
       "El bulo circula amb capturades i missatges en cadena sense fonts verificables.",
       "Abans de compartir una alarma, busca-la a fonts oficials o a verificadors."],
      "VerificaRTVE", "https://www.rtve.es/noticias/20261106/estafa-cables-usb-espana-baiting-protegerte/17303009.shtml"),
    N("FALSA",
      "«INDRA fa el recompte dels vots: el pucherazo està servit»",
      "Publicació a xarxes socials", "tardor 2026",
      "Publicacions que acusen l'empresa Indra de fer el recompte electoral i manipular els resultats del 29N.",
      ["El recompte el fan les meses electorals amb els seus interventors (LOREG, art. 95).",
       "Indra només transmet les dades que les meses fan públiques.",
       "Aquest mateix bulo apareix a cada elecció des de fa anys."],
      "VerificaRTVE", "https://www.rtve.es/noticias/20261008/elecciones-generales-29n-bulo-indra-votos-adelanto/17259465.shtml"),
    N("FALSA",
      "«PROHIBIT fer fotos a les actes electorals: t'ho pots carregar»",
      "Missatge de WhatsApp", "29-N 2026",
      "Missatges que asseguren que fotografiar l'acta electoral és il·legal.",
      ["L'acta es pot fotografiar un cop és pública i penjada a l'exterior del col·legi electoral (LOREG, art. 98.1).",
       "Els missatges amb aquesta «prohibició» no citen cap norma ni font oficial."],
      "VerificaRTVE", "https://www.rtve.es/noticias/20261129/desinformacion-29n-falsa-retencion-resultados-bulo-indra-teorias/17336109.shtml"),
    N("FALSA",
      "«Miren com han posat les paperetes a la taula: ho tenen tot preparat per confondre'ns»",
      "Foto viral a xarxes", "29-N 2026",
      "Fotos de les taules de paperetes que suggereixen una col·locació intencionada per induir a error els votants.",
      ["L'ordre de les paperetes sobre la taula segueix l'ordre de proclamació oficial de les candidatures.",
       "Que hi hagi més paperetes d'una candidatura és normal: cada elector hi posa les que vol."],
      "VerificaRTVE", "https://www.rtve.es/noticias/20261129/desinformacion-29n-falsa-retencion-resultados-bulo-indra-teorias/17336109.shtml"),
    N("FALSA",
      "«Le Monde: el PSOE guanyaria les eleccions del 29N»",
      "Captura de suposat article", "28-N 2026",
      "Captures d'un suposat article de Le Monde amb enquestes que donaven la victòria al PSOE.",
      ["Le Monde no ha publicat cap enquesta així: la captura no coincideix amb el web real del diari.",
       "A Espanya, els sondejos no es poden publicar els darrers dies abans de la votació.",
       "Comprova sempre l'origen de les captures: cap mitjà citat reconeix la publicació."],
      "Newtral / VerificaRTVE", "https://www.newtral.es/bulo-le-monde-psoe-elecciones/20261129/"),
    N("FALSA",
      "«Dona socialista a laSexta: «Votaré en blanc perquè m'han decebut»»",
      "Vídeo viral", "18/11/2026",
      "Vídeo d'una suposada entrevistada de laSexta dient que votaria en blanc: generat amb intel·ligència artificial.",
      ["El micròfon no té el logo oficial de laSexta.",
       "El vídeo el va pujar el compte «Jaranor Films», no cap mitjà.",
       "La pròpia eina de Meta indica que el vídeo ha estat generat amb IA."],
      "Newtral", "https://www.newtral.es/mujer-voto-blanco/20261118/"),
    N("FALSA",
      "«L'Estat sap per qui votes: et geolocalitzen el mòbil al col·legi electoral»",
      "Publicació viral", "27/11/2026",
      "Bulo que assegura que la ubicació del telèfon permet saber qui va a votar i el sentit del vot.",
      ["El vot és secret: no existeix cap registre que connecti una persona amb la seva papereta.",
       "El vot presencial es fa amb paper, sense cap identificació digital.",
       "Cap llei ni informe oficial recolza aquesta afirmació."],
      "Newtral", "https://www.newtral.es/geolocalizacion-moviles-votos/20261127/"),
    N("FALSA",
      "«Ibai Llanos amb la samarreta del PSOE: fins i tot els streamers ho tenen clar»",
      "Foto viral a xarxes", "28/11/2026",
      "Foto de l'streamer amb una samarreta del PSOE reutilitzada en plena campanya electoral.",
      ["La foto original és de la Gamergy de desembre de 2014, amb la samarreta roja oficial de l'esdeveniment.",
       "Les sigles del PSOE no s'ajusten a les arrugues de la roba: és un muntatge digital."],
      "Newtral", "https://www.newtral.es/ibai-psoe-imagen-elecciones-29n/20261128/"),
    N("FALSA",
      "«Marcos Llorente: «No votaré el 29N»»",
      "Vídeo de TikTok", "30/11/2026",
      "Vídeo del futbolista suposadament renunciant a votar: un muntatge a partir d'un vídeo d'una altra persona.",
      ["El vídeo original és d'una altra persona a TikTok.",
       "La cara i la veu han estat substituïdes: és un deepfake.",
       "Cap mitjà esportiu va recollir cap declaració així del futbolista."],
      "Newtral", "https://www.newtral.es/video-marcos-llorente-voto-29n-falso/20261130/"),
    N("FALSA",
      "«Abascal: «Enviaré voluntarios españoles a combatir con Israel contra Irán»»",
      "Portada compartida a xarxes", "20/11/2026",
      "Una suposada portada de periòdic amb una declaració d'Abascal que no existeix, amb una foto d'arxiu de 2024.",
      ["La foto és real però és de maig de 2024: Santiago Abascal amb Benjamí Netanyahu.",
       "El muntatge imita el disseny d'una portada d'El País.",
       "No existeix cap declaració d'Abascal enviant «voluntaris» espanyols."],
      "Maldita.es", "https://maldita.es/desinfo/20261120/abascal-enviar-voluntarios-espanoles-combatir-israel-iran-vox-gana-elecciones-2027/"),
    N("FALSA",
      "«Un toro destrossa una furgoneta del PSOE en plena campanya»",
      "Vídeo viral", "29/11/2026",
      "Vídeo d'un toro atacant una suposada furgoneta electoral del PSOE que va circular com si fos recent.",
      ["El vídeo original és d'un festeig taurí a Peñalver (Guadalajara), el novembre de 2016.",
       "Al vídeo original la furgoneta és negra, no duu cap sigla del PSOE."],
      "Newtral", "https://www.newtral.es/toro-furgoneta-psoe-29n/20261129/"),
    N("FALSA",
      "«Així arriba la pastera al port de Ceuta: imatges d'avui mateix»",
      "Vídeo viral", "juliol 2026",
      "Vídeo d'una suposada arribada massiva de persones migrants a Ceuta gravat en realitat a un altre port.",
      ["El vídeo es va gravar al port de Beni Ensar (Nador, Marroc), no a Ceuta.",
       "Es va reutilitzar fora de context durant la crisi migratòria de juliol de 2026.",
       "Compara sempre lloc i data: busca imatges d'arxiu de la zona."],
      "Maldita.es (especial Ceuta)", "https://maldita.es/desinfo/20260731/bulos-desinformaciones-y-contexto-sobre-la-crisis-migratoria-en-ceuta-en-julio-de-2026/"),
    N("FALSA",
      "«Ja hi han construït dues plantes a la platja del Trampolí de Ceuta»",
      "Foto viral a xarxes", "setembre 2026",
      "Foto retallada i manipulada d'una construcció suposadament il·legal a la platja del Trampolí.",
      ["La foto és una manipulació a partir d'una imatge d'EFE de la platja del Trampolí (6 de setembre de 2026).",
       "Comparar-la amb la foto original d'agència revela l'edició.",
       "Les versions manipulades solen perdre resolució i tenir vores mal retallades."],
      "Maldita.es (recopilatori Ceuta)", "https://maldita.es/desinfo/20260731/bulos-desinformaciones-y-contexto-sobre-la-crisis-migratoria-en-ceuta-en-julio-de-2026/"),
    N("FALSA",
      "«Portada d'El País: l'Estat retalla més de la meitat la prevenció d'incendis»",
      "Portada compartida a xarxes", "24/07/2026",
      "Un muntatge altera la portada real d'El País per difondre xifres enganyoses en plena campanya contra els incendis.",
      ["La portada real del 24/7/2026 parlava d'una altra informació.",
       "Les xifres del muntatge (423 M€ davant 181 M€) no estan recolzades per cap font.",
       "Pots comprovar les portades reals a les hemeroteques digitals dels diaris."],
      "Maldita.es", "https://maldita.es/desinfo/20260727/portada-de-el-pais-dice-que-el-estado-recorta-mas-de-la-mitad-su-aportacion-a-la-prevencion-de-incendios/"),
    N("FALSA",
      "«Les renovables: incendis, olivers morts i apagades — la veritat que no t'expliquen»",
      "Gràfic viral", "2025–2026",
      "Narratives i gràfics que atribueixen falsament incendis, danys agraris o apagades a les energies renovables.",
      ["Incendis, danys a l'olivar i apagades s'usen com a «palanques» per fabricar buls contra les renovables.",
       "Busca sempre les dades oficials (Red Eléctrica, AEMET) abans de creure les atribucions.",
       "Compara el que diu el bulo amb els informes tècnics de la zona."],
      "El Periódico de la Energía", "https://elperiodicodelaenergia.com/incendios-olivos-y-apagones-principales-palancas-para-fabricar-desinformaciones-y-bulos-contra-las-renovables/"),
    N("FALSA",
      "«El planeta s'està refredant: les dades que els mitjans t'amaguen»",
      "Infografia viral", "2025",
      "Infografies que afirmen que el clima global s'està refredant, tergiversant les dades reals.",
      ["La NOAA i l'OMM confirmen que la temperatura global continua pujant.",
       "2025 és un dels anys més càlids registrats: no hi ha cap «refredament».",
       "Distingeix temps (un mes fred) de clima (tendència de dècades)."],
      "Factchequeado", "https://factchequeado.com/verificaciones/20250701/falso-planeta-enfriando-cambio-climatico-no-funciona/"),
    # ---------- 5 verdaderes sorprenents
    N("VERDADERA",
      "Bisontes para ayudar a prevenir incendios en un pueblo de Guadalajara",
      "Revista Jara y Sedal", "2026",
      "A Recuenco (Guadalajara), un municipi d'uns 80 habitants, utilitzen bisontes per gestionar el terreny i prevenir incendis forestals.",
      ["El bisont europeu va habitar la península Ibèrica fins fa segles: la seva reintroducció està documentada.",
       "Pasturant i trepitjant el sotabosc, redueixen el combustible que alimenta els grans incendis.",
       "La notícia és d'un mitjà especialitzat en natura i cita fonts locals verificables."],
      "Revista Jara y Sedal", "https://revistajaraysedal.es/bisontes-recuenco-guadalajara-incendios/"),
    N("VERDADERA",
      "El «día sin sombra»: el curioso fenómeno cenital explicado",
      "OKDIARIO – Ciencia", "maig 2026",
      "Quan el sol passa exactament pel zenit, els objectes no projecten cap ombra visible: un fenomen astronòmic real i calculable.",
      ["És un fet astronòmic predictible: passa en dates concretes segons la latitud de cada lloc.",
       "Es pot comprovar experimentalment el mateix dia amb un pal i un cronòmetre.",
       "L'article explica la física del fenomen: no és cap esdeveniment inexplicable."],
      "OKDIARIO – Ciencia", "https://okdiario.com/ciencia/dia-sin-sombra-mayo-2026-16797894"),
    N("VERDADERA",
      "Descubren en España las primeras herramientas hechas con huesos de ballena (tienen 20.000 años)",
      "Muy Interesante", "maig 2025",
      "Un equip internacional ha identificat al golf de Biscaia les eines més antigues conegudes fabricades amb ossos de balena.",
      ["L'estudi (UAB, CNRS i Universitat de Columbia Britànica) usa datació per radiocarboni i espectrometria de masses (ZooMS).",
       "S'han analitzat 83 eines òssies i uns 90 ossos més en coves i abrics del golf de Biscaia.",
       "S'hi han identificat almenys cinc espècies de cetacis; els humans les aprofitaven de balenes varades."],
      "Muy Interesante", "https://www.muyinteresante.com/historia/descubren-herramientas-paleoliticas-huesos-ballena-costa-cantabrica.html"),
    N("VERDADERA",
      "El sorprendente hallazgo arqueológico en España: una tumba de 5.000 años con tesoros",
      "¡HOLA!", "24/05/2026",
      "Al sud d'Espanya s'ha excavat una tomba megalítica de fa 5.000 anys amb ofrenes d'ivori, ambre i petxines.",
      ["El jaciment ha estat excavat per arqueòlegs professionals, amb datacions documentades.",
       "Els materials exòtics (ivori, ambre) són coherents amb les xarxes d'intercanvi del III mil·lenni aC.",
       "Troballes semblants estan documentades en altres monuments megalítics del sud d'Europa."],
      "¡HOLA!", "https://www.hola.com/al-dia/20260524889331/el-sorprendente-hallazgo-arqueologico-en-espana-una-tumba-de-5000-anios-con-tesoros/"),
    N("VERDADERA",
      "Compra una pintura en una subasta online por intuición y descubre que es un Rubens",
      "El Confidencial", "12/01/2026",
      "Una persona compra una pintura en una subhasta en línia per intuïció i resulta ser un Rubens.",
      ["L'obra va ser analitzada per experts i documentada abans de confirmar-ne l'atribució.",
       "Històries semblants de «tresors» trobats en subhastes online estan documentades a la història de l'art.",
       "La notícia cita fonts de la casa de subhastes i d'especialistes."],
      "El Confidencial", "https://www.elconfidencial.com/cultura/2026-01-12/sorprendente-hallazgo-subasta-online-compra-pintura-descubre-rubens-1qrt_4282477/"),
    # ---------- 5 verdaderes amb titular clickbait
    N("CLICKBAIT",
      "Los astrónomos no dan crédito: descubren un posible planeta enano... que llevaba 10 años saliendo en las fotos sin que nadie lo notase",
      "OKDIARIO – Ciencia", "2026",
      "Titular amb expressió de xoc per explicar el descobriment real de l'objecte 2026 ED138, d'un diàmetre estimat de fins a 1.500 km.",
      ["«No dan crédito» és un recurs emocional, però l'article cita l'objecte, el seu diàmetre i les dades tècniques.",
       "Trobar objectes en imatges d'arxiu és habitual en astronomia: el cel és enorme i els objectes són lents.",
       "Hi ha signatura i font científica: la notícia no demana compartir ni espanta ningú."],
      "OKDIARIO – Ciencia", "https://okdiario.com/ciencia/astronomos-no-dan-credito-descubren-posible-planeta-enano-hasta-1500-km-diametro-que-llevaba-10-anos-saliendo-fotos-sin-que-nadie-lo-notase-21283895/amp"),
    N("CLICKBAIT",
      "Los arqueólogos no dan crédito: desentierran en una obra en Hungría un tesoro Celta de monedas de plata de hace 2.000 años",
      "Vozpópuli – Ciencia", "2026",
      "Recurs emocional («no dan crédito», «tesoro») per presentar una excavació arqueològica real a Hongria.",
      ["L'excavació amb monedes de plata de fa 2.000 anys a Hongria és real i documentada.",
       "«Tesoro» i «no dan crédito» atreuen clics, però la informació és contrastable.",
       "La diferència amb un bulo: hi ha lloc, data, investigadors i institució que ho recolza."],
      "Vozpópuli – Ciencia", "https://www.vozpopuli.com/ciencia/los-arqueologos-no-dan-credito-desentierran-en-una-obra-en-hungria-un-tesoro-celta-de-monedas-de-plata-de-hace-2000-anos.html"),
    N("CLICKBAIT",
      "Es oficial: esto es lo que pasa si te ha tocado como suplente en una mesa electoral",
      "La Razón – Actualidad", "17/11/2026",
      "La fórmula «Es oficial: això és el que passa si...» reté la informació per forçar el clic.",
      ["«Es oficial:» és un patró clàssic de clickbait que amaga el contingut darrere del titular.",
       "Darrere hi ha una explicació normativa real sobre les meses electorals del 29N.",
       "Davant d'aquests titulars, cal preguntar-se: què passa exactament? i qui ho diu?"],
      "La Razón – Actualidad", "https://www.larazon.es/actualidad/oficial-esto-que-pasa-tocado-como-suplente-mesa-electoral-acudes-citacion-29n-p7m_202611176afacdfcd3bddc0868b31513.html"),
    N("CLICKBAIT",
      "EE UU analiza los posibles daños tras la detonación de todas sus reservas de un compuesto explosivo en Iowa",
      "El País – Internacional", "25/11/2026",
      "El volum de la frase («totes les reserves», «compost explosiu») pot sonar a catàstrofe imminent.",
      ["Es tracta d'una detonació CONTROLADA per seguretat, davant el risc de deteriorament del material.",
       "Titular gran i paraules fortes poden fer semblar un accident el que és una decisió planificada.",
       "El mitjà és contrastat i l'article contextualitza la decisió militar."],
      "El País – Internacional", "https://elpais.com/us/2026-11-25/el-ejercito-de-estados-unidos-se-prepara-para-detonar-sus-reservas-de-un-compuesto-explosivo-en-iowa.html"),
    N("CLICKBAIT",
      "Multa por difundir la foto de un oso pardo hecha con inteligencia artificial",
      "3Cat – El matí", "05/11/2026",
      "Sembla l'argument d'una fake news o d'una broma viral amb IA, però és un cas real amb sanció.",
      ["És un cas real comentat a la secció «Real o fals?» d'El matí (3Cat, 05/11/2026).",
       "El segment explica l'origen de la imatge i la sanció aplicada.",
       "Lliçó actual: difondre imatges generades amb IA presentades com a reals pot tenir conseqüències legals."],
      "3Cat – El matí (05/11/2026)", "https://www.3cat.cat/3cat/el-mati-de-7-a-8-h-hora-informativa-05112026/audio/1296551/"),
]

# ---------------------------------------------------------------- barreja (ordre fix)
random.Random(42).shuffle(NOTICIES)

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


def estil_veredicte(verdict):
    if verdict == "FALSA":
        return "FALSA", COL_FALSA, FONS_FALSA
    if verdict == "VERDADERA":
        return "VERDADERA", COL_VERDADERA, FONS_VERDADERA
    return "VERDADERA (titular clickbait)", COL_CLICKBAIT, FONS_CLICKBAIT


# ---------------------------------------------------------------- 1. Portada
s = prs.slides.add_slide(BLANK)
fons(s, COL_FOSC)
tf = caja(s, 1.0, 2.2, 11.3, 3.2)
paragraf(tf, "Verifica la notícia", 54, COL_BLANC, bold=True, first=True, align=PP_ALIGN.CENTER)
paragraf(tf, "Verdadera o falsa?", 40, COL_GROC, bold=True, align=PP_ALIGN.CENTER)
tf2 = caja(s, 1.0, 5.6, 11.3, 1.0)
paragraf(tf2, "Joc de fact-checking per a l'aula · 30 notícies barrejades: 20 buls reals + 10 notícies verdaderes",
         18, RGBColor(0xB8, 0xC0, 0xD0), first=True, align=PP_ALIGN.CENTER)

# ---------------------------------------------------------------- 2. Normes
s = prs.slides.add_slide(BLANK)
fons(s, RGBColor(0xF7, 0xF8, 0xFA))
tf = caja(s, 0.9, 0.5, 11.5, 0.9)
paragraf(tf, "Com funcionarà el joc", 32, COL_TEXT, bold=True, first=True)
tf = caja(s, 0.9, 1.6, 11.5, 5.4)
normes = [
    "1. Cada notícia té DUES diapositives: primer la veus tal com va circular per internet (sense pistes), després veuràs la solució.",
    "2. Les 30 notícies estan BARREJADES: poden ser buls o notícies verdaderes, i no sabràs què toca.",
    "3. Quan aparegui una notícia, cada equip ha de decidir: VERDADERA o FALSA (i per què).",
    "4. Després de la votació, passeu a la diapositiva següent: el VEREDICTE amb les pistes i la font que ho verifica.",
    "5. Hi ha tres tipus de notícies amagades: buls, verdaderes sorprenents i verdaderes amb titular clickbait.",
    "6. Es puntua encertar, però també justificar la resposta amb arguments verificables.",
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
    paragraf(tf, n, 17, COL_TEXT, bold=bold, first=first, space_after=7)
    first = False


# ---------------------------------------------------------------- notícia (diapositiva 1 de 2)
def diapositiva_noticia(idx, n):
    s = prs.slides.add_slide(BLANK)
    fons(s, FONS_NOTICIA)
    bar = s.shapes.add_shape(1, Inches(0), Inches(0), prs.slide_width, Inches(0.5))
    bar.fill.solid()
    bar.fill.fore_color.rgb = COL_FOSC
    bar.line.fill.background()
    tfb = bar.text_frame
    tfb.word_wrap = True
    paragraf(tfb, f"  Notícia {idx} de {len(NOTICIES)}", 13, COL_BLANC, bold=True, first=True)

    # targeta tipus publicació / article
    card = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1.3), Inches(0.95), Inches(10.7), Inches(4.9))
    card.fill.solid()
    card.fill.fore_color.rgb = COL_BLANC
    card.line.color.rgb = RGBColor(0xD0, 0xD5, 0xDC)
    card.line.width = Pt(1.5)
    card.shadow.inherit = False

    tf = caja(s, 1.8, 1.25, 9.7, 0.6)
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = n["canal"]
    r.font.size = Pt(15)
    r.font.bold = True
    r.font.color.rgb = COL_PREGUNTA
    r2 = p.add_run()
    r2.text = "   ·   " + n["data"]
    r2.font.size = Pt(13)
    r2.font.color.rgb = COL_GRIS

    mida = 30 if len(n["titular"]) < 80 else (24 if len(n["titular"]) < 140 else 20)
    tf = caja(s, 1.8, 2.05, 9.7, 2.4)
    paragraf(tf, n["titular"], mida, COL_TEXT, bold=True, first=True)

    tf = caja(s, 1.8, 4.5, 9.7, 1.1)
    paragraf(tf, n["resum"], 15, COL_GRIS, first=True)

    tf = caja(s, 1.3, 6.2, 10.7, 0.9)
    paragraf(tf, "❓  VERDADERA o FALSA?  Discuteix-ho i vota!", 22, COL_PREGUNTA, bold=True, first=True, align=PP_ALIGN.CENTER)


# ---------------------------------------------------------------- solució (diapositiva 2 de 2)
def diapositiva_solucio(idx, n):
    veredicte, color_v, fons_v = estil_veredicte(n["verdict"])
    s = prs.slides.add_slide(BLANK)
    fons(s, fons_v)
    bar = s.shapes.add_shape(1, Inches(0), Inches(0), prs.slide_width, Inches(0.9))
    bar.fill.solid()
    bar.fill.fore_color.rgb = color_v
    bar.line.fill.background()
    tfb = bar.text_frame
    tfb.word_wrap = True
    paragraf(tfb, f"  Solució de la notícia {idx}:  {veredicte}", 26, COL_BLANC, bold=True, first=True)

    tf = caja(s, 0.7, 1.15, 11.9, 0.8)
    paragraf(tf, n["titular"][:130] + ("..." if len(n["titular"]) > 130 else ""),
             15, COL_GRIS, first=True)

    tf = caja(s, 0.7, 2.05, 11.9, 3.9)
    paragraf(tf, "PISTES", 18, color_v, bold=True, first=True)
    for pist in n["pistes"]:
        paragraf(tf, "· " + pist, 17, COL_TEXT, space_after=6)

    tf = caja(s, 0.7, 6.35, 11.9, 0.95)
    p = tf.paragraphs[0]
    p.space_after = Pt(2)
    r = p.add_run()
    r.text = "Comprova-ho a: "
    r.font.size = Pt(15)
    r.font.bold = True
    r.font.color.rgb = COL_TEXT
    r2 = p.add_run()
    r2.text = n["font"]
    r2.font.size = Pt(15)
    r2.font.bold = True
    r2.font.color.rgb = color_v
    p2 = tf.add_paragraph()
    r3 = p2.add_run()
    r3.text = n["url"]
    r3.font.size = Pt(12)
    r3.font.color.rgb = COL_GRIS


# ---------------------------------------------------------------- generar totes les diapositives
for i, n in enumerate(NOTICIES, start=1):
    diapositiva_noticia(i, n)
    diapositiva_solucio(i, n)

# ---------------------------------------------------------------- debat final: clickbait vs fake news
s = prs.slides.add_slide(BLANK)
fons(s, COL_FOSC)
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
print("Ordre de les notícies (veredicte):")
for i, n in enumerate(NOTICIES, 1):
    print(f"  {i:2d}. [{n['verdict']}] {n['titular'][:60]}")
