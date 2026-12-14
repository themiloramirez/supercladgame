"""Genera las páginas de supercladgame.com a partir de FB_sync_ES_EN.xlsx."""
import html, openpyxl, os

XLSX = "/mnt/user-data/uploads/[la sirena viene hacia mi]/FB_sync_ES_EN.xlsx"
OUT = "/home/claude/site"
e = html.escape

ws = openpyxl.load_workbook(XLSX, data_only=True)["FB"]
rows = list(ws.iter_rows(values_only=True))
H = {k: i for i, k in enumerate(rows[0])}
R = rows[1:]
def col(r, k): return r[H[k]]

seres_es, seres_en = R[0:12], R[12:24]
est_es, est_en = R[0:4], R[4:8]
ins_es, ins_en = R[0:3], R[4:7]          # se omite «Für Bellisa» (dedicatoria privada)

FUENTES = ('<link rel="preconnect" href="https://fonts.googleapis.com">'
           '<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>'
           '<link href="https://fonts.googleapis.com/css2?family=Cormorant+Garamond:wght@600;700'
           '&family=EB+Garamond:ital@0;1&display=swap" rel="stylesheet">')

def cabeza(titulo, desc, raiz, extra="", og="og_inicio.jpg", ruta=""):
    return f"""<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{e(titulo)}</title>
<meta name="claude:search" content="Sitio web sencillo de SuperClad, una plataforma de juegos de cartas: inicio con quiénes somos, principios y contacto; página de dinosaurios y página de seres fantásticos con reglas y galería de cartas estilo Art Nouveau. Bilingüe español e inglés en la página de seres.">
<meta name="description" content="{e(desc)}">
<meta property="og:title" content="{e(titulo)}">
<meta property="og:description" content="{e(desc)}">
<meta property="og:image" content="https://supercladgame.com/img/colectivas/{og}">
<meta property="og:url" content="https://supercladgame.com/{ruta}">
<meta name="twitter:card" content="summary_large_image">
<link rel="icon" href="{raiz}img/marca/C_plumas.png">
{FUENTES}
<link rel="stylesheet" href="{raiz}estilo.css">
{extra}
</head>"""

def barra(raiz, actual, extra=""):
    def a(href, txt, k):
        cur = ' aria-current="page"' if k == actual else ""
        return f'<a href="{raiz}{href}"{cur}>{txt}</a>'
    return f"""<header class="barra"><div class="envoltura">
<a class="marca-chica" href="{raiz}">SUPERCLAD</a>
<nav>{a("", "Inicio", "inicio")}{a("dinos/", "Dinos", "dinos")}{a("seres/", "Seres", "seres")}{extra}</nav>
</div></header>"""

def logo(raiz, c):
    return f'<h1 class="logo" aria-label="SuperClad"><span>SUPER</span><img src="{raiz}img/marca/{c}.png" alt=""><span>LAD</span></h1>'

PIE = '<footer><div class="envoltura">© 2026 Camilo Ramírez · Medellín · <a href="mailto:hola@supercladgame.com">hola@supercladgame.com</a></div></footer>'


# ---------- ORNAMENTOS SVG ----------
def _svg(cls, cuerpo, titulo):
    return f'<svg class="el {cls}" viewBox="0 0 48 48" role="img" aria-label="{titulo}">{cuerpo}</svg>'
P = 'pathLength="1"'
ELEMENTOS = [
  _svg("planta", f'<g class="mece"><path {P} d="M24 44C24 34 23.5 26 24 15"/><path {P} d="M24 31C18.5 30 15 26 15 21C20 21 23.5 25 24 31Z"/><path {P} d="M24 25C29.5 24 33 20 33 15C28 15 24.5 19 24 25Z"/><path {P} d="M24 15C21 12.5 21 8.5 24 6C27 8.5 27 12.5 24 15Z"/></g><path {P} d="M15 44H33"/>', "Planta"),
  _svg("agua", f'<g class="olas"><path {P} d="M-12 18q4.5-5 9 0t9 0t9 0t9 0t9 0t9 0t9 0"/><path {P} d="M-12 26q4.5-5 9 0t9 0t9 0t9 0t9 0t9 0t9 0"/><path {P} d="M-12 34q4.5-5 9 0t9 0t9 0t9 0t9 0t9 0t9 0"/></g>', "Agua"),
  _svg("llama", f'<g class="respira"><path {P} d="M24 44C14.5 44 11.5 35 15 28.5C17 24.5 20 22 20 15.5C26 19.5 27 24.5 26.2 28C28 26.5 29 23.5 29 21C35 27 36 35 33 40C31 42.8 28 44 24 44Z"/><path {P} d="M24 41.5C20.5 41.5 19.3 38 21 35C22 33.2 24 32 24 29C27 32 28 35.5 27.2 38.5C26.6 40.5 25.5 41.5 24 41.5Z"/></g>', "Fuego"),
  _svg("copo", '<g class="gira">' + "".join(f'<g transform="rotate({a} 24 24)"><path {P} d="M24 24V6M24 11l-4-4M24 11l4-4M24 17l-3.5-3M24 17l3.5-3"/></g>' for a in range(0,360,60)) + '</g>', "Nieve"),
]

ASTEROIDE = """<div class="asteroide" aria-hidden="true"><svg viewBox="0 0 220 12"><defs><linearGradient id="cola" x1="0" x2="1"><stop offset="0" stop-color="#ffd9a0" stop-opacity="0"/><stop offset="1" stop-color="#fff3df"/></linearGradient></defs><path d="M0 6L206 3.2A2.8 2.8 0 0 1 206 8.8Z" fill="url(#cola)"/><circle cx="208" cy="6" r="3.2" fill="#fff8ec"/></svg></div><div class="destello" aria-hidden="true"></div>
<script>
(function(){
  if(matchMedia('(prefers-reduced-motion: reduce)').matches) return;
  var a=document.querySelector('.asteroide'), d=document.querySelector('.destello');
  function caer(){
    a.classList.remove('cae'); d.classList.remove('brilla'); void a.offsetWidth;
    a.classList.add('cae'); d.classList.add('brilla');
  }
  setInterval(caer, 66000);   // 66 segundos, por los 66 millones de años
})();
</script>"""

# ---------- INICIO ----------
inicio = cabeza("SuperClad · juegos de fantasía científica",
                "SuperClad hace juegos de cartas y libros con rigor y fantasía: dinosaurios, mitos y lo que venga.", "") + f"""
<body>
{barra("", "inicio")}
<main>
<section class="portada envoltura">
{logo("", "C_plumas")}
<p class="lema">Juegos serios de fantasía científica</p>
</section>

<section class="envoltura" aria-label="Colecciones">
<div class="puertas">
<a class="puerta" href="dinos/"><img src="img/colectivas/dinos.jpg" alt="Tyrannosaurus, Triceratops y Ankylosaurus en Hell Creek mientras cae el asteroide" style="object-position:45% 50%"><span><b>Dinos</b><i>48 dinosaurios, 6 bandos, cero relleno</i></span></a>
<a class="puerta" href="seres/"><img src="img/colectivas/seres.jpg" alt="Los doce seres fantásticos en un paisaje de las cuatro estaciones"><span><b>Seres</b><i>Mitos para jugar y leer</i></span></a>
</div>
</section>

<section class="seccion envoltura estrecho" id="quienes">
<p class="ornamento">✦ ✦ ✦</p>
<h2>Quiénes somos</h2>
<p>SuperClad nació en Medellín de unas cuantas obsesiones: el juego como diversión, aprendizaje y formación; lo fantástico de la ciencia y lo científico de lo fantástico; y las ganas de pasarles a las nuevas generaciones lo aprendido en toda una vida.</p>
<p>Hacemos juegos, cuentos y libros propios, y nos exigimos ser rigurosos sin renunciar al drama ni al espectáculo. Todo entra por los ojos, pero esperamos que se quede en la mente.</p>
<p>Somos, de momento, un taller pequeño. Pensamos y auditamos cada cosa con ayuda de la inteligencia artificial y de la natural. Creemos en el pasado (el Mesozoico y el mítico), en el presente (la IA) y en el futuro (las nuevas generaciones). Hacemos productos ciberartesanales con lo mejor de cada forma del saber.</p>
</section>

<section class="seccion envoltura" id="principios">
<h2 style="text-align:center">Principios</h2>
<div class="principios">
<div><h3>Juego serio, no postdoc</h3><p>Rigor sí, pedantería no. Donde la ciencia discute, elegimos lo razonable y seguimos jugando.</p></div>
<div><h3>Fantasía científica</h3><p>No somos un documental. Un eclipse sobre un saurópodo no quedó registrado en ningún fósil, pero pudo pasar: con eso basta.</p></div>
<div><h3>Ciencia, drama y espectáculo</h3><p>Las tres a la vez, sin sacrificar ninguna. Si una carta no emociona, no está terminada.</p></div>
<div><h3>No siempre gana el más fuerte</h3><p>A veces gana el más astuto, el más valiente o el más raro. Como en la evolución y como en la vida.</p></div>
</div>
</section>

<section class="seccion envoltura estrecho" id="contacto" style="text-align:center">
<h2>Contacto</h2>
<p>Tiendas, colegios, curiosos y paleontólogos indignados:<br><a href="mailto:hola@supercladgame.com">hola@supercladgame.com</a></p>
<p><span class="obra">Sitio en construcción</span></p>
</section>
</main>
{PIE}
</body>
</html>
"""

# ---------- DINOS ----------
DINOS = ["triceratops", "velociraptor", "brachiosaurus", "parasaurolophus",
         "ankylosaurus", "therizinosaurus", "archaeopteryx", "amargasaurus"]
gal = "\n".join(f'<figure><img src="../img/dinos/{d}.jpg" alt="{d.capitalize()}" loading="lazy"><figcaption>{d.capitalize()}</figcaption></figure>' for d in DINOS)
dinos = cabeza("SuperClad · Dinos", "SuperClad: juego de cartas de dinosaurios con rigor científico. 48 géneros, 6 bandos.", "../", og="og_dinos.jpg", ruta="dinos/") + f"""
<body class="dinos">
{barra("../", "dinos")}
<main>
<section class="portada envoltura">
{logo("../", "C_plumas")}
<p class="lema">48 dinosaurios · 6 bandos · un poco de caos del Cretácico</p>
<p style="margin-top:18px"><span class="obra">En construcción</span></p>
</section>
<figure class="colectiva envoltura"><img src="../img/colectivas/dinos.jpg" alt="Tyrannosaurus, Triceratops, Ankylosaurus y Torosaurus en Hell Creek ven pasar el asteroide"><figcaption>Hell Creek, la última tarde del Cretácico</figcaption></figure>
<section class="seccion envoltura estrecho">
<p>SuperClad es un juego de cartas al estilo de las batallas de valores: eliges un número de tu carta y retas a la otra. La diferencia es que cada valor sale de la literatura científica, y cada empate se resuelve con una pregunta de verdadero o falso escrita al reverso.</p>
<p>Seis bandos de ocho: tiranosauroideos, ceratopsios, saurópodos, lambeosaurinos, anquilosáuridos y celurosaurios. Muy pronto, aquí: reglas, fichas y dónde conseguirlo.</p>
</section>
<section class="seccion envoltura">
<div class="galeria">
{gal}
</div>
</section>
</main>
{PIE}
{ASTEROIDE}
</body>
</html>
"""

# ---------- SERES ----------
def parrafos(t):
    out = []
    for b in str(t).split("\n\n"):
        primera, _, resto = b.partition("\n")
        if primera[:1].isdigit() and " · " in primera:
            out.append(f"<p><strong>{e(primera)}</strong>\n{e(resto)}</p>")
        else:
            out.append(f"<p>{e(b)}</p>")
    return "".join(out)

def regla(es, en):
    out = []
    for r, l in ((es, "es"), (en, "en")):
        out.append(f'<div lang="{l}"><h3>{e(col(r,"in_titulo"))}</h3>{parrafos(col(r,"in_cuerpo"))}'
                   f'<p class="pie">{e(col(r,"in_pie"))}</p></div>')
    return f'<article class="regla">{"".join(out)}</article>'

STAT = [("v_poder", "l_poder"), ("v_astucia", "l_astucia"), ("v_valentia", "l_valentia"), ("v_magia", "l_magia")]

def carta_ser(es, en):
    img = os.path.basename(col(es, "fb_img"))
    nom = col(es, "fb_nombre")
    caras = []
    for r, l in ((es, "es"), (en, "en")):
        stats = "".join(f'<div><b>{col(r,v)}</b>{e(col(r,k))}</div>' for v, k in STAT)
        leer = "Leer el cuento" if l == "es" else "Read the story"
        caras.append(f"""<div lang="{l}" class="cuerpo">
<h4>{e(col(r,"fb_nombre"))}</h4>
<p class="sub">{e(col(r,"fb_desc1"))} · {e(col(r,"fb_desc2"))}</p>
<div class="stats">{stats}</div>
<details><summary>{leer}</summary>
<p class="etimo">{e(col(r,"rv_etimo"))}</p>
<p>{e(col(r,"rv_cuento"))}</p>
<p class="moraleja">{e(col(r,"rv_moraleja"))}</p>
</details></div>""")
    return f'<article class="carta"><img src="../img/seres/{img}" alt="{e(nom)}" loading="lazy">{"".join(caras)}</article>'

def carta_est(es, en):
    img = os.path.basename(col(es, "est_img"))
    caras = []
    for r, l in ((es, "es"), (en, "en")):
        leer = "Leer el cuento" if l == "es" else "Read the story"
        caras.append(f"""<div lang="{l}" class="cuerpo">
<h4>{e(col(r,"est_nombre"))}</h4>
<p class="sub">{e(col(r,"est_desc1"))} · {e(col(r,"est_desc2"))}</p>
<details><summary>{leer}</summary>
<p class="etimo">{e(col(r,"ev_nombre"))}: {e(col(r,"ev_etimo"))}</p>
<p>{e(col(r,"ev_cuento"))}</p>
<p class="moraleja">{e(col(r,"ev_moraleja"))}</p>
</details></div>""")
    return f'<article class="carta persefone"><img src="../img/seres/{img}" alt="Perséfone" loading="lazy">{"".join(caras)}</article>'

estaciones = ""
for i in range(4):
    nom_es, nom_en = col(est_es[i], "est_estacion"), col(est_en[i], "est_estacion")
    cartas = carta_est(est_es[i], est_en[i]) + "".join(carta_ser(seres_es[j], seres_en[j]) for j in range(i*3, i*3+3))
    estaciones += f'<section class="estacion"><div class="elemento">{ELEMENTOS[i]}</div><h3><span lang="es">{e(nom_es)}</span><span lang="en">{e(nom_en)}</span></h3><div class="mazo">{cartas}</div></section>\n'

reglas = "".join(regla(ins_es[i], ins_en[i]) for i in range(3))

def cuento(es, en, i):
    img = os.path.basename(col(es, "fb_img"))
    caras = "".join(f"""<div lang="{l}">
<h3>{e(col(r,"fb_nombre"))}</h3>
<p class="sub">{e(col(r,"fb_desc1"))} · {e(col(r,"fb_desc2"))}</p>
<p>{e(col(r,"rv_cuento"))}</p>
<p class="moraleja">{e(col(r,"rv_moraleja"))}</p></div>""" for r, l in ((es, "es"), (en, "en")))
    return f'<article class="cuento"><img src="../img/seres/{img}" alt="{e(col(es,"fb_nombre"))}" loading="lazy"><div class="texto"><div class="elemento">{ELEMENTOS[i]}</div>{caras}</div></article>'

ELEGIDAS = [0, 4, 7, 10]   # una por estación: Unicornia, Sirena, Circe, Reina de las Nieves
cuentos = "\n".join(cuento(seres_es[j], seres_en[j], i) for i, j in enumerate(ELEGIDAS))


IDIOMA_JS = """<script>
(function(){
  var raiz=document.documentElement, q=new URLSearchParams(location.search).get('lang'), guardado=null;
  try{guardado=localStorage.getItem('sc-lang')}catch(e){}
  function poner(l){raiz.lang=l;document.querySelectorAll('.idiomas button').forEach(function(b){b.setAttribute('aria-pressed',b.dataset.l===l)});try{localStorage.setItem('sc-lang',l)}catch(e){}}
  document.addEventListener('DOMContentLoaded',function(){
    document.querySelectorAll('.idiomas button').forEach(function(b){b.onclick=function(){poner(b.dataset.l)}});
    poner(q==='en'||q==='es'?q:(guardado||'es'));
  });
})();
</script>"""

selector = '<span class="idiomas"><button data-l="es" aria-pressed="true">ES</button><button data-l="en" aria-pressed="false">EN</button></span>'

seres = cabeza("SuperClad · Seres", "SuperClad Seres: doce seres míticos, cuatro estaciones. Un juego de cartas con cuentos.", "../", IDIOMA_JS, og="og_seres.jpg", ruta="seres/") + f"""
<body class="seres">
{barra("../", "seres", selector)}
<main>
<section class="portada envoltura">
{logo("../", "C_sirena")}
<p class="lema" lang="es">Doce seres, cuatro estaciones</p>
<p class="lema" lang="en">Twelve beings, four seasons</p>
</section>
<figure class="colectiva envoltura"><img src="../img/colectivas/seres.jpg" alt="Los doce seres fantásticos en un paisaje que va de la primavera al invierno"></figure>

<section class="seccion envoltura" id="cuentos">
<figure class="colectiva"><img src="../img/colectivas/tetraptico.jpg" alt="Perséfone en las cuatro estaciones" loading="lazy"><figcaption><span lang="es">Perséfone en las cuatro estaciones</span><span lang="en">Persephone through the four seasons</span></figcaption></figure>
<h2 style="text-align:center"><span lang="es">Cuatro cuentos</span><span lang="en">Four tales</span></h2>
<p class="lema" style="margin:0 0 36px"><span lang="es">Uno por estación. Los demás, y las reglas, viven en la caja.</span><span lang="en">One for each season. The rest, and the rules, live in the box.</span></p>
{cuentos}
</section>
</main>
{PIE}
</body>
</html>
"""

NO = cabeza("SuperClad · página no encontrada", "Página no encontrada", "/") + f"""
<body>{barra("/", "")}<main class="portada envoltura"><h2>Extinta</h2>
<p class="lema">Esta página no existe, o todavía no ha evolucionado.</p>
<p style="margin-top:20px"><a href="/">Volver al inicio</a></p></main>{PIE}</body></html>"""

os.makedirs(f"{OUT}/dinos", exist_ok=True); os.makedirs(f"{OUT}/seres", exist_ok=True)
for p, t in [("index.html", inicio), ("dinos/index.html", dinos), ("seres/index.html", seres), ("404.html", NO)]:
    open(f"{OUT}/{p}", "w", encoding="utf-8").write(t)
open(f"{OUT}/CNAME", "w").write("supercladgame.com\n")
print("ok")
