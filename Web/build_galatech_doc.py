from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph
from copy import deepcopy
from pathlib import Path
from PIL import Image, ImageDraw, ImageFont
import hashlib

src=Path(r'D:\09-19-2026_195351568_570DOCUMENTO (1).docx')
tmp=Path(r'C:\Users\angel\AppData\Local\Temp\galatech_doc_work')
tmp.mkdir(exist_ok=True)
ref=tmp/'reference.docx'; ref.write_bytes(src.read_bytes())
out=Path(r'C:\Users\angel\OneDrive\Desktop\Web\Galatech\GALATECH_Especificacion_Requisitos.docx')
doc=Document(str(ref))
tbls=doc.tables
t_meta,t_index,t_case,t_nfr,t_qual,t_elements,t_detail,t_sign=tbls
sha=hashlib.sha256(ref.read_bytes()).hexdigest()
(tmp/'artifact.md').write_text(f'''# Contrato de edición

- Referencia: {src}; copia de trabajo: {ref}; SHA-256: {sha}.
- El original se conserva sin cambios.
- Página A4 vertical, una sección, márgenes L/R 1.18 in y T/B 0.98 in; fuente predominante Arial.
- Preservar encabezado institucional, pie, código, numeración y estilos de tabla.
- Cuerpo: control documental, introducción, alcance, casos de uso, diagramas de actividad/secuencia/estado, requisitos funcionales/no funcionales, calificación, inventario/fichas de software, línea base, glosario, comunicaciones y firmas.
- Hay cuatro figuras en línea para los diagramas; reemplazar conservando posición. Ocho tablas en cuerpo; completar y ampliar filas en slots vacíos.
- No inventar autores, aprobadores, presupuestos, cronogramas ni límites de carga.
- Render Word inicial: 8 páginas, revisado como mosaico; render_docx.py intentado, pero falta LibreOffice empaquetado en este equipo. Render final con Word PDF y rasterizado de todas las páginas.
''',encoding='utf-8')

# Simple, readable diagrams in the template's existing figure slots.
assets=tmp/'diagrams'; assets.mkdir(exist_ok=True)
regular=r'C:\Windows\Fonts\arial.ttf'; bold=r'C:\Windows\Fonts\arialbd.ttf'
def f(sz,b=False): return ImageFont.truetype(bold if b else regular,sz)
navy='#173B5C'; blue='#2D6FA7'; pale='#EAF2F9'; pale2='#F5F8FB'; line='#9CB3C8'; text='#24394D'; muted='#536B80'; white='white'
def box(d,b,t,ft=22,fill=pale,outline=blue,r=16):
 d.rounded_rectangle(b,radius=r,fill=fill,outline=outline,width=3)
 lines=t.split('\n'); hs=[d.textbbox((0,0),x,font=f(ft,True))[3] for x in lines]
 y=b[1]+(b[3]-b[1]-(sum(hs)+5*(len(hs)-1)))/2
 for s,h in zip(lines,hs):
  tw=d.textbbox((0,0),s,font=f(ft,True))[2]; d.text((b[0]+(b[2]-b[0]-tw)/2,y),s,font=f(ft,True),fill=text); y+=h+5
def arr(d,a,b,label=None,color=blue):
 import math
 d.line((a,b),fill=color,width=4); an=math.atan2(b[1]-a[1],b[0]-a[0]); z=14
 d.polygon([b,(b[0]-z*math.cos(an-.45),b[1]-z*math.sin(an-.45)),(b[0]-z*math.cos(an+.45),b[1]-z*math.sin(an+.45))],fill=color)
 if label: d.text(((a[0]+b[0])//2,(a[1]+b[1])//2-29),label,font=f(20,True),fill=muted)
def save(name,im): p=assets/name; im.save(p); return p

im=Image.new('RGB',(1600,760),white); d=ImageDraw.Draw(im); d.text((55,25),'GALATECH  |  CASOS DE USO',font=f(32,True),fill=navy); d.rounded_rectangle((280,95,1540,710),radius=18,outline=line,width=3); d.text((310,110),'Seguimiento y gestión de reparaciones',font=f(25,True),fill=navy)
for label,y in [('Cliente',180),('Administrador',380),('Técnico',575)]: box(d,(40,y,245,y+80),label,24,pale2,line)
ucs=[('Consultar estado y avance',220),('Iniciar sesión',330),('Gestionar clientes y técnicos',440),('Registrar y asignar reparación',550),('Consultar panel y órdenes',660)]
for label,y in ucs: box(d,(480,y-37,1125,y+37),label,23)
arr(d,(245,220),(480,220)); 
for y in [330,440,550,660]: arr(d,(245,420),(480,y),color=line)
for y in [330,660]: arr(d,(245,615),(480,y),color=line)
d.text((1190,260),'Perfiles',font=f(24,True),fill=navy)
for i,s in enumerate(['Cliente: acceso público','Administrador: gestión','Técnico: órdenes asignadas']): d.text((1190,325+i*75),s,font=f(20),fill=text)
usecase=save('usecases.png',im)

im=Image.new('RGB',(1600,760),white); d=ImageDraw.Draw(im); d.text((55,25),'ACTIVIDAD  |  REGISTRAR Y ASIGNAR REPARACIÓN',font=f(30,True),fill=navy)
steps=[('Inicio',60,155,245,230),('Seleccionar cliente y\ntécnico activo',285,130,565,250),('Ingresar equipo, problema\ny fecha estimada',610,130,930,250),('Validar campos',1010,150,1260,230),('Crear equipo y reparación\nen estado Recibido',1030,410,1360,520),('Generar código GT y\nmostrar confirmación',670,410,970,520),('Fin',340,420,530,500)]
for t,x0,y0,x1,y1 in steps: box(d,(x0,y0,x1,y1),t,21,pale2 if t in ['Inicio','Fin'] else pale)
for a,b in [((245,190),(285,190)),((565,190),(610,190)),((930,190),(1010,190)),((1135,230),(1135,410)),((1030,465),(970,465)),((670,465),(530,465))]: arr(d,a,b)
arr(d,(1030,205),(825,325),color='#A43F3F'); arr(d,(825,325),(760,250),color='#A43F3F'); d.text((845,292),'No: corregir datos',font=f(19,True),fill='#8B3D3D')
activity=save('activity.png',im)

im=Image.new('RGB',(1600,760),white); d=ImageDraw.Draw(im); d.text((55,25),'SECUENCIA  |  CONSULTA PÚBLICA',font=f(30,True),fill=navy)
for label,x in [('Cliente',150),('Angular',520),('Spring Boot',910),('Supabase PostgreSQL',1320)]:
 box(d,(x-125,100,x+125,185),label,22); d.line((x,185,x,700),fill=line,width=2)
for y,x1,x2,s in [(260,150,520,'Ingresa código GT'),(350,520,910,'GET /api/seguimiento/{código}'),(440,910,1320,'Buscar reparación e historial público'),(530,1320,910,'Registros encontrados'),(610,910,520,'DTO público sin datos internos'),(680,520,150,'Mostrar estado e historial')]:
 arr(d,(x1,y),(x2,y)); d.text((min(x1,x2)+18,y-28),s,font=f(19,True),fill=muted)
sequence=save('sequence.png',im)

im=Image.new('RGB',(1600,520),white); d=ImageDraw.Draw(im); d.text((55,25),'ESTADOS DE UNA REPARACIÓN',font=f(30,True),fill=navy)
states=['Recibido','En diagnóstico','En reparación','Reparación\nterminada','Entregado']; xs=[45,355,665,975,1285]
for x,s in zip(xs,states): box(d,(x,180,x+245,295),s,21)
for i in range(4): arr(d,(xs[i]+245,237),(xs[i+1],237))
d.text((70,360),'El backend rechaza saltos y retrocesos; el técnico avanza una etapa por actualización.',font=f(21),fill=text)
state=save('states.png',im)

def setp(p,t,style=None):
 p.text=t
 if style: p.style=style
 return p
def cell(c,t,bold=False,size=8.2):
 p=c.paragraphs[0]
 for r in list(p.runs): p._p.remove(r._r)
 p.paragraph_format.space_after=Pt(2); p.paragraph_format.space_before=Pt(1); p.paragraph_format.line_spacing=1
 r=p.add_run(str(t)); r.bold=bold; r.font.name='Arial'; r.font.size=Pt(size)
 for p2 in c.paragraphs[1:]: p2._element.getparent().remove(p2._element)
def rows(t,n):
 while len(t.rows)<n: t._tbl.append(deepcopy(t.rows[-1]._tr))
def widths(t,ws):
 for row in t.rows:
  for i,w in enumerate(ws):
   if i<len(row.cells): row.cells[i].width=Inches(w)
 for i,w in enumerate(ws):
  if i<len(t.columns): t.columns[i].width=Inches(w)
def grid(t,heads,data,ws,sz=7.7):
 rows(t,len(data)+1)
 for i,x in enumerate(heads): cell(t.cell(0,i),x,True,sz)
 for j,row in enumerate(data,1):
  for i,x in enumerate(row): cell(t.cell(j,i),x,False,sz)
 widths(t,ws)
 for row in t.rows:
  pr=row._tr.get_or_add_trPr()
  if pr.find(qn('w:cantSplit')) is None: pr.append(OxmlElement('w:cantSplit'))
def clone_after(source,anchor):
 el=deepcopy(source._tbl); anchor.addnext(el); return Table(el,doc._body)
def heading_after(anchor,title):
 el=OxmlElement('w:p'); anchor.addnext(el); p=Paragraph(el,doc._body); p.style='Heading 2'; p.add_run(title); return p
def find(s):
 norm=lambda v: ''.join(ch for ch in v.casefold() if ch.isalnum())
 target=norm(s)
 for p in doc.paragraphs:
  if target in norm(p.text): return p
 raise ValueError('Missing: '+s)

def casefill(t,c):
 code,name,desc,a1,r1,a2,r2,pre,main,alt,post,exc=c
 for i,val in [(0,code+'  '+name),(1,desc),(2,'Actores y responsabilidades'),(5,'Precondiciones'),(6,pre),(7,'Flujo del proceso'),(10,'Postcondiciones'),(11,post),(12,'Excepciones'),(13,exc)]: cell(t.cell(i,0),val,i in [0,2,5,7,10,12],9 if i==0 else 8.1)
 cell(t.cell(3,0),a1,False,8); cell(t.cell(3,1),r1,False,8); cell(t.cell(4,0),a2,False,8); cell(t.cell(4,1),r2,False,8)
 cell(t.cell(8,0),'Flujo principal',True,8); cell(t.cell(8,1),main,False,8)
 cell(t.cell(9,0),'Flujo alternativo',True,8); cell(t.cell(9,1),alt,False,8)
 widths(t,[1.45,4.35])
 for row in t.rows:
  pr=row._tr.get_or_add_trPr()
  if pr.find(qn('w:cantSplit')) is None: pr.append(OxmlElement('w:cantSplit'))

# Title and metadata.
first=doc.element.body[0]; te=OxmlElement('w:p'); first.addprevious(te)
title=Paragraph(te,doc._body); title.style='Title'; title.alignment=WD_ALIGN_PARAGRAPH.CENTER
rr=title.add_run('Especificación de requisitos de software GALATECH')
rr.font.name='Arial'; rr.font.size=Pt(18); rr.bold=True; rr.font.color.rgb=RGBColor(24,54,84)
title.paragraph_format.space_after=Pt(10)
for i,v in enumerate(['GALATECH - Sistema de seguimiento y gestión de reparaciones','Equipo del proyecto GALATECH','Pendiente de asignación','Pendiente de aprobación','Pendiente de aprobación','1.0']):
 cell(t_meta.cell(i,1),v,size=8)

setp(find('<Descripci�n del contenido'),'Este documento especifica los requisitos funcionales, de calidad y de aceptación del sistema GALATECH. Describe cómo los clientes consultan sus reparaciones y cómo el administrador y los técnicos gestionan las órdenes. Sirve como referencia para construir, operar y verificar la versión implementada.','Body Text Indent')
ctx=find('Contexto'); setp(ctx,'Contexto del proyecto','Heading 2')
nxt=ctx._p.getnext()
if nxt is not None and nxt.tag==qn('w:p') and not Paragraph(nxt,doc._body).text.strip():
 setp(Paragraph(nxt,doc._body),'GALATECH es una aplicación web en español para un servicio técnico de equipos tecnológicos. Separa la interfaz Angular, la API Spring Boot y la persistencia PostgreSQL administrada por Supabase. El cliente consulta mediante un código público; las cuentas del personal son de administrador o técnico.','Body Text Indent')
setp(find('<Describir el alcance'),'El alcance cubre el acceso del personal, la administración de clientes y técnicos, el registro y asignación de reparaciones, la actualización del avance por el técnico responsable, el panel de trabajo y la consulta pública por código. La API valida los datos y aplica permisos por rol. El sistema no incluye inicio de sesión del cliente, pagos, inventario de repuestos, notificaciones externas ni aplicación móvil nativa.','Body Text Indent')
setp(find('<Este diagrama ayuda'),'El modelo identifica las funciones disponibles para cada perfil. El cliente consulta una orden sin autenticarse; el administrador registra y organiza la información; el técnico trabaja sobre las reparaciones que tiene asignadas.','Body Text Indent')
setp(find('Listado de Casos de Uso:'),'Listado de casos de uso','Heading 2')
cu_index=[
('CU-01','Consultar reparación por código','—','RI-01'),
('CU-02','Iniciar sesión del personal','—','RI-02, RI-03'),
('CU-03','Registrar y editar clientes','—','RI-02'),
('CU-04','Gestionar cuentas de técnicos','—','RI-02'),
('CU-05','Registrar y asignar reparación','—','RI-02'),
('CU-06','Consultar órdenes y panel de trabajo','—','RI-02, RI-03'),
('CU-07','Actualizar reparación asignada','—','RI-03')]
grid(t_index,['Código','Nombre del caso de uso','Caso de uso padre','Requisito de las partes interesadas'],cu_index,[.62,1.85,1,2.33],7.4)

cases=[
('CU-01','Consultar reparación por código','Permite al cliente revisar el estado, los datos visibles y el historial público de una reparación.','Cliente','Ingresa el código recibido al registrar el equipo.','GALATECH','Busca la orden y devuelve información autorizada para consulta pública.','Existe una reparación con el código ingresado.','1. Abre seguimiento. 2. Escribe el código GT. 3. El sistema consulta la API. 4. Muestra equipo, estado, fechas, observaciones públicas e historial.','Código inexistente: informa que no se encontró una reparación. Campo vacío: solicita el código.','Se muestra la información pública vigente de la orden.','Código inexistente, error de red o tiempo de espera: mensaje breve y opción de reintento.'),
('CU-02','Iniciar sesión del personal','Autentica al administrador o técnico y habilita las rutas correspondientes a su rol.','Administrador o técnico','Cuenta activa con correo y contraseña válidos.','API GALATECH','Verifica credenciales y emite un token JWT.','La persona está registrada y la cuenta está activa.','1. Escribe correo y contraseña. 2. Angular valida campos. 3. La API compara contraseña con hash BCrypt. 4. Devuelve JWT y rol. 5. Angular conserva la sesión y abre el panel.','Campos faltantes o credenciales incorrectas: muestra error y no abre el panel.','La sesión queda autenticada y el menú depende del rol.','Cuenta desactivada o credenciales incorrectas: acceso denegado. Las rutas protegidas redirigen al acceso o al panel permitido.'),
('CU-03','Registrar y editar clientes','Permite al administrador crear y corregir los datos de los clientes atendidos.','Administrador','Sesión ADMIN activa.','API y PostgreSQL','Validan y persisten el cliente en la tabla clientes.','El administrador tiene permiso; los datos cumplen los formatos definidos.','1. Abre Clientes. 2. Registra nombres y apellidos; DNI, teléfono y correo son opcionales. 3. Se validan letras, 8 dígitos de DNI, 9 de teléfono y correo. 4. Guarda. 5. El registro aparece en la lista. Para editar, selecciona un cliente y guarda cambios.','Los campos inválidos se señalan junto a cada entrada. El DNI duplicado puede ser rechazado por la restricción única.','El cliente queda almacenado o actualizado y disponible al registrar una reparación.','Sin permiso, datos inválidos, DNI duplicado, fallo de conexión o cliente inexistente: no se confirma el cambio.'),
('CU-04','Gestionar cuentas de técnicos','Permite al administrador registrar, editar, activar o desactivar cuentas técnicas.','Administrador','Sesión ADMIN activa.','API y PostgreSQL','Almacenan perfil, correo, estado y hash de contraseña.','Correo no registrado; nueva contraseña con mínimo de 10 caracteres.','1. Abre Técnicos. 2. Registra nombre, correo y contraseña. 3. El sistema valida y cifra con BCrypt. 4. Guarda. 5. Puede editar perfil o alternar estado de cuenta.','Al editar, dejar contraseña vacía mantiene la existente. Una cuenta desactivada no puede autenticarse ni asignarse a nuevas órdenes.','La cuenta aparece en la lista con el estado actualizado.','Correo duplicado, campos inválidos o usuario no editable: la API devuelve error. La interfaz no elimina cuentas físicamente.'),
('CU-05','Registrar y asignar reparación','Permite al administrador crear una orden, registrar los datos del equipo y asignarla a un técnico activo.','Administrador','Sesión ADMIN activa; cliente existente y técnico activo.','API y PostgreSQL','Crea equipo y reparación, genera código y registra el evento inicial.','Cliente y técnico existen; campos obligatorios del equipo y problema son válidos.','1. Abre Nueva reparación. 2. Selecciona cliente y técnico. 3. Ingresa tipo, marca, modelo, serie, problema, observaciones y fecha estimada. 4. API valida y guarda equipo y reparación. 5. Asigna estado Recibido y código GT único. 6. Muestra el código de confirmación.','Errores aparecen junto al campo. Un técnico inactivo o cliente inexistente impide guardar.','La orden queda registrada con equipo asociado, estado Recibido, técnico y código consultable.','Fallo de persistencia: no mostrar confirmación; informar el error y permitir reintento.'),
('CU-06','Consultar órdenes y panel de trabajo','Presenta resumen, actividad reciente y listado de reparaciones según el rol.','Administrador o técnico','Sesión de personal activa.','API GALATECH','Filtra órdenes por rol y entrega totales y actividad reciente.','Token válido.','1. Abre Resumen o Reparaciones. 2. Angular solicita datos. 3. ADMIN recibe todas las órdenes; TECHNICIAN solo sus asignaciones. 4. Panel muestra totales, estados y hasta seis órdenes recientes. 5. Puede buscar, filtrar y abrir detalle.','Sin registros se muestra estado vacío. Ante error, informa y permite reintentar.','El usuario consulta solo el conjunto autorizado para su perfil.','Token vencido, falta de permiso o error de red: la solicitud no entrega datos no autorizados.'),
('CU-07','Actualizar reparación asignada','Permite al técnico avanzar una orden propia y registrar diagnóstico, observación y fecha estimada.','Técnico asignado','Sesión TECHNICIAN activa; orden asignada a esa cuenta.','API y PostgreSQL','Valida propiedad y transición, persiste cambios y agrega historial.','La orden existe y pertenece al técnico autenticado.','1. Abre Reparaciones. 2. Selecciona una orden asignada. 3. Elige siguiente estado, ingresa diagnóstico/observación y fecha estimada. 4. API confirma que no se salten etapas. 5. Guarda reparación e historial. 6. El cambio se refleja en consulta pública.','La API rechaza estados previos o que omitan una etapa. No permite consultar ni modificar órdenes ajenas.','Se actualizan estado y datos permitidos; queda un evento en el historial público.','Orden inexistente, estado inválido, acceso ajeno o fallo de persistencia: conserva el último estado guardado e informa el error.')]
base=t_case; setp(find('Casos de Uso 1'),cases[0][0]+'  '+cases[0][1],'Heading 2'); casefill(base,cases[0])
last=base._tbl
for c in cases[1:]:
 h=heading_after(last,c[0]+'  '+c[1]); t=clone_after(base,h._p); casefill(t,c); last=t._tbl

# Replace figures while preserving their anchors and relationships in the template.
for i,(path,w,h) in enumerate([(usecase,5.33,2.51),(activity,5.8,2.76),(sequence,5.8,2.76),(state,5.8,1.9)]):
 sh=doc.inline_shapes[i]; rid=sh._inline.graphic.graphicData.pic.blipFill.blip.embed
 doc.part.related_parts[rid]._blob=path.read_bytes(); sh.width=Inches(w); sh.height=Inches(h)

setp(find('<El diagrama de actividades'),'El flujo muestra el registro de una reparación por el administrador. La validación ocurre antes de persistir la información; si un campo no cumple, se muestran errores y no se crea la orden.','Body Text Indent')
setp(find('Nombre del Diagrama de actividad'),'Registro y asignación de una reparación','Heading 2')
setp(find('<Descripci�n del diagrama de actividad'),'El administrador elige cliente y técnico activo, completa los datos del equipo y problema y envía el formulario. Si los datos son válidos, el backend registra el equipo, crea la orden en Recibido, genera un código GT único y devuelve confirmación.','Body Text Indent')
setp(find('<El diagrama de secuencias'),'El diagrama representa la consulta pública y la comunicación entre Angular, Spring Boot y Supabase PostgreSQL. La respuesta solo incluye campos destinados al cliente.','Body Text Indent')
setp(find('Nombre del proceso'),'Consulta pública de seguimiento','Heading 2')
setp(find('<Descripci�n del proceso'),'Angular solicita GET /api/seguimiento/{código}. Spring Boot localiza reparación e historial público y construye un DTO de seguimiento. Excluye teléfono, correo y observaciones internas antes de responder.','Body Text Indent')
setp(find('<Conforme el software interact'),'El estado indica la etapa actual de la orden. La versión define cinco estados consecutivos y permite avanzar una etapa por actualización. El técnico asignado cambia el estado y el backend registra el historial.','Body Text Indent')
setp(find('Nombre del diagrama de estado'),'Ciclo de vida de una reparación','Heading 2')
setp(find('<Descripci�n del diagrama de estado'),'La secuencia vigente es Recibido → En diagnóstico → En reparación → Reparación terminada → Entregado. El servicio rechaza retrocesos y saltos; al llegar a Entregado registra la fecha de entrega.','Body Text Indent')

# Functional requirements table: styled clone of the adjacent four-column table.
fa=find('REQUIERIMIENTOS FUNCIONALES.')
after=fa._p.getnext()
setp(Paragraph(after,doc._body),'Los requisitos funcionales describen las operaciones presentes en GALATECH y los permisos de cada perfil.','Body Text Indent')
functional=clone_after(t_nfr,after)
fr=[
('RF-01','Autenticación','Validar correo y contraseña, devolver JWT y rol; denegar cuentas inactivas.','Administrador y técnico'),
('RF-02','Permisos por rol','ADMIN gestiona datos y órdenes; TECHNICIAN consulta órdenes propias y avanza su estado.','Personal'),
('RF-03','Clientes','ADMIN registra y edita nombres, apellidos y datos opcionales; validar DNI, teléfono y correo.','Administrador'),
('RF-04','Técnicos','ADMIN crea y edita cuentas y activa/desactiva usuarios; no elimina cuentas desde la interfaz.','Administrador'),
('RF-05','Registro de reparación','ADMIN selecciona cliente y técnico activo, ingresa equipo, problema y fecha estimada; guarda equipo y orden.','Administrador'),
('RF-06','Código de seguimiento','Generar código único con prefijo GT y ocho caracteres alfanuméricos y devolverlo al registrar.','Personal y cliente'),
('RF-07','Asignación','ADMIN asigna o reasigna una orden a un técnico activo y actualiza fecha estimada.','Administrador'),
('RF-08','Listado y detalle','ADMIN ve todas las órdenes; TECHNICIAN solo sus asignaciones. Permitir búsqueda, filtro y detalle.','Personal'),
('RF-09','Actualización','El técnico responsable avanza solo a la etapa siguiente e ingresa diagnóstico, observación y fecha estimada.','Técnico'),
('RF-10','Historial','Registrar cambios de estado con fecha y actor; mostrar públicamente solo eventos públicos.','Personal y cliente'),
('RF-11','Seguimiento público','Consultar por código y mostrar equipo, estado, fechas, diagnóstico, observaciones públicas e historial.','Cliente'),
('RF-12','Panel','Mostrar conteos y hasta seis órdenes recientes; limitar resultados según el rol.','Personal'),
('RF-13','Validación','Bloquear datos incorrectos; exigir DNI de 8 dígitos, teléfono de 9 y contraseña técnica de 10 o más.','Administrador')]
grid(functional,['Identificador','Requisito funcional','Descripción','Perfil'],fr,[.72,1.22,2.8,1.08],7.6)

# Nonfunctional requirements.
setp(find('<Se trata de requisitos'),'Los requisitos no funcionales fijan restricciones de arquitectura, seguridad, datos, operación y experiencia de uso para la versión documentada.','Body Text Indent')
setp(find('Los requisitos no funcionales se originan'),'Los valores cuantitativos se limitan a los definidos por el producto, como longitudes de campos y el tiempo de espera de Angular. No se ha establecido un objetivo de concurrencia ni de carga.','Body Text Indent')
for token in ['Incluir como requisitos no funcionales:','Restricciones.','Entrenamiento al Usuario.','Migraci�n de Datos.','Infraestructura.','Seguridad.','Datos y base de datos.','Instalaci�n y aceptaci�n del producto software entregado en el lugar o lugares de operaci�n y mantenimiento.','Documentaci�n.','Operaci�n y Ejecuci�n.','Garant�a, Soporte y Mantenimiento.','Adicionales y/o Especiales del Producto','Cr�ticos del Producto']:
 for p in list(doc.paragraphs):
  norm=lambda v: ''.join(ch for ch in v.casefold() if ch.isalnum())
  if norm(token) in norm(p.text):
   if token.startswith('Incluir'): setp(p,'Requisitos no funcionales documentados:','Body Text Indent')
   else: p._element.getparent().remove(p._element)
   break
nfr=[
('RNF-01','Arquitectura','Angular consume una API REST Spring Boot; la persistencia utiliza Supabase PostgreSQL. Angular no accede directamente a la base.','RI-02, RI-03'),
('RNF-02','Seguridad','JWT en backend; BCrypt para contraseñas. Clave técnica mínimo 10 caracteres; administrador inicial mínimo 12. Autorización por rol en endpoints.','RI-02, RI-03'),
('RNF-03','Privacidad','El endpoint público devuelve solo DTO de seguimiento; no expone teléfono, correo ni observaciones internas.','RI-01'),
('RNF-04','Integridad de datos','Claves foráneas, código único, DNI único si existe, estados válidos e índices. Tablas en español.','RI-02, RI-03'),
('RNF-05','Validación y errores','Validar en Angular y Spring Boot. Mensajes breves en español asociados a campos.','RI-02, RI-03'),
('RNF-06','Usabilidad y adaptación','Interfaz en español, formularios y tablas legibles; adaptación desde 320 px y breakpoints en 900 y 640 px.','RI-01, RI-02, RI-03'),
('RNF-07','Tiempo de espera','Las solicitudes HTTP del frontend tienen máximo configurado de 15 s; informar fallos y permitir reintentar.','RI-01, RI-02, RI-03'),
('RNF-08','Configuración','Separar secretos y URL PostgreSQL en variables de entorno; configurar CORS. No guardar credenciales reales en Git.','RI-02'),
('RNF-09','Mantenimiento','Separar páginas Angular, controladores/servicios Spring y repositorios JPA. El esquema SQL es idempotente.','RI-02'),
('RNF-10','Operación','Requiere conexión a API y PostgreSQL. No define operación sin conexión, cuotas de carga ni disponibilidad garantizada.','RI-01, RI-02, RI-03')]
grid(t_nfr,['Identificador','Nombre del requisito no funcional','Descripción','Requisito de las partes interesadas'],nfr,[.72,1.25,2.83,1.02],7.4)

# Qualification requirements are acceptance criteria, not claims of tests already run.
setp(find('<Son las condiciones que debe tener'),'Estas condiciones sirven para verificar la aceptación funcional y técnica; no implican que pruebas de usuario o de carga hayan sido ejecutadas.','Body Text Indent')
for p in list(doc.paragraphs):
 if p.text.strip() in ['>','<']: p._element.getparent().remove(p._element)
qc=[
('RC-01','Build frontend','npm run build termina con código 0.'),
('RC-02','Build backend','mvn -DskipTests package termina con código 0.'),
('RC-03','Formularios','Vacíos, correo inválido, DNI distinto de 8, teléfono distinto de 9 y nombres con números no se guardan; error junto al campo.'),
('RC-04','Permisos','Sin JWT se rechaza una ruta protegida; ADMIN y TECHNICIAN reciben solo operaciones de su rol.'),
('RC-05','Registro','Con cliente y técnico activos, datos válidos crean orden Recibido, equipo asociado y código único.'),
('RC-06','Consulta pública','Código existente devuelve estado e historial público; código inexistente muestra mensaje claro.'),
('RC-07','Estados','Una transición consecutiva se acepta; un salto o retroceso se rechaza; historial refleja cambio aceptado.'),
('RC-08','Aislamiento técnico','Técnico consulta/actualiza una orden propia; orden de otra persona se deniega.'),
('RC-09','Persistencia','Crear/editar clientes, cuentas, reparaciones y estados persiste al volver a consultar la API.'),
('RC-10','Responsive','Probar interfaz a 320, 640, 900 px y escritorio; sin superposición ni controles inaccesibles.')]
grid(t_qual,['Identificador','Nombre del requisito de calificación','Condición o valor esperado'],qc,[.72,1.52,3.58],7.6)

# Software inventory and component specifications.
setp(find('<Listado de elementos de software:'),'Elementos de software que componen la versión documentada:','Normal')
sw=[
('SW-01','Frontend GALATECH','CU-01 a CU-07','RF-01 a RF-13'),
('SW-02','API GALATECH','CU-01 a CU-07','RF-01 a RF-13'),
('SW-03','Supabase PostgreSQL','CU-03 a CU-07','RF-03 a RF-12'),
('SW-04','Esquema y configuración','CU-02 a CU-07','RNF-01, RNF-04, RNF-08, RNF-09')]
grid(t_elements,['Código','Elemento de software','Caso de uso','Requisito'],sw,[.72,1.82,1.6,1.68],7.8)
setp(find('<Para cada elemento de software'),'Las fichas describen responsabilidades, interfaces, límites conocidos y medidas de protección de cada componente.','Normal')
detail=[
('SW-01 · Frontend Angular','Angular 21 en español: inicio público, consulta, acceso, panel, listado/detalle, clientes y técnicos. ADMIN registra órdenes; TECHNICIAN gestiona las asignadas.','No se define concurrencia ni paginación. Solicitudes vencen a 15 s; panel muestra hasta seis registros recientes.','Navegador a API REST JSON /api; JWT Bearer en solicitudes protegidas.','Guard Angular restringe navegación como apoyo; API vuelve a comprobar permisos. JWT se conserva en localStorage.','Validación en cliente más control de autorización del servidor.','Textos breves y diseño adaptable a móvil, tablet y escritorio.'),
('SW-02 · Backend Spring Boot','API REST para acceso, clientes, técnicos, reparaciones, dashboard y seguimiento. Genera códigos GT y guarda historial al crear o avanzar estado.','Sin máximo de usuarios, peticiones/s o tamaño de base definido. DNI 8, teléfono 9 y clave técnica mínima 10 caracteres.','JSON HTTP; POST /api/auth/login; PostgreSQL mediante JPA; CORS configurable.','Jakarta Bean Validation, transacciones, autorización por rol y pertenencia de la orden.','BCrypt, JWT firmado, @PreAuthorize y DTO público restringido.','Mensajes de error en español asociados a campos.'),
('SW-03 · Supabase PostgreSQL','Persistencia de usuarios, clientes, equipos, reparaciones e historial. Supabase se usa como servicio PostgreSQL, no como Auth o Edge Functions.','No se fija volumen ni concurrencia. Índices por estado, técnico/estado e historial; unicidad de código, correo y DNI cuando existe.','Backend a PostgreSQL con SSL; Angular no consulta el Data API.','Claves foráneas, restricciones e índices. RLS activa sin políticas públicas; conexión desde Spring.','Credenciales de base solo en backend; no publicar .env. Copias según política de Supabase.','Tablas: usuarios, clientes, equipos, reparaciones, historial_reparaciones.'),
('SW-04 · Esquema y configuración','SQL idempotente para esquema GALATECH, renombrado no destructivo y columnas requeridas. Secretos configurables por entorno.','Sin capacidad propia; el esquema define tipos, estados, índices y claves únicos. Capacidad operativa depende del plan PostgreSQL.','database/galatech_schema.sql; variables DB_URL, DB_USERNAME, DB_PASSWORD, JWT_SECRET, CORS_ORIGIN y administrador inicial.','Aplicar cambios revisando el entorno; ddl-auto=validate impide alteración automática de esquema por Hibernate.','No subir .env ni secretos; limitar acceso a PostgreSQL.','README documenta ejecución con JDK 21/Maven y Node/npm.')]
def filldetail(t,spec):
 labels=['Elemento de software','Especificaciones funcionales','Especificaciones de capacidad','Interfaces externas','Especificaciones de protección','Especificaciones de seguridad','Especificaciones de usabilidad']
 for i,(lab,val) in enumerate(zip(labels,spec)):
  cell(t.cell(i,0),lab,True,8); cell(t.cell(i,1),val,False,7.8)
 widths(t,[1.75,4.05])
 for row in t.rows:
  pr=row._tr.get_or_add_trPr()
  if pr.find(qn('w:cantSplit')) is None: pr.append(OxmlElement('w:cantSplit'))
filldetail(t_detail,detail[0]); last=t_detail._tbl
for s in detail[1:]:
 t=clone_after(t_detail,last); filldetail(t,s); last=t._tbl

# Baseline, alphabetized glossary, stakeholders, and signatures.
setp(find('<Indicar los cambios que se han identificado'),'No se proporcionó una línea base aprobada de costo ni cronograma, por lo que no se cuantifican variaciones. Esta versión 1.0 consolida la especificación funcional y técnica del sistema implementado. Todo cambio futuro debe registrar responsable, fecha, motivo e impacto antes de modificar la línea base.','Body Text Indent')
setp(find('<En esta secci�n se debe incluir'),'Términos empleados en esta especificación, ordenados alfabéticamente:','Body Text Indent')
gloss=[
('API REST','Interfaz HTTP que permite a Angular solicitar operaciones a Spring Boot.'),
('BCrypt','Algoritmo de hash usado para almacenar contraseñas sin texto plano.'),
('Cliente','Persona que entrega un equipo y consulta su reparación mediante código, sin iniciar sesión.'),
('DNI','Documento Nacional de Identidad; el formulario exige ocho dígitos.'),
('DTO','Objeto de transferencia que define los datos devueltos por una operación.'),
('JWT','Token firmado que identifica una sesión del personal autenticado.'),
('PostgreSQL','Sistema de base de datos relacional usado por Supabase.'),
('RLS','Seguridad por fila de PostgreSQL/Supabase; está habilitada sin políticas públicas.'),
('Supabase','Servicio que aloja PostgreSQL utilizado por la API.'),
('Técnico','Usuario TECHNICIAN que consulta y actualiza reparaciones asignadas.'),
('Trazabilidad','Registro cronológico de cambios de estado de una reparación.')]
anchor=find('Términos empleados en esta especificación')._p
for term,desc in gloss:
 el=OxmlElement('w:p'); anchor.addnext(el); p=Paragraph(el,doc._body); p.style='Body Text Indent'
 r=p.add_run(term+': '); r.bold=True; r.font.name='Arial'; r.font.size=Pt(9)
 r=p.add_run(desc); r.font.name='Arial'; r.font.size=Pt(9); anchor=el
setp(find('<En esta secci�n se lista'),'Partes interesadas y contenido que debe comunicarse:','Body Text Indent')
anchor=find('Partes interesadas y contenido que debe comunicarse:')._p
for who,what in [
('Cliente','Cómo localizar el código GT y qué datos muestra el seguimiento público.'),
('Administrador','Registro y edición de clientes, cuentas técnicas, creación y asignación de órdenes y consulta del panel.'),
('Técnico','Acceso, consulta de órdenes asignadas, avance secuencial, diagnóstico, observaciones y fecha estimada.'),
('Equipo de desarrollo y mantenimiento','Configuración local, arquitectura, esquema Supabase, variables de entorno, permisos y despliegue.'),
('Revisor académico o responsable del proyecto','Requisitos, criterios de calificación, alcance, limitaciones y versión aprobada.')]:
 el=OxmlElement('w:p'); anchor.addnext(el); p=Paragraph(el,doc._body); p.style='Body Text Indent'
 r=p.add_run(who+' — '); r.bold=True; r.font.name='Arial'; r.font.size=Pt(9)
 r=p.add_run(what); r.font.name='Arial'; r.font.size=Pt(9); anchor=el
cell(t_sign.cell(1,0),'Equipo de desarrollo GALATECH. Firma: ______________________________',False,8)
cell(t_sign.cell(3,0),'Revisor asignado. Firma: _________________________________________',False,8)
cell(t_sign.cell(5,0),'Responsable de aprobación. Firma: _______________________________',False,8)

doc.core_properties.title='Especificación de requisitos de software GALATECH'
doc.core_properties.subject='Requisitos funcionales, no funcionales y de calificación de GALATECH'
doc.core_properties.keywords='GALATECH, reparaciones, especificación de requisitos'
if doc.settings.element.find(qn('w:updateFields')) is None:
 x=OxmlElement('w:updateFields'); x.set(qn('w:val'),'true'); doc.settings.element.append(x)
doc.save(str(out))
print('OUTPUT',out)
print('BYTES',out.stat().st_size,'REFERENCE_SHA256',sha)
print('BODY_TABLES',len(doc.tables),'FIGURES',len(doc.inline_shapes))
