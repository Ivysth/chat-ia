import reflex as rx
import httpx
import json
import uuid
import io
from pypdf import PdfReader


# ---------- Colores del tema (calcados de la referencia) ----------
NEGRO = "#0a0a0f"
SIDEBAR = "#111118"
TARJETA = "#16161f"
BORDE = "#2a2a38"
MORADO = "#a855f7"
TURQUESA = "#22d3ee"
VERDE_ONLINE = "#4ade80"

SUGERENCIAS = [
    {
        "icono": "graduation-cap",
        "titulo": "Plan de estudios",
        "texto": "Crea un itinerario de estudio de 4 semanas para aprender los fundamentos de astrofísica.",
    },
    {
        "icono": "pen-line",
        "titulo": "Redacción persuasiva",
        "texto": "Escribe una descripción corta y cautivadora para un producto innovador.",
    },
    {
        "icono": "database",
        "titulo": "Optimizar consulta",
        "texto": "Tengo esta consulta SQL lenta: 'SELECT * FROM users WHERE active = true ORDER BY created_at DESC'.",
    },
    {
        "icono": "heart",
        "titulo": "Ejercicios prácticos",
        "texto": "Dame 3 ejercicios prácticos para manejar la ansiedad de hablar frente al público.",
    },
]


# ---------- Extractores de texto por formato ----------
# Cada función recibe los bytes crudos del archivo y devuelve el texto plano
# que se le va a inyectar al modelo como contexto.

def _extraer_texto_pdf(datos: bytes) -> str:
    lector = PdfReader(io.BytesIO(datos))
    return "".join(pagina.extract_text() or "" for pagina in lector.pages)


def _extraer_texto_docx(datos: bytes) -> str:
    import docx
    doc = docx.Document(io.BytesIO(datos))
    partes = [p.text for p in doc.paragraphs if p.text.strip()]
    for tabla in doc.tables:
        for fila in tabla.rows:
            partes.append(" | ".join(c.text for c in fila.cells))
    return "\n".join(partes)


def _extraer_texto_xlsx(datos: bytes) -> str:
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(datos), data_only=True)
    partes = []
    for hoja in wb.worksheets:
        partes.append(f"--- Hoja: {hoja.title} ---")
        for fila in hoja.iter_rows(values_only=True):
            valores = [str(v) for v in fila if v is not None]
            if valores:
                partes.append(" | ".join(valores))
    return "\n".join(partes)


def _extraer_texto_txt(datos: bytes) -> str:
    for codificacion in ("utf-8", "latin-1"):
        try:
            return datos.decode(codificacion)
        except UnicodeDecodeError:
            continue
    return datos.decode("utf-8", errors="ignore")


def _extraer_texto_imagen(datos: bytes) -> str:
    # OCR: extrae el texto visible dentro de la imagen (capturas de pantalla,
    # documentos escaneados, fotos de texto, etc.). No "describe" la imagen,
    # ya que el modelo local es solo de texto y no procesa píxeles.
    import os
    import pytesseract
    from PIL import Image

    # Permite fijar la ruta del ejecutable con una variable de entorno
    # (útil si en algún sistema no queda en el PATH). Si no se define,
    # se usan rutas típicas: en Windows la del instalador oficial, en
    # Linux/VPS se deja que pytesseract lo busque solo en el PATH
    # (ahí basta con 'sudo apt install tesseract-ocr').
    ruta_personalizada = os.environ.get("TESSERACT_CMD")
    if ruta_personalizada:
        pytesseract.pytesseract.tesseract_cmd = ruta_personalizada
    elif os.name == "nt":
        ruta_windows = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
        if os.path.exists(ruta_windows):
            pytesseract.pytesseract.tesseract_cmd = ruta_windows
    # En Linux no se toca nada: pytesseract usa 'tesseract' del PATH tal cual.

    img = Image.open(io.BytesIO(datos))
    return pytesseract.image_to_string(img, lang="spa+eng")


EXTRACTORES = {
    "pdf": _extraer_texto_pdf,
    "docx": _extraer_texto_docx,
    "xlsx": _extraer_texto_xlsx,
    "txt": _extraer_texto_txt,
    "png": _extraer_texto_imagen,
    "jpg": _extraer_texto_imagen,
    "jpeg": _extraer_texto_imagen,
    "webp": _extraer_texto_imagen,
}


class ChatState(rx.State):
    # Conversación activa
    mensajes: list[dict[str, str]] = []
    id_actual: str = ""

    # Historial de conversaciones: [{"id": str, "titulo": str, "mensajes": [...]}]
    conversaciones: list[dict] = []

    pregunta_actual: str = ""
    esta_escribiendo: bool = False
    nombre_archivo: str = ""
    texto_archivo: str = ""
    procesando_archivo: bool = False

    # ---------- Utilidades internas ----------

    def _guardar_actual(self):
        """Guarda (o actualiza) la conversación activa dentro del historial."""
        if not self.mensajes:
            return

        primer_mensaje_usuario = next(
            (m["contenido"] for m in self.mensajes if m["rol"] == "user"), ""
        )
        titulo = (primer_mensaje_usuario[:40] or "Nueva conversación").strip()
        if len(primer_mensaje_usuario) > 40:
            titulo += "…"

        entrada = {
            "id": self.id_actual,
            "titulo": titulo,
            "mensajes": self.mensajes,
        }

        idx = next(
            (i for i, c in enumerate(self.conversaciones) if c["id"] == self.id_actual),
            None,
        )
        if idx is not None:
            self.conversaciones[idx] = entrada
        else:
            self.conversaciones.insert(0, entrada)

    def _extraer_texto(self, datos: bytes, nombre: str) -> str:
        """Despacha al extractor correcto según la extensión del archivo."""
        ext = nombre.lower().rsplit(".", 1)[-1] if "." in nombre else ""
        extractor = EXTRACTORES.get(ext)
        if extractor is None:
            extensiones = ", ".join(sorted(EXTRACTORES.keys()))
            raise ValueError(
                f"Formato '.{ext}' no soportado. Formatos válidos: {extensiones}"
            )
        return extractor(datos)

    # ---------- Acciones de UI ----------

    def set_pregunta(self, texto: str):
        self.pregunta_actual = texto

    def usar_sugerencia(self, texto: str):
        self.pregunta_actual = texto

    def nueva_conversacion(self):
        self._guardar_actual()
        self.mensajes = []
        self.id_actual = str(uuid.uuid4())
        self.pregunta_actual = ""
        self.nombre_archivo = ""
        self.texto_archivo = ""

    def cargar_conversacion(self, conv_id: str):
        self._guardar_actual()
        conv = next((c for c in self.conversaciones if c["id"] == conv_id), None)
        if conv:
            self.mensajes = list(conv["mensajes"])
            self.id_actual = conv_id
            self.pregunta_actual = ""
            self.nombre_archivo = ""
            self.texto_archivo = ""

    def eliminar_conversacion(self, conv_id: str):
        self.conversaciones = [c for c in self.conversaciones if c["id"] != conv_id]
        if conv_id == self.id_actual:
            self.mensajes = []
            self.id_actual = ""

    def quitar_archivo(self):
        self.nombre_archivo = ""
        self.texto_archivo = ""

    async def manejar_subida(self, archivos: list[rx.UploadFile]):
        if not archivos:
            return
        self.procesando_archivo = True
        yield

        archivo = archivos[0]
        datos = await archivo.read()
        nombre = archivo.name or "documento"

        try:
            texto_total = self._extraer_texto(datos, nombre)

            if not texto_total.strip():
                self.texto_archivo = ""
                self.nombre_archivo = ""
                self.mensajes.append({
                    "rol": "assistant",
                    "contenido": (
                        f"⚠️ No pude extraer texto de '{nombre}'. Si es una imagen o "
                        f"PDF escaneado, puede que el OCR no haya detectado texto legible."
                    ),
                })
            else:
                self.texto_archivo = texto_total[:6000]
                self.nombre_archivo = nombre
        except ValueError as e:
            # Formato no soportado
            self.mensajes.append({"rol": "assistant", "contenido": f"⚠️ {e}"})
        except Exception as e:
            self.mensajes.append({
                "rol": "assistant",
                "contenido": f"⚠️ Error leyendo '{nombre}': {e}",
            })

        self.procesando_archivo = False
        yield

    async def enviar_mensaje(self):
        if not self.pregunta_actual.strip() and not self.texto_archivo:
            return

        if not self.id_actual:
            self.id_actual = str(uuid.uuid4())

        texto_usuario = self.pregunta_actual.strip()
        etiqueta_archivo = f"📎 {self.nombre_archivo}" if self.nombre_archivo else ""

        mensaje_visible = texto_usuario
        if etiqueta_archivo:
            mensaje_visible = f"{etiqueta_archivo}\n{texto_usuario}".strip()

        self.mensajes.append({"rol": "user", "contenido": mensaje_visible})

        contenido_para_ia = texto_usuario
        if self.texto_archivo:
            contenido_para_ia = (
                f"El usuario adjuntó un documento llamado '{self.nombre_archivo}' "
                f"con el siguiente contenido:\n\n{self.texto_archivo}\n\n"
                f"Pregunta del usuario sobre el documento: {texto_usuario or 'Resume el documento.'}"
            )

        self.pregunta_actual = ""
        self.nombre_archivo = ""
        self.texto_archivo = ""
        self.esta_escribiendo = True

        self.mensajes.append({"rol": "assistant", "contenido": ""})
        yield

        historial_api = [
            {"role": m["rol"], "content": m["contenido"]} for m in self.mensajes[:-2]
        ]
        historial_api.append({"role": "user", "content": contenido_para_ia})

        url = "http://127.0.0.1:8080/v1/chat/completions"
        payload = {
            "messages": historial_api,
            "stream": True,
            "temperature": 0.7,
        }

        try:
            async with httpx.AsyncClient(timeout=None) as client:
                async with client.stream("POST", url, json=payload) as response:
                    async for linea in response.aiter_lines():
                        if not linea.startswith("data: "):
                            continue
                        data_str = linea[len("data: "):]
                        if data_str.strip() == "[DONE]":
                            break
                        try:
                            data = json.loads(data_str)
                            delta = data["choices"][0]["delta"].get("content", "")
                            if delta:
                                nuevo = dict(self.mensajes[-1])
                                nuevo["contenido"] += delta
                                self.mensajes[-1] = nuevo
                                yield
                        except (json.JSONDecodeError, KeyError, IndexError):
                            continue
        except Exception as e:
            nuevo = dict(self.mensajes[-1])
            nuevo["contenido"] = f"⚠️ Error conectando con la IA: {e}"
            self.mensajes[-1] = nuevo
            yield

        self.esta_escribiendo = False
        self._guardar_actual()
        yield

    @rx.var
    def hay_mensajes(self) -> bool:
        return len(self.mensajes) > 0


# ---------- Componentes visuales ----------

def item_historial(conv: dict) -> rx.Component:
    return rx.hstack(
        rx.text(
            conv["titulo"],
            color="white",
            font_size="13px",
            no_of_lines=1,
            flex="1",
        ),
        rx.icon(
            "trash-2",
            size=14,
            color="gray",
            cursor="pointer",
            on_click=[
                rx.stop_propagation,
                ChatState.eliminar_conversacion(conv["id"]),
            ],
            _hover={"color": "#f87171"},
        ),
        on_click=ChatState.cargar_conversacion(conv["id"]),
        bg=rx.cond(conv["id"] == ChatState.id_actual, f"{MORADO}22", "transparent"),
        border=rx.cond(
            conv["id"] == ChatState.id_actual,
            f"1px solid {MORADO}55",
            "1px solid transparent",
        ),
        border_radius="8px",
        padding="10px 12px",
        cursor="pointer",
        align="center",
        _hover={"bg": TARJETA},
        width="100%",
    )


def historial() -> rx.Component:
    return rx.cond(
        ChatState.conversaciones.length() > 0,
        rx.vstack(
            rx.text(
                "HISTORIAL",
                color="gray",
                font_size="11px",
                font_weight="bold",
                letter_spacing="1px",
            ),
            rx.vstack(
                rx.foreach(ChatState.conversaciones, item_historial),
                spacing="1",
                align_items="stretch",
                width="100%",
                max_height="280px",
                overflow_y="auto",
            ),
            spacing="2",
            align_items="stretch",
            width="100%",
            margin_top="16px",
        ),
    )


def sidebar() -> rx.Component:
    return rx.box(
        rx.vstack(
            rx.hstack(
                rx.box(
                    rx.icon("sparkles", color="white", size=18),
                    bg=f"linear-gradient(135deg, {MORADO}, {TURQUESA})",
                    padding="8px",
                    border_radius="10px",
                ),
                rx.heading("AURA CHAT", size="4", color="white", letter_spacing="1px"),
                spacing="3",
                align="center",
                padding_bottom="20px",
            ),
            rx.button(
                rx.icon("plus", size=16),
                "Nueva conversación",
                on_click=ChatState.nueva_conversacion,
                width="100%",
                bg="transparent",
                border=f"1px solid {MORADO}",
                color="white",
                border_radius="10px",
                padding="20px",
                cursor="pointer",
                _hover={"bg": f"{MORADO}22"},
            ),
            rx.divider(border_color=BORDE, margin_y="20px"),
            historial(),
            rx.divider(border_color=BORDE, margin_y="20px"),
            rx.text(
                "ESTADO DEL MODELO",
                color="gray",
                font_size="11px",
                letter_spacing="1px",
                font_weight="bold",
            ),
            rx.box(
                rx.hstack(
                    rx.box(
                        rx.icon("bot", color="white", size=18),
                        bg=f"linear-gradient(135deg, {MORADO}, {TURQUESA})",
                        padding="8px",
                        border_radius="10px",
                    ),
                    rx.vstack(
                        rx.hstack(
                            rx.text("Phi-4 Mini 3.8B", color="white", font_weight="bold", font_size="14px"),
                            rx.box(bg=VERDE_ONLINE, width="8px", height="8px", border_radius="50%"),
                            spacing="2",
                            align="center",
                        ),
                        rx.text("Ejecutándose localmente", color="gray", font_size="12px"),
                        spacing="0",
                        align_items="start",
                    ),
                    spacing="3",
                    align="center",
                ),
                bg=TARJETA,
                border=f"1px solid {BORDE}",
                border_radius="12px",
                padding="12px",
                margin_top="10px",
                width="100%",
            ),
            spacing="2",
            align_items="stretch",
            width="100%",
        ),
        bg=SIDEBAR,
        border_right=f"1px solid {BORDE}",
        padding="20px",
        width="280px",
        min_height="100vh",
        position="sticky",
        top="0",
        overflow_y="auto",
    )


def tarjeta_sugerencia(sugerencia: dict) -> rx.Component:
    return rx.box(
        rx.hstack(
            rx.icon(sugerencia["icono"], color=TURQUESA, size=18),
            rx.text(sugerencia["titulo"], color="white", font_weight="bold"),
            spacing="2",
            align="center",
        ),
        rx.text(
            sugerencia["texto"],
            color="gray",
            font_size="13px",
            margin_top="8px",
        ),
        bg=TARJETA,
        border=f"1px solid {BORDE}",
        border_radius="14px",
        padding="18px",
        cursor="pointer",
        on_click=ChatState.usar_sugerencia(sugerencia["texto"]),
        _hover={"border_color": MORADO, "transform": "translateY(-2px)"},
        transition="all 0.15s ease",
        width="100%",
    )


def insignia(texto: str, color: str) -> rx.Component:
    return rx.box(
        rx.text(texto, font_size="12px", color=color, font_weight="bold"),
        bg=f"{color}1A",
        border=f"1px solid {color}55",
        border_radius="20px",
        padding="6px 14px",
    )


def pantalla_bienvenida() -> rx.Component:
    return rx.vstack(
        rx.box(
            rx.icon("sparkles", color="white", size=32),
            bg=f"linear-gradient(135deg, {MORADO}, {TURQUESA})",
            padding="18px",
            border_radius="50%",
            margin_bottom="20px",
        ),
        rx.heading(
            "¿En qué puedo ayudarte hoy?",
            size="7",
            color="white",
            text_align="center",
        ),
        rx.text(
            "Elige un tema sugerido o escribe tu propia consulta.",
            color="gray",
            margin_bottom="20px",
        ),
        rx.grid(
            rx.foreach(SUGERENCIAS, tarjeta_sugerencia),
            columns="2",
            spacing="4",
            width="100%",
            max_width="700px",
        ),
        rx.hstack(
            insignia("Modelo: Phi-4 Mini 3.8B", MORADO),
            insignia("Streaming en tiempo real", TURQUESA),
            insignia("PDF · Word · Excel · TXT · Imágenes (OCR)", VERDE_ONLINE),
            spacing="3",
            margin_top="24px",
            wrap="wrap",
            justify="center",
        ),
        align="center",
        justify="center",
        min_height="60vh",
        width="100%",
    )


# Mapeo de componentes Markdown para que las respuestas se vean con
# formato real (código, negritas, listas, citas, etc.) y no como texto plano.
def _componentes_markdown():
    return {
        "code": lambda text, **props: rx.code(
            text, bg="#00000055", color=TURQUESA, padding="2px 6px",
            border_radius="4px", **props,
        ),
        "codeblock": lambda text, **props: rx.code_block(
            text,
            theme=rx.code_block.themes.one_dark,
            border_radius="10px",
            margin_y="8px",
            **props,
        ),
        "p": lambda text, **props: rx.text(
            text, color="white", margin_y="4px", white_space="pre-wrap", **props,
        ),
        "strong": lambda text, **props: rx.text(
            text, as_="b", font_weight="bold", color="white", **props,
        ),
        "em": lambda text, **props: rx.text(
            text, as_="i", font_style="italic", color="white", **props,
        ),
        "ul": lambda *children, **props: rx.list(
            *children, margin_y="6px", padding_left="20px", **props,
        ),
        "li": lambda *children, **props: rx.list_item(
            *children, color="white", **props,
        ),
        "a": lambda text, **props: rx.link(
            text, color=TURQUESA, **props,
        ),
        "h1": lambda text, **props: rx.heading(text, size="5", color="white", margin_y="8px", **props),
        "h2": lambda text, **props: rx.heading(text, size="4", color="white", margin_y="8px", **props),
        "h3": lambda text, **props: rx.heading(text, size="3", color="white", margin_y="6px", **props),
    }


def burbuja_mensaje(mensaje: dict) -> rx.Component:
    es_usuario = mensaje["rol"] == "user"
    return rx.hstack(
        rx.cond(
            ~es_usuario,
            rx.box(
                rx.icon("bot", color="white", size=16),
                bg=f"linear-gradient(135deg, {MORADO}, {TURQUESA})",
                padding="8px",
                border_radius="50%",
            ),
        ),
        rx.box(
            rx.cond(
                es_usuario,
                # El mensaje del usuario se muestra como texto plano
                rx.text(mensaje["contenido"], white_space="pre-wrap", color="white"),
                # La respuesta del asistente se renderiza con Markdown
                rx.markdown(
                    mensaje["contenido"],
                    component_map=_componentes_markdown(),
                ),
            ),
            bg=rx.cond(es_usuario, MORADO, TARJETA),
            border=rx.cond(es_usuario, "none", f"1px solid {BORDE}"),
            padding="12px 16px",
            border_radius="14px",
            max_width="70%",
        ),
        width="100%",
        justify=rx.cond(es_usuario, "end", "start"),
        margin_y="10px",
    )


def area_chat() -> rx.Component:
    return rx.vstack(
        rx.foreach(ChatState.mensajes, burbuja_mensaje),
        width="100%",
        max_width="800px",
        align_items="stretch",
        padding_y="20px",
    )


def chip_archivo_adjunto() -> rx.Component:
    return rx.cond(
        ChatState.nombre_archivo != "",
        rx.hstack(
            rx.icon("file-text", color=TURQUESA, size=16),
            rx.text(ChatState.nombre_archivo, color="white", font_size="13px"),
            rx.icon(
                "x",
                color="gray",
                size=14,
                cursor="pointer",
                on_click=ChatState.quitar_archivo,
            ),
            bg=TARJETA,
            border=f"1px solid {TURQUESA}55",
            border_radius="20px",
            padding="6px 12px",
            spacing="2",
            align="center",
            margin_bottom="8px",
        ),
    )


def caja_entrada() -> rx.Component:
    return rx.box(
        chip_archivo_adjunto(),
        rx.hstack(
            rx.upload(
                rx.icon("paperclip", color="gray", size=18, cursor="pointer"),
                id="subir_archivo",
                accept={
                    "application/pdf": [".pdf"],
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.document": [".docx"],
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": [".xlsx"],
                    "text/plain": [".txt"],
                    "image/png": [".png"],
                    "image/jpeg": [".jpg", ".jpeg"],
                    "image/webp": [".webp"],
                },
                max_files=1,
                multiple=False,
                on_drop=ChatState.manejar_subida(rx.upload_files(upload_id="subir_archivo")),
                border="none",
                padding="0",
                bg="transparent",
            ),
            rx.input(
                value=ChatState.pregunta_actual,
                on_change=ChatState.set_pregunta,
                placeholder="Escribe tu mensaje...",
                width="100%",
                size="3",
                bg=TARJETA,
                border=f"1px solid {BORDE}",
                color="white",
                border_radius="12px",
                height="52px",
                padding_inline="16px",
                _placeholder={"color": "gray"},
                _focus={"border_color": MORADO},
            ),
            rx.button(
                rx.icon("send", size=18),
                on_click=ChatState.enviar_mensaje,
                loading=ChatState.esta_escribiendo,
                bg=f"linear-gradient(135deg, {MORADO}, {TURQUESA})",
                color="white",
                border_radius="12px",
                height="52px",
                padding="0 20px",
                cursor="pointer",
            ),
            width="100%",
            max_width="800px",
            spacing="3",
            align="center",
        ),
        rx.text(
            "Impulsado por tu modelo local (llama.cpp) · PDF, Word, Excel, TXT e imágenes (OCR)",
            color="gray",
            font_size="11px",
            text_align="center",
            margin_top="10px",
        ),
        width="100%",
        display="flex",
        flex_direction="column",
        align_items="center",
        position="sticky",
        bottom="0",
        bg=f"linear-gradient(to top, {NEGRO} 60%, transparent)",
        padding_top="20px",
        padding_bottom="20px",
    )


def index() -> rx.Component:
    return rx.hstack(
        sidebar(),
        rx.box(
            rx.vstack(
                rx.cond(
                    ChatState.hay_mensajes,
                    area_chat(),
                    pantalla_bienvenida(),
                ),
                caja_entrada(),
                align_items="center",
                width="100%",
                min_height="100vh",
                justify_content="space-between",
                padding="30px",
            ),
            width="100%",
        ),
        spacing="0",
        width="100%",
        bg=NEGRO,
        min_height="100vh",
        align_items="start",
    )


app = rx.App(
    theme=rx.theme(appearance="dark", accent_color="purple"),
)
app.add_page(index, route="/", title="Aura Chat")
