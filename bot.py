import json
import os
from pathlib import Path
from datetime import datetime
from zoneinfo import ZoneInfo

import gspread
from dotenv import load_dotenv
from telegram import Update, ReplyKeyboardMarkup
from telegram.ext import (
    Application,
    CommandHandler,
    MessageHandler,
    ConversationHandler,
    ContextTypes,
    filters,
)


# ==================================================
# 1. CONFIGURACIÓN
# ==================================================

BASE_DIR = Path(__file__).resolve().parent
load_dotenv(BASE_DIR / ".env")

TOKEN = os.getenv("TELEGRAM_TOKEN")

# Google Sheets (los registros se guardan aquí, no en disco)
GOOGLE_CREDENTIALS = os.getenv("GOOGLE_CREDENTIALS")  # contenido del JSON
SHEET_ID = os.getenv("SHEET_ID")                      # ID de la hoja

# Render define estas dos variables automáticamente
RENDER_URL = os.getenv("RENDER_EXTERNAL_URL")
PORT = int(os.getenv("PORT", "10000"))

ZONA_HORARIA = ZoneInfo("America/Guayaquil")

ENCABEZADOS = [
    "Registro",
    "Fecha de actualización",
    "Nombre de usuario",
    "Departamento",
    "Estado de actualización",
]

# Estados de ConversationHandler
REGION, USUARIO, DEPARTAMENTO, ESTADO, BUSCAR, ELIMINAR, CONFIRMAR = range(7)

# Textos de los botones del menú
BOTONES_MENU = [
    ["📝 Nuevo registro", "🔎 Buscar usuario"],
    ["🗑 Eliminar usuario", "❌ Cancelar"],
]

REGIONES = ["R1", "R2"]
BOTONES_REGION = [REGIONES, ["❌ Cancelar"]]
BOTONES_ESTADO = [["Realizado", "Pendiente"]]
BOTONES_CONFIRMACION = [["Sí, eliminar", "No, cancelar"]]

FILTRO_MENU = filters.Regex(
    r"^(📝 Nuevo registro|🔎 Buscar usuario|🗑 Eliminar usuario|❌ Cancelar)$"
)


def teclado_menu():
    return ReplyKeyboardMarkup(
        BOTONES_MENU,
        resize_keyboard=True,
    )



# ==================================================
# 2. CONEXIÓN A GOOGLE SHEETS
# ==================================================

_hoja = None


def obtener_hoja():
    """Conecta con la hoja 'Registros' (la crea/prepara si hace falta)."""
    global _hoja

    if _hoja is None:
        if not GOOGLE_CREDENTIALS or not SHEET_ID:
            raise ValueError(
                "Faltan GOOGLE_CREDENTIALS o SHEET_ID en las variables "
                "de entorno."
            )

        cliente = gspread.service_account_from_dict(
            json.loads(GOOGLE_CREDENTIALS)
        )
        libro = cliente.open_by_key(SHEET_ID)

        try:
            hoja = libro.worksheet("Registros")
        except gspread.WorksheetNotFound:
            hoja = libro.sheet1
            hoja.update_title("Registros")

        if not hoja.get_all_values():
            hoja.append_row(ENCABEZADOS)

        _hoja = hoja

    return _hoja


# ==================================================
# 3. FUNCIONES DE CONSULTA Y FORMATO
# ==================================================

def consultar_usuario(usuario):
    """Devuelve (número de fila, registro) o (None, None)."""

    usuario = usuario.strip().upper()
    filas = obtener_hoja().get_all_values()

    for numero_fila, fila in enumerate(filas[1:], start=2):
        fila = fila + [""] * (len(ENCABEZADOS) - len(fila))

        if fila[2].strip().upper() == usuario:
            return numero_fila, fila

    return None, None


def formatear_fecha(fecha):
    if isinstance(fecha, datetime):
        return fecha.strftime("%d/%m/%Y")

    if hasattr(fecha, "strftime"):
        return fecha.strftime("%d/%m/%Y")

    return str(fecha or "")


def texto_registro(registro):
    return (
        f"Región: {registro[0]}\n"
        f"Fecha: {formatear_fecha(registro[1])}\n"
        f"Usuario: {registro[2]}\n"
        f"Departamento: {registro[3]}\n"
        f"Estado: {registro[4]}"
    )

# ==================================================
# 4. GUARDAR REGISTROS
# ==================================================

def guardar_registro(usuario, departamento, estado, region):
    usuario = usuario.strip().upper()
    departamento = departamento.strip().upper()

    fila_existente, _ = consultar_usuario(usuario)
    if fila_existente is not None:
        return False

    fecha = datetime.now(ZONA_HORARIA).strftime("%d/%m/%Y")

    # RAW guarda la fecha como texto tal cual, sin que Sheets la reinterprete.
    obtener_hoja().append_row(
        [region, fecha, usuario, departamento, estado],
        value_input_option="RAW",
    )

    return True


# ==================================================
# 5. MENÚ PRINCIPAL Y NAVEGACIÓN
# ==================================================

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data.clear()

    await update.message.reply_text(
        "¡Bienvenido al sistema de registro!\n\n"
        "Selecciona una operación:",
        reply_markup=teclado_menu(),
    )

    return ConversationHandler.END


async def menu_desde_texto(
    update: Update,
    context: ContextTypes.DEFAULT_TYPE,
):
    opcion = update.message.text

    if opcion == "📝 Nuevo registro":
        return await nuevo(update, context)

    if opcion == "🔎 Buscar usuario":
        return await iniciar_busqueda(update, context)

    if opcion == "🗑 Eliminar usuario":
        return await iniciar_eliminacion(update, context)

    if opcion == "❌ Cancelar":
        return await cancelar(update, context)

    return ConversationHandler.END


# ==================================================
# 6. NUEVO REGISTRO
# ==================================================

async def nuevo(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data.clear()

    await update.message.reply_text(
        "📝 NUEVO REGISTRO\n\n"
        "Paso 1 de 4\n"
        "Selecciona la región:",
        reply_markup=ReplyKeyboardMarkup(
            BOTONES_REGION,
            resize_keyboard=True,
            one_time_keyboard=True,
        ),
    )

    return REGION


async def recibir_region(
    update: Update,
    context: ContextTypes.DEFAULT_TYPE,
):
    region = update.message.text.strip().upper()

    if region not in REGIONES:
        await update.message.reply_text("Selecciona R1 o R2.")
        return REGION

    context.user_data["region"] = region

    await update.message.reply_text(
        f"Región: {region}\n\n"
        "Paso 2 de 4\n"
        "Escribe el nombre del usuario.\n"
        "Se guardará automáticamente en MAYÚSCULAS.",
        reply_markup=teclado_menu(),
    )

    return USUARIO


async def recibir_usuario(
    update: Update,
    context: ContextTypes.DEFAULT_TYPE,
):
    usuario = update.message.text.strip().upper()

    if not usuario:
        await update.message.reply_text("Escribe un usuario válido.")
        return USUARIO

    _, existente = consultar_usuario(usuario)

    if existente is not None:
        await update.message.reply_text(
            f"El usuario {usuario} ya está registrado.\n"
            "No se permiten duplicados.\n\n"
            "Escribe otro usuario:"
        )
        return USUARIO

    context.user_data["usuario"] = usuario

    await update.message.reply_text(
        f"Usuario: {usuario}\n\n"
        "Paso 3 de 4\n"
        "¿A qué departamento pertenece?\n"
        "Se guardará automáticamente en MAYÚSCULAS."
    )

    return DEPARTAMENTO


async def recibir_departamento(
    update: Update,
    context: ContextTypes.DEFAULT_TYPE,
):
    departamento = update.message.text.strip().upper()

    if not departamento:
        await update.message.reply_text(
            "Escribe un departamento válido."
        )
        return DEPARTAMENTO

    context.user_data["departamento"] = departamento

    await update.message.reply_text(
        "Paso 4 de 4\n"
        "Selecciona el estado del equipo:",
        reply_markup=ReplyKeyboardMarkup(
            BOTONES_ESTADO,
            resize_keyboard=True,
            one_time_keyboard=True,
        ),
    )

    return ESTADO


async def recibir_estado(
    update: Update,
    context: ContextTypes.DEFAULT_TYPE,
):
    respuesta = update.message.text.strip().casefold()

    opciones = {
        "realizado": "Realizado",
        "pendiente": "Pendiente",
    }

    if respuesta not in opciones:
        await update.message.reply_text(
            "Selecciona Realizado o Pendiente."
        )
        return ESTADO

    estado = opciones[respuesta]
    region = context.user_data.get("region")
    usuario = context.user_data.get("usuario")
    departamento = context.user_data.get("departamento")

    try:
        guardado = guardar_registro(
            usuario,
            departamento,
            estado,
            region,
        )

        if not guardado:
            await update.message.reply_text(
                "Ese usuario ya existe. No se guardó el registro.\n\n"
                "Puedes elegir otra operación:",
                reply_markup=teclado_menu(),
            )
        else:
            fecha = datetime.now(ZONA_HORARIA).strftime("%d/%m/%Y")

            await update.message.reply_text(
                "✅ REGISTRO GUARDADO\n\n"
                f"Región: {region}\n"
                f"Fecha: {fecha}\n"
                f"Usuario: {usuario}\n"
                f"Departamento: {departamento}\n"
                f"Estado: {estado}\n\n"
                "Puedes elegir otra operación:",
                reply_markup=teclado_menu(),
            )

    except Exception as error:
        print(f"Error al guardar: {error}")

        await update.message.reply_text(
            "No se pudo guardar el registro.\n"
            "Inténtalo de nuevo en unos segundos.",
            reply_markup=teclado_menu(),
        )

    context.user_data.clear()
    return ConversationHandler.END


# ==================================================
# 7. BUSCAR USUARIO
# ==================================================

async def iniciar_busqueda(
    update: Update,
    context: ContextTypes.DEFAULT_TYPE,
):
    context.user_data.clear()

    await update.message.reply_text(
        "🔎 BUSCAR REGISTRO\n\n"
        "Escribe el nombre del usuario que deseas consultar:",
        reply_markup=teclado_menu(),
    )

    return BUSCAR


async def buscar(update: Update, context: ContextTypes.DEFAULT_TYPE):
    usuario = update.message.text.strip().upper()

    if not usuario:
        await update.message.reply_text("Escribe un usuario válido.")
        return BUSCAR

    try:
        numero, registro = consultar_usuario(usuario)

        if registro is not None:
            await update.message.reply_text(
                "✅ USUARIO ENCONTRADO\n\n"
                f"{texto_registro(registro)}\n\n"
                f"Fila en la hoja: {numero}\n\n"
                "Puedes elegir otra operación:",
                reply_markup=teclado_menu(),
            )
        else:
            await update.message.reply_text(
                f"No se encontró el usuario {usuario}.\n\n"
                "Puedes elegir otra operación:",
                reply_markup=teclado_menu(),
            )

    except Exception as error:
        print(f"Error al buscar: {error}")

        await update.message.reply_text(
            "No se pudo consultar la hoja de registros. "
            "Inténtalo de nuevo en unos segundos.",
            reply_markup=teclado_menu(),
        )

    context.user_data.clear()
    return ConversationHandler.END


# ==================================================
# 8. ELIMINAR USUARIO
# ==================================================

async def iniciar_eliminacion(
    update: Update,
    context: ContextTypes.DEFAULT_TYPE,
):
    context.user_data.clear()

    await update.message.reply_text(
        "🗑 ELIMINAR REGISTRO\n\n"
        "Escribe el nombre del usuario que deseas eliminar:",
        reply_markup=teclado_menu(),
    )

    return ELIMINAR


async def preparar_eliminacion(
    update: Update,
    context: ContextTypes.DEFAULT_TYPE,
):
    usuario = update.message.text.strip().upper()

    if not usuario:
        await update.message.reply_text("Escribe un usuario válido.")
        return ELIMINAR

    try:
        numero, registro = consultar_usuario(usuario)

        if registro is None:
            await update.message.reply_text(
                f"No se encontró el usuario {usuario}.\n\n"
                "Puedes elegir otra operación:",
                reply_markup=teclado_menu(),
            )
            context.user_data.clear()
            return ConversationHandler.END

        context.user_data["usuario_eliminar"] = usuario

        await update.message.reply_text(
            "⚠️ CONFIRMA LA ELIMINACIÓN\n\n"
            f"{texto_registro(registro)}\n\n"
            "¿Deseas eliminar este registro?",
            reply_markup=ReplyKeyboardMarkup(
                BOTONES_CONFIRMACION,
                resize_keyboard=True,
                one_time_keyboard=True,
            ),
        )

        return CONFIRMAR

    except Exception as error:
        print(f"Error al preparar eliminación: {error}")

        await update.message.reply_text(
            "No se pudo consultar el registro.",
            reply_markup=teclado_menu(),
        )

        context.user_data.clear()
        return ConversationHandler.END


async def confirmar_eliminacion(
    update: Update,
    context: ContextTypes.DEFAULT_TYPE,
):
    respuesta = update.message.text.strip().casefold()

    if respuesta == "no, cancelar":
        await update.message.reply_text(
            "Eliminación cancelada. Puedes elegir otra operación:",
            reply_markup=teclado_menu(),
        )

        context.user_data.clear()
        return ConversationHandler.END

    if respuesta != "sí, eliminar":
        await update.message.reply_text(
            "Selecciona Sí, eliminar o No, cancelar."
        )
        return CONFIRMAR

    usuario = context.user_data.get("usuario_eliminar")

    try:
        numero, registro = consultar_usuario(usuario)

        if registro is None:
            await update.message.reply_text(
                "El registro ya no existe.",
                reply_markup=teclado_menu(),
            )
            context.user_data.clear()
            return ConversationHandler.END

        obtener_hoja().delete_rows(numero)

        await update.message.reply_text(
            f"✅ Registro de {usuario} eliminado correctamente.\n\n"
            "Puedes elegir otra operación:",
            reply_markup=teclado_menu(),
        )

    except Exception as error:
        print(f"Error al eliminar: {error}")

        await update.message.reply_text(
            "No se pudo eliminar el registro. "
            "Inténtalo de nuevo en unos segundos.",
            reply_markup=teclado_menu(),
        )

    context.user_data.clear()
    return ConversationHandler.END


# ==================================================
# 9. CANCELAR OPERACIONES
# ==================================================

async def cancelar(
    update: Update,
    context: ContextTypes.DEFAULT_TYPE,
):
    context.user_data.clear()

    await update.message.reply_text(
        "Operación cancelada. Puedes elegir otra operación:",
        reply_markup=teclado_menu(),
    )

    return ConversationHandler.END


async def sesion_perdida(
    update: Update,
    context: ContextTypes.DEFAULT_TYPE,
):
    await update.message.reply_text(
        "No hay una operación en curso (puede que el bot se haya "
        "reiniciado). Elige una opción del menú:",
        reply_markup=teclado_menu(),
    )


# ==================================================
# 10. CONFIGURAR CONVERSACIONES Y EJECUTAR BOT
# ==================================================

def handlers_de_estado(funcion_texto):
    return [
        # Los botones del menú se procesan antes que el texto normal.
        MessageHandler(FILTRO_MENU, menu_desde_texto),
        MessageHandler(
            filters.TEXT & ~filters.COMMAND,
            funcion_texto,
        ),
    ]


def main():
    if not TOKEN:
        raise ValueError(
            "No se encontró TELEGRAM_TOKEN en el archivo .env. "
            "Verifica que el archivo .env esté junto a bot.py."
        )

    obtener_hoja()  # falla al arrancar si las credenciales están mal

    app = Application.builder().token(TOKEN).build()

    conversacion = ConversationHandler(
        entry_points=[
            CommandHandler("start", start),
            CommandHandler("nuevo", nuevo),
            CommandHandler("buscar", iniciar_busqueda),
            CommandHandler("eliminar", iniciar_eliminacion),
            CommandHandler("cancelar", cancelar),
            MessageHandler(FILTRO_MENU, menu_desde_texto),
        ],
        states={
            REGION: handlers_de_estado(recibir_region),

            USUARIO: handlers_de_estado(recibir_usuario),

            DEPARTAMENTO: handlers_de_estado(recibir_departamento),

            ESTADO: [
                MessageHandler(FILTRO_MENU, menu_desde_texto),
                MessageHandler(
                    filters.Regex(r"^(Realizado|Pendiente)$"),
                    recibir_estado,
                ),
                MessageHandler(
                    filters.TEXT & ~filters.COMMAND,
                    recibir_estado,
                ),
            ],

            BUSCAR: handlers_de_estado(buscar),

            ELIMINAR: handlers_de_estado(preparar_eliminacion),

            CONFIRMAR: [
                MessageHandler(FILTRO_MENU, menu_desde_texto),
                MessageHandler(
                    filters.Regex(r"^(Sí, eliminar|No, cancelar)$"),
                    confirmar_eliminacion,
                ),
                MessageHandler(
                    filters.TEXT & ~filters.COMMAND,
                    confirmar_eliminacion,
                ),
            ],
        },

        # Permite cambiar de operación aunque haya una conversación activa.
        fallbacks=[
            CommandHandler("start", start),
            CommandHandler("nuevo", nuevo),
            CommandHandler("buscar", iniciar_busqueda),
            CommandHandler("eliminar", iniciar_eliminacion),
            CommandHandler("cancelar", cancelar),
        ],

        allow_reentry=True,
    )

    app.add_handler(conversacion)

    # Si el servicio se apagó a mitad de una conversación, el estado se pierde.
    # Este aviso evita que el bot parezca "muerto".
    app.add_handler(
        MessageHandler(filters.TEXT & ~filters.COMMAND, sesion_perdida)
    )

    print("Bot de registro iniciado correctamente...")

    if RENDER_URL:
        # En Render: webhook (Telegram despierta el servicio al escribir).
        app.run_webhook(
            listen="0.0.0.0",
            port=PORT,
            url_path=TOKEN,
            webhook_url=f"{RENDER_URL}/{TOKEN}",
        )
    else:
        # En tu PC: polling.
        app.run_polling()


if __name__ == "__main__":
    main()
