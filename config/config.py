import configparser
from pathlib import Path


class ConfigSwift:
    """Manejador de configuración del proceso SWIFT (basado en .ini)."""

    def __init__(self, ruta_ini: str = "config_swift.ini"):
        self.config_file = Path(ruta_ini)
        self.config = configparser.ConfigParser()
        self._cargado = False

    # ------------------------------------------------------------------
    def cargar(self) -> bool:
        if not self.config_file.exists():
            return False
        self.config.read(self.config_file, encoding="utf-8")
        self._cargado = True
        return True

    def crear_plantilla(self) -> Path:
        """
        Crea config_swift.ini con valores por defecto si no existe.
        Devuelve la ruta del archivo creado.
        """
        if self.config_file.exists():
            return self.config_file
        self.config_file.write_text(PLANTILLA_INI, encoding="utf-8")
        return self.config_file

    def existe(self) -> bool:
        return self.config_file.exists()

    def _check(self):
        if not self._cargado:
            raise RuntimeError("Configuración no cargada. Llame a cargar() primero.")

    # ------------------------------------------------------------------
    # Correo
    # ------------------------------------------------------------------
    @property
    def correo(self) -> dict:
        self._check()
        s = self.config["CORREO"]
        return {
            "direccion": s["direccion"],
            "usuario": s["usuario"],
            "password": s["password"],
            "servidor": s["servidor"],
        }

    # ------------------------------------------------------------------
    # Empresas
    # ------------------------------------------------------------------
    @property
    def empresas(self) -> dict:
        """
        Devuelve {clave: {nombre, nit, identificadores[list], ruta_raiz[Path]}}
        Clave = nombre de la sección sin el prefijo 'EMPRESA_'.
        """
        self._check()
        resultado = {}
        for seccion in self.config.sections():
            if not seccion.startswith("EMPRESA_"):
                continue
            key = seccion.replace("EMPRESA_", "")
            s = self.config[seccion]
            resultado[key] = {
                "nombre": s["nombre"],
                "nit": s["nit"],
                "identificadores": [
                    x.strip().lower() for x in s["identificadores"].split(",")
                ],
                "carpeta_empresa": s.get("carpeta_empresa", key.upper()),
            }
        return resultado

    # ------------------------------------------------------------------
    # Subcarpetas
    # ------------------------------------------------------------------
    @property
    def subcarpetas(self) -> dict:
        self._check()
        s = self.config["SUBCARPETAS"]
        return {
            "SWIFT": s["swift"],
            "DECLARACION": s["declaracion"],
            "LIQUIDACION": s["liquidacion"],
            "REVISION": s["revision"],
        }

    # ------------------------------------------------------------------
    # Archivos de control
    # ------------------------------------------------------------------
    @property
    def ruta_xlsm_control(self) -> Path:
        self._check()
        return Path(self.config["ARCHIVOS_CONTROL"]["xlsm_control"])

    @property
    def base_proyecciones(self) -> Path:
        self._check()
        return Path(self.config["ARCHIVOS_CONTROL"]["base_proyecciones"])

    # ------------------------------------------------------------------
    # Clasificación por nombre de archivo
    # ------------------------------------------------------------------
    @property
    def clasificacion(self) -> dict:
        self._check()
        s = self.config["CLASIFICACION"]
        return {
            "DECLARACION": [x.strip().lower() for x in s["declaracion"].split(",")],
            "LIQUIDACION": [x.strip().lower() for x in s["liquidacion"].split(",")],
            "SWIFT": [x.strip().lower() for x in s["swift"].split(",")],
        }

    # ------------------------------------------------------------------
    # Responsables (proveedor → correo)
    # ------------------------------------------------------------------
    @property
    def responsables(self) -> dict:
        self._check()
        return {k.strip().lower(): v for k, v in self.config["RESPONSABLES"].items()}

    @property
    def notificacion_area(self) -> str:
        self._check()
        return self.config["NOTIFICACIONES"]["area"]

    # ------------------------------------------------------------------
    # Parámetros operativos
    # ------------------------------------------------------------------
    @property
    def carpeta_temp(self) -> Path:
        self._check()
        return Path(self.config["OPERATIVO"]["carpeta_temp"])

    @property
    def ruta_raiz(self) -> Path:
        self._check()
        return Path(self.config["OPERATIVO"]["ruta_raiz"])

    @property
    def reintentos_xlsm(self) -> int:
        self._check()
        return self.config["OPERATIVO"].getint("reintentos_xlsm", 3)

    @property
    def espera_reintento_seg(self) -> int:
        self._check()
        return self.config["OPERATIVO"].getint("espera_reintento_seg", 10)

    @property
    def tolerancia_monto(self) -> float:
        self._check()
        return self.config["OPERATIVO"].getfloat("tolerancia_monto", 0.01)

    @property
    def ruta_log(self) -> Path:
        return Path(__file__).parent / "logs" / "proceso.log"


# ---------------------------------------------------------------------------
# Plantilla generada automáticamente cuando el .ini no existe.
# Debe coincidir con el contenido documentado de config_swift.ini.
# ---------------------------------------------------------------------------
PLANTILLA_INI = """\
[CORREO]
direccion = finanzas@empresa.com
usuario = finanzas@empresa.com
password = CAMBIAR_EN_PRODUCCION
servidor = outlook.office365.com

[EMPRESA_COMODIN]
nombre = Comodin S.A.S
nit = 000000000
identificadores = comodin
carpeta_empresa = COMODIN

[EMPRESA_JOHN_URIBE]
nombre = John Uribe e Hijos S.A.
nit = 000000000
identificadores = john uribe, uribe e hijos
carpeta_empresa = JOHN URIBE E HIJOS

[SUBCARPETAS]
swift = SWIFT
declaracion = Declaraciones
liquidacion = Liquidaciones
revision = _Revision

[ARCHIVOS_CONTROL]
xlsm_control = \\\\servidor\\financiera\\Control\\control_facturas.xlsm
base_proyecciones = O:\\Finanzas\\Info Bancos\\Pagos Internacionales\\PROYECCION PAGOS SEMANAL Y MENSUAL

[CLASIFICACION]
declaracion = declaracion, declaración
liquidacion = liq
swift = swift

[RESPONSABLES]
proveedor a = responsable1@empresa.com
proveedor b = responsable2@empresa.com
proveedor c = responsable3@empresa.com

[NOTIFICACIONES]
area = area.financiera@empresa.com

[OPERATIVO]
ruta_raiz = O:\\Comercio Exterior\\Importaciones\\CONTROL DE PAGOS
carpeta_temp = C:\\temp\\swift_proceso
reintentos_xlsm = 3
espera_reintento_seg = 10
tolerancia_monto = 0.01
"""


# Instancia global — se carga una vez en main.py
config = ConfigSwift()