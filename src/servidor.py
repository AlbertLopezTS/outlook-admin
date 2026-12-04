"""FinanceFlow - servidor local (solo 127.0.0.1, libreria estandar, sin dependencias).

Sirve la pantalla (web/index.html), guarda la configuracion y lanza los scripts de Outlook (COM).
Lectura por defecto. La unica escritura es mover correos a otra carpeta (POST /api/mover o tras cada
lectura si mover_auto): exige "modo_escritura" activado por el usuario, nunca borra ni envia, y deja
registro en data/auditoria.log.

Uso:  python src/servidor.py [--puerto 8765]
"""
import argparse
import json
import subprocess
import threading
import time
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
DATA = RAIZ / "data"
WEB = RAIZ / "web"
PS = ["powershell.exe", "-NoProfile", "-STA", "-ExecutionPolicy", "Bypass", "-File"]

RUIDO_DEFECTO = (
    "cena de navidad|loter.a|black friday|descuentos?|webinar|newsletter|"
    "(encuesta|cuestionario|question.rio) de clima"
)
CONFIG_DEFECTO = {
    "carpetas": [],  # vacio = solo la bandeja de entrada
    "reglas": [],
    "dias": 90,
    "umbral_antiguo": 14,
    "intervalo_min": 60,  # lectura automatica cada N min; 0 = solo manual
    "modo_escritura": False,  # permite que las reglas 'mover' muevan correos (desactivado por defecto)
    "mover_auto": False,  # mueve solos tras cada lectura (requiere modo_escritura)
    "filtros": {
        "respuestas_automaticas": True,
        "notificaciones_teams": True,
        "listas_distribucion": True,
        "ruido_asunto": RUIDO_DEFECTO,
    },
}
CAMPOS = {"asunto", "remitente", "destinatarios", "cuerpo", "carpeta", "importancia", "adjuntos", "leido"}
OPS = {"contiene", "no_contiene", "igual", "empieza", "termina", "regex"}
NO_DESTINO = {"eliminados", "spam", "borradores", "salida", "enviados", "sistema"}  # nunca como destino
ACCIONES = {"urgencia", "puntos", "tema", "vencimiento_dias", "mover", "ignorar", "detener"}

PUERTO = 8765
estado = {"tarea": None, "estado": "libre", "mensaje": "", "inicio": None, "fin": None}
lock = threading.Lock()


def leer_json(ruta, defecto):
    try:
        return json.loads(ruta.read_text(encoding="utf-8-sig"))
    except (OSError, ValueError):
        return defecto


def texto(v, n):
    return str(v if v is not None else "")[:n]


def entero(v, defecto, minimo, maximo):
    try:
        return max(minimo, min(maximo, int(v)))
    except (TypeError, ValueError):
        return defecto


def intervalo(v):
    n = entero(v, 60, 0, 1440)
    return 0 if n == 0 else max(5, n)


def sanear_config(c):
    """Acepta solo claves conocidas y tipos validos. modo_escritura y mover_auto son False salvo que el usuario los active."""
    if not isinstance(c, dict):
        raise ValueError("configuracion invalida")
    f = c.get("filtros") if isinstance(c.get("filtros"), dict) else {}
    out = {
        "carpetas": [
            {"store_id": texto(x.get("store_id"), 600), "entry_id": texto(x.get("entry_id"), 600), "ruta": texto(x.get("ruta"), 300)}
            for x in c.get("carpetas", []) if isinstance(x, dict) and x.get("entry_id")
        ],
        "dias": entero(c.get("dias"), 90, 1, 365),
        "umbral_antiguo": entero(c.get("umbral_antiguo"), 14, 1, 365),
        "intervalo_min": intervalo(c.get("intervalo_min")),
        "modo_escritura": bool(c.get("modo_escritura", False)),
        "mover_auto": bool(c.get("modo_escritura", False)) and bool(c.get("mover_auto", False)),
        "filtros": {
            "respuestas_automaticas": bool(f.get("respuestas_automaticas", True)),
            "notificaciones_teams": bool(f.get("notificaciones_teams", True)),
            "listas_distribucion": bool(f.get("listas_distribucion", True)),
            "ruido_asunto": texto(f.get("ruido_asunto", RUIDO_DEFECTO), 500),
        },
        "reglas": [],
    }
    for r in c.get("reglas", [])[:200]:
        if not isinstance(r, dict):
            continue
        conds = [
            {"campo": x.get("campo"), "op": x.get("op") if x.get("op") in OPS else "contiene", "valor": texto(x.get("valor"), 500)}
            for x in r.get("condiciones", []) if isinstance(x, dict) and x.get("campo") in CAMPOS
        ]
        accs = [
            {"tipo": x.get("tipo"), "valor": texto(x.get("valor"), 500)}
            for x in r.get("acciones", []) if isinstance(x, dict) and x.get("tipo") in ACCIONES
        ]
        out["reglas"].append({
            "id": texto(r.get("id") or f"r{len(out['reglas'])}", 40),
            "nombre": texto(r.get("nombre") or "Regla", 100),
            "activa": bool(r.get("activa", True)),
            "operador": "cualquiera" if r.get("operador") == "cualquiera" else "todas",
            "condiciones": conds,
            "acciones": accs,
        })
    return out


def plan_movimientos():
    """Propuestas 'mover' de la ultima lectura, resueltas a carpetas reales (nunca eliminados/spam/borradores)."""
    dest = {}
    for b in leer_json(DATA / "carpetas.json", {}).get("buzones", []):
        for c in b.get("carpetas", []):
            if c.get("tipo") not in NO_DESTINO:
                dest[f"{b.get('nombre')} › {c.get('ruta')}"] = (c.get("entry_id"), c.get("store_id"))
    plan = []
    for i in leer_json(DATA / "tareas.json", {}).get("items", []):
        d = dest.get(i.get("mover_a") or "")
        if d and i.get("id"):
            plan.append({"id": i["id"], "asunto": texto(i.get("asunto"), 120), "origen": texto(i.get("carpeta_ruta"), 200),
                         "destino_id": d[0], "destino_store": d[1], "destino": i["mover_a"]})
    return plan[:500]


def preparar_movimientos():
    """Escribe el plan y devuelve cuantos movimientos hay. Solo con modo_escritura activo."""
    if not config_actual()["modo_escritura"]:
        return 0
    plan = plan_movimientos()
    if plan:
        DATA.mkdir(exist_ok=True)
        (DATA / "plan_mover.json").write_text(json.dumps({"movimientos": plan}, ensure_ascii=False), encoding="utf-8")
    return len(plan)


def marcar_movidos():
    """Tras mover: los items pasan de 'propuesta' a 'movido_a' para no reintentarlos con ids ya obsoletos."""
    res = leer_json(DATA / "ultimo_movimiento.json", {})
    ids = res.get("movidos") or []
    ids = set(ids if isinstance(ids, list) else [ids])
    doc = leer_json(DATA / "tareas.json", None)
    if not ids or not doc:
        return
    for i in doc.get("items", []):
        if i.get("id") in ids and i.get("mover_a"):
            i["movido_a"] = i.pop("mover_a")
    (DATA / "tareas.json").write_text(json.dumps(doc, ensure_ascii=False), encoding="utf-8")


def lanzar(nombre, script):
    """Un solo trabajo a la vez. Devuelve False si ya hay uno en marcha."""
    with lock:
        if estado["estado"] == "ejecutando":
            return False
        estado.update(tarea=nombre, estado="ejecutando", mensaje="", inicio=time.time(), fin=None)

    def correr():
        try:
            p = subprocess.run(PS + [str(RAIZ / "src" / script)], capture_output=True, text=True,
                               timeout=900, encoding="utf-8", errors="replace", cwd=str(RAIZ))
            ok = p.returncode == 0
            msg = (p.stdout if ok else (p.stderr or p.stdout)).strip()[-600:]
            if ok and nombre == "extraccion" and config_actual()["mover_auto"] and preparar_movimientos():
                m = subprocess.run(PS + [str(RAIZ / "src" / "mover_outlook.ps1")], capture_output=True, text=True,
                                   timeout=900, encoding="utf-8", errors="replace", cwd=str(RAIZ))
                marcar_movidos()
                msg += " | " + (m.stdout if m.returncode == 0 else (m.stderr or m.stdout)).strip()[-300:]
            if ok and nombre == "mover":
                marcar_movidos()
        except Exception as e:  # noqa: BLE001 - se informa a la pantalla
            ok, msg = False, str(e)
        with lock:
            estado.update(estado="ok" if ok else "error", mensaje=msg, fin=time.time())
            if nombre == "extraccion":
                estado["ultima"] = time.time()  # tambien tras error: no reintentar en bucle

    threading.Thread(target=correr, daemon=True).start()
    return True


def config_actual():
    return sanear_config({**CONFIG_DEFECTO, **leer_json(DATA / "config.json", {})})


def estado_publico():
    m = config_actual()["intervalo_min"]
    u = estado.get("ultima")
    return {**estado, "intervalo_min": m, "proxima": (u + m * 60) if (m and u) else None}


def planificador():
    """Lee el buzon al arrancar y despues cada intervalo_min. Sin LLM: coste de tokens cero."""
    time.sleep(1)
    lanzar("extraccion", "leer_outlook.ps1")
    while True:
        time.sleep(30)
        m = config_actual()["intervalo_min"]
        u = estado.get("ultima")
        if m and u and time.time() - u >= m * 60:
            lanzar("extraccion", "leer_outlook.ps1")  # si hay otra tarea en marcha, reintenta en 30 s


class Handler(BaseHTTPRequestHandler):
    server_version = "FinanceFlow"

    def log_message(self, *a):  # silencioso
        pass

    def _host_ok(self):
        return self.headers.get("Host", "") in (f"127.0.0.1:{PUERTO}", f"localhost:{PUERTO}")

    def _enviar(self, codigo, cuerpo, tipo):
        self.send_response(codigo)
        self.send_header("Content-Type", tipo)
        self.send_header("Content-Length", str(len(cuerpo)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Referrer-Policy", "no-referrer")
        self.send_header("Content-Security-Policy",
                         "default-src 'none'; script-src 'unsafe-inline'; style-src 'unsafe-inline'; "
                         "connect-src 'self'; base-uri 'none'; form-action 'none'; frame-ancestors 'none'")
        self.end_headers()
        self.wfile.write(cuerpo)

    def _json(self, obj, codigo=200):
        self._enviar(codigo, json.dumps(obj, ensure_ascii=False).encode("utf-8"), "application/json; charset=utf-8")

    def do_GET(self):
        if not self._host_ok():
            return self._json({"error": "host no permitido"}, 403)
        ruta = self.path.split("?")[0]
        if ruta == "/":
            return self._enviar(200, (WEB / "index.html").read_bytes(), "text/html; charset=utf-8")
        if ruta == "/api/estado":
            return self._json(estado_publico())
        if ruta == "/api/config":
            return self._json(config_actual())
        if ruta == "/api/carpetas":
            return self._json(leer_json(DATA / "carpetas.json", {}))
        if ruta == "/api/tareas":
            return self._json(leer_json(DATA / "tareas.json", {}))
        self._json({"error": "no encontrado"}, 404)

    def _mutar(self):
        # Defensa CSRF / DNS rebinding: Host propio + cabecera personalizada (obliga a preflight CORS).
        return self._host_ok() and self.headers.get("X-FinanceFlow") == "1"

    def do_PUT(self):
        if not self._mutar():
            return self._json({"error": "peticion no permitida"}, 403)
        if self.path.split("?")[0] != "/api/config":
            return self._json({"error": "no encontrado"}, 404)
        try:
            largo = int(self.headers.get("Content-Length", "0"))
            if not 0 < largo <= 1_000_000:
                raise ValueError("tamano invalido")
            cfg = sanear_config(json.loads(self.rfile.read(largo).decode("utf-8")))
        except (ValueError, UnicodeDecodeError) as e:
            return self._json({"error": str(e)}, 400)
        DATA.mkdir(exist_ok=True)
        tmp = DATA / "config.json.tmp"
        tmp.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")
        tmp.replace(DATA / "config.json")
        self._json(cfg)

    def do_POST(self):
        if not self._mutar():
            return self._json({"error": "peticion no permitida"}, 403)
        ruta = self.path.split("?")[0]
        if ruta == "/api/mover":
            if not config_actual()["modo_escritura"]:
                return self._json({"error": "modo escritura desactivado (actívalo en Configuración y guarda)"}, 403)
            if not preparar_movimientos():
                return self._json({"error": "no hay movimientos propuestos"}, 409)
            if not lanzar("mover", "mover_outlook.ps1"):
                return self._json({"error": "ya hay una tarea en marcha"}, 409)
            return self._json(estado_publico(), 202)
        script = {"/api/carpetas/leer": ("carpetas", "listar_carpetas.ps1"),
                  "/api/extraer": ("extraccion", "leer_outlook.ps1")}.get(ruta)
        if not script:
            return self._json({"error": "no encontrado"}, 404)
        if not lanzar(*script):
            return self._json({"error": "ya hay una tarea en marcha"}, 409)
        self._json(estado_publico(), 202)


def main():
    global PUERTO
    ap = argparse.ArgumentParser()
    ap.add_argument("--puerto", type=int, default=PUERTO)
    ap.add_argument("--sin-lectura", action="store_true", help="no leer Outlook automaticamente")
    a = ap.parse_args()
    PUERTO = a.puerto
    if not a.sin_lectura:
        threading.Thread(target=planificador, daemon=True).start()
    srv = ThreadingHTTPServer(("127.0.0.1", PUERTO), Handler)
    print(f"FinanceFlow en http://localhost:{PUERTO}  (solo lectura; Ctrl+C para salir)")
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
