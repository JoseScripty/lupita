/*
  Lector de marcas del equipo Dahua para ESP8266.

  - Se conecta a la red WiFi del propio equipo, que es abierta y no tiene
    internet. Por eso la hora se toma del equipo: así además las consultas usan
    el mismo reloj con el que el equipo registra las marcas.
  - Al arrancar lee las marcas de hoy (desde las 00:00) y las muestra en el
    Monitor Serie, como prueba.
  - Después consulta cada 30 minutos, a las :00 y a las :30, de 7:00 a 21:00
    hora de Costa Rica. Cada consulta pide lo nuevo desde la anterior, así que la
    de las 7:00 trae también lo marcado durante la noche. Repite además los
    últimos 10 minutos por si el reloj del equipo se ajusta; las marcas ya
    mostradas se reconocen por su RecNo y no se repiten.

  Monitor Serie a 115200 baudios.

  Las claves van en secretos.h (no se sube al repositorio), con este contenido:

    #define WIFI_SSID      "nombre-de-la-red"
    #define WIFI_CLAVE     ""        // vacía si la red es abierta
    #define EQUIPO_USUARIO "admin"
    #define EQUIPO_CLAVE   "..."
*/

#include <ESP8266WiFi.h>
#include <ESP8266HTTPClient.h>
#include <MD5Builder.h>
#include <sys/time.h>
#include <time.h>

#include "secretos.h"

// --- Configuración -----------------------------------------------------------

const char* EQUIPO_IP = "192.168.3.1";
const int MAX_REGISTROS = 100;        // registros que se piden en cada consulta

const uint32_t PERIODO = 30 * 60;     // segundos entre consultas
const uint32_t TRASLAPE = 10 * 60;    // cada consulta repite los últimos 10 minutos
const int PRIMERA_CONSULTA = 7 * 60;  // 7:00, en minutos desde la medianoche
const int ULTIMA_CONSULTA = 21 * 60;  // 21:00

// --- Estado ------------------------------------------------------------------

time_t ultimaConsulta = 0;  // fin del rango de la última consulta exitosa
long ultimoRecNo = -1;      // RecNo más alto ya mostrado
long ultimoTurno = -1;      // bloque de 30 minutos revisado por última vez

struct Registro {
  int indice = -1;
  long recNo = -1;
  time_t creado = 0;
  String usuario, nombre, estado, metodo, resultado;
};

struct Resultado {
  int recibidos = 0;
  int nuevos = 0;
  long mayorRecNo = -1;
  bool completa = false;
};

// --- Hora --------------------------------------------------------------------

String formatoFecha(time_t t) {
  struct tm local;
  localtime_r(&t, &local);
  char texto[20];
  strftime(texto, sizeof(texto), "%d-%m-%Y %H:%M:%S", &local);
  return String(texto);
}

time_t inicioDelDia(time_t t) {
  struct tm local;
  localtime_r(&t, &local);
  local.tm_hour = 0;
  local.tm_min = 0;
  local.tm_sec = 0;
  return mktime(&local);
}

bool enHorario(time_t t) {
  struct tm local;
  localtime_r(&t, &local);
  int minutos = local.tm_hour * 60 + local.tm_min;
  return minutos >= PRIMERA_CONSULTA && minutos <= ULTIMA_CONSULTA;
}

time_t proximaConsulta(time_t ahora) {
  time_t t = (ahora / PERIODO + 1) * PERIODO;  // siguiente :00 o :30
  while (!enHorario(t)) t += PERIODO;           // salta la noche
  return t;
}

// --- Autenticación Digest ----------------------------------------------------

String md5(const String& texto) {
  MD5Builder md5;
  md5.begin();
  md5.add(texto);
  md5.calculate();
  return md5.toString();
}

// Saca nombre="valor" (o nombre=valor) de la cabecera WWW-Authenticate.
String leerParametro(const String& desafio, const String& nombre) {
  String buscado = nombre + "=";
  int i = desafio.indexOf(buscado);
  while (i > 0 && isAlphaNumeric(desafio[i - 1])) i = desafio.indexOf(buscado, i + 1);
  if (i < 0) return "";

  i += buscado.length();
  if (desafio[i] == '"') return desafio.substring(i + 1, desafio.indexOf('"', i + 1));

  int fin = desafio.indexOf(',', i);
  String valor = desafio.substring(i, fin < 0 ? desafio.length() : fin);
  valor.trim();
  return valor;
}

// Mismo formato que usa requests (HTTPDigestAuth) en interfaz.py, que ya funciona con el equipo.
String armarDigest(const String& desafio, const String& metodo, const String& ruta) {
  String realm = leerParametro(desafio, "realm");
  String nonce = leerParametro(desafio, "nonce");
  String opaque = leerParametro(desafio, "opaque");
  String qop = leerParametro(desafio, "qop");

  String ha1 = md5(String(EQUIPO_USUARIO) + ":" + realm + ":" + EQUIPO_CLAVE);
  String ha2 = md5(metodo + ":" + ruta);

  String cabecera = "Digest username=\"" + String(EQUIPO_USUARIO) + "\", realm=\"" + realm +
                    "\", nonce=\"" + nonce + "\", uri=\"" + ruta + "\"";

  bool conQop = qop.indexOf("auth") >= 0;
  String cnonce = String(ESP.random(), HEX);
  String nc = "00000001";
  String respuesta = conQop ? md5(ha1 + ":" + nonce + ":" + nc + ":" + cnonce + ":auth:" + ha2)
                            : md5(ha1 + ":" + nonce + ":" + ha2);

  cabecera += ", response=\"" + respuesta + "\"";
  if (opaque.length() > 0) cabecera += ", opaque=\"" + opaque + "\"";
  cabecera += ", algorithm=\"MD5\"";
  if (conQop) cabecera += ", qop=\"auth\", nc=" + nc + ", cnonce=\"" + cnonce + "\"";
  return cabecera;
}

// GET al equipo con autenticación Digest. Si devuelve true, la respuesta (200)
// queda lista para leer en http y quien llama hace http.end().
bool pedirAlEquipo(HTTPClient& http, WiFiClient& cliente, const String& ruta) {
  String url = String("http://") + EQUIPO_IP + ruta;
  const char* cabeceras[] = {"WWW-Authenticate"};

  // 1) Sin credenciales: el equipo responde 401 con el desafío Digest.
  //    HTTP/1.0 evita la respuesta "chunked", así se puede leer línea por línea.
  http.begin(cliente, url);
  http.useHTTP10(true);
  http.setTimeout(15000);
  http.collectHeaders(cabeceras, 1);
  int codigo = http.GET();
  if (codigo != HTTP_CODE_UNAUTHORIZED) {
    Serial.printf("No se pudo hablar con el equipo: %d %s\n", codigo, http.errorToString(codigo).c_str());
    http.end();
    return false;
  }
  String desafio = http.header("WWW-Authenticate");
  http.end();

  // 2) Con la respuesta al desafío.
  http.begin(cliente, url);
  http.useHTTP10(true);
  http.setTimeout(15000);
  http.addHeader("Authorization", armarDigest(desafio, "GET", ruta));
  codigo = http.GET();
  if (codigo != HTTP_CODE_OK) {
    Serial.printf("El equipo respondió %d %s\n", codigo, http.errorToString(codigo).c_str());
    if (codigo == HTTP_CODE_UNAUTHORIZED) Serial.println("Revisa EQUIPO_USUARIO y EQUIPO_CLAVE en secretos.h");
    http.end();
    return false;
  }
  return true;
}

// Pone el reloj del ESP con la hora del equipo (la red del equipo no tiene internet).
bool sincronizarHora() {
  WiFiClient cliente;
  HTTPClient http;
  if (!pedirAlEquipo(http, cliente, "/cgi-bin/global.cgi?action=getCurrentTime")) return false;
  String respuesta = http.getString();  // result=2026-12-10 11:27:49
  http.end();

  struct tm local = {};
  int i = respuesta.indexOf("result=");
  if (i < 0 || sscanf(respuesta.c_str() + i + 7, "%d-%d-%d %d:%d:%d",
                      &local.tm_year, &local.tm_mon, &local.tm_mday,
                      &local.tm_hour, &local.tm_min, &local.tm_sec) != 6) {
    Serial.printf("Respuesta inesperada al pedir la hora: %s\n", respuesta.c_str());
    return false;
  }
  local.tm_year -= 1900;
  local.tm_mon -= 1;

  struct timeval hora = {};
  hora.tv_sec = mktime(&local);
  settimeofday(&hora, nullptr);
  return true;
}

// --- Registros -----------------------------------------------------------------

String textoEstado(const String& codigo) {
  if (codigo == "0") return "-";
  if (codigo == "1") return "Ingreso";
  if (codigo == "2") return "Escape";
  if (codigo == "3") return "Intrusión";
  if (codigo == "4") return "Salida";
  return codigo;
}

void imprimir(const Registro& r) {
  String metodo = r.metodo == "15" ? String("Cara") : r.metodo;
  String resultado = r.resultado == "1" ? String("Exitoso")
                   : r.resultado == "0" ? String("Fallido")
                   : r.resultado;
  Serial.printf("  %s | ID %s | %s | %s | %s | %s | RecNo %ld\n",
                formatoFecha(r.creado).c_str(), r.usuario.c_str(), r.nombre.c_str(),
                textoEstado(r.estado).c_str(), metodo.c_str(), resultado.c_str(), r.recNo);
}

void terminarRegistro(const Registro& r, Resultado& res) {
  res.recibidos++;
  if (r.recNo > res.mayorRecNo) res.mayorRecNo = r.recNo;
  // Las consultas se traslapan: lo que ya se mostró tiene un RecNo conocido.
  if (r.recNo <= ultimoRecNo && r.creado <= ultimaConsulta) return;
  imprimir(r);
  res.nuevos++;
}

// Lee la respuesta línea por línea (records[0].Campo=valor) sin guardarla entera.
Resultado leerRegistros(HTTPClient& http) {
  WiFiClient& datos = http.getStream();
  int restantes = http.getSize();  // -1 si el equipo no indica el tamaño
  bool tamanoConocido = restantes >= 0;
  unsigned long limite = millis() + 30000;

  Registro registro;
  Resultado res;

  while ((datos.connected() || datos.available()) &&
         (!tamanoConocido || restantes > 0) && millis() < limite) {
    if (!datos.available()) {
      delay(5);
      continue;
    }

    String linea = datos.readStringUntil('\n');
    restantes -= linea.length() + 1;
    linea.trim();
    if (!linea.startsWith("records[")) continue;

    int cierre = linea.indexOf(']');
    int igual = linea.indexOf('=');
    if (cierre < 0 || igual < cierre + 2) continue;

    int indice = linea.substring(8, cierre).toInt();
    String campo = linea.substring(cierre + 2, igual);
    String valor = linea.substring(igual + 1);

    if (indice != registro.indice) {
      if (registro.indice >= 0) terminarRegistro(registro, res);
      registro = Registro();
      registro.indice = indice;
    }

    if (campo == "RecNo") registro.recNo = valor.toInt();
    else if (campo == "CreateTime") registro.creado = valor.toInt();
    else if (campo == "UserID") registro.usuario = valor;
    else if (campo == "CardName") registro.nombre = valor;
    else if (campo == "AttendanceState") registro.estado = valor;
    else if (campo == "Method") registro.metodo = valor;
    else if (campo == "Status") registro.resultado = valor;
  }

  if (registro.indice >= 0) terminarRegistro(registro, res);
  res.completa = !tamanoConocido || restantes <= 0;
  return res;
}

bool consultarEquipo(time_t desde, time_t hasta) {
  String ruta = String("/cgi-bin/recordFinder.cgi?action=find&name=AccessControlCardRec") +
                "&StartTime=" + String((uint32_t)desde) +
                "&EndTime=" + String((uint32_t)hasta) +
                "&count=" + String(MAX_REGISTROS);

  Serial.printf("\n[%s] Consultando marcas desde %s\n",
                formatoFecha(hasta).c_str(), formatoFecha(desde).c_str());

  WiFiClient cliente;
  HTTPClient http;  // después de WiFiClient: se destruyen en orden inverso
  if (!pedirAlEquipo(http, cliente, ruta)) return false;
  Resultado res = leerRegistros(http);
  http.end();

  if (!res.completa) {
    Serial.println("La respuesta llegó incompleta; se repetirá en la próxima consulta.");
    return false;
  }

  Serial.printf("Marcas nuevas: %d\n", res.nuevos);
  if (res.recibidos >= MAX_REGISTROS) Serial.println("Aviso: se llegó al límite de registros, podrían faltar marcas.");

  ultimaConsulta = hasta;
  if (res.mayorRecNo > ultimoRecNo) ultimoRecNo = res.mayorRecNo;
  return true;
}

// --- Arranque ------------------------------------------------------------------

void conectarWifi() {
  WiFi.persistent(false);
  WiFi.mode(WIFI_STA);
  WiFi.setAutoReconnect(true);
  WiFi.begin(WIFI_SSID, WIFI_CLAVE);

  Serial.printf("Conectando a %s", WIFI_SSID);
  unsigned long inicio = millis();
  while (WiFi.status() != WL_CONNECTED) {
    if (millis() - inicio > 30000) {
      Serial.println("\nNo se pudo conectar al WiFi. Reiniciando...");
      ESP.restart();
    }
    Serial.print(".");
    delay(500);
  }
  Serial.printf(" conectado, IP %s\n", WiFi.localIP().toString().c_str());
}

void setup() {
  Serial.begin(115200);
  delay(200);
  Serial.println("\n\nLector Dahua - Lupita");

  setenv("TZ", "CST6", 1);  // Costa Rica: UTC-6, sin horario de verano
  tzset();

  conectarWifi();

  Serial.println("Tomando la hora del equipo...");
  while (!sincronizarHora()) {
    Serial.println("Se reintentará en 10 segundos.");
    delay(10000);
  }
  time_t ahora = time(nullptr);
  Serial.printf("Hora del equipo: %s\n", formatoFecha(ahora).c_str());

  // Lectura de prueba: las marcas de hoy hasta este momento.
  ultimaConsulta = inicioDelDia(ahora);
  consultarEquipo(ultimaConsulta, ahora);

  ultimoTurno = ahora / PERIODO;
  Serial.printf("Próxima consulta: %s\n", formatoFecha(proximaConsulta(ahora)).c_str());
}

void loop() {
  time_t ahora = time(nullptr);
  long turno = ahora / PERIODO;  // Costa Rica está a -6 h, así que coincide con :00 y :30

  // ">" y no "!=": al corregir el reloj con el del equipo puede retroceder unos segundos.
  if (turno > ultimoTurno) {
    ultimoTurno = turno;
    if (enHorario(ahora)) {
      if (WiFi.status() != WL_CONNECTED) {
        Serial.println("\nSin WiFi; lo pendiente se pedirá en la próxima consulta.");
      } else {
        sincronizarHora();
        ahora = time(nullptr);
        consultarEquipo(ultimaConsulta - TRASLAPE, ahora);
      }
      Serial.printf("Próxima consulta: %s\n", formatoFecha(proximaConsulta(ahora)).c_str());
    }
  }

  delay(1000);
}
