/*
  Lector de marcas del equipo Dahua para ESP8266.

  Cada ciclo:
    1. Se conecta al WiFi del equipo (abierto, sin internet), toma la hora del
       equipo y lee las marcas nuevas. Usar el reloj del equipo hace que las
       consultas coincidan con la hora con la que el equipo registra cada marca.
    2. Se conecta al WiFi de la oficina y envía las marcas al endpoint de la
       plataforma con un POST. Aunque no haya marcas nuevas envía la lista vacía,
       para que la plataforma sepa que el lector sigue funcionando.
  Si el envío falla, se reintenta dos veces más con 1 minuto de separación; si
  sigue fallando, las marcas quedan en cola (en memoria) para el ciclo siguiente.

  Horario: un ciclo al arrancar y luego a las :00 y :30, de 7:00 a 21:00 hora de
  Costa Rica. Al arrancar lee desde las 00:00 de ayer, por si quedaron marcas sin
  enviar antes de un reinicio (la cola se pierde al apagarse). Después cada
  lectura pide lo nuevo desde la anterior, así que la de las 7:00 trae también lo
  marcado de noche. Repite además los últimos 10 minutos por si el reloj del
  equipo se ajusta; las marcas ya leídas se reconocen por su RecNo. Si hay más
  marcas de las que caben en la cola o en una consulta, la lectura siguiente
  continúa desde la última procesada.

  POST al endpoint, con las cabeceras Content-Type: application/json y
  x-lector-secret: <ENDPOINT_SECRET>:

    {
      "pendientes": 0,
      "marcas": [
        {"rec_no": 2380, "usuario_id": "5", "nombre": "gabriel coto",
         "estado": "Ingreso", "metodo": "Cara", "exitoso": true,
         "hora": "2026-12-10T14:46:59Z"}
      ]
    }

  - hora: en UTC.
  - estado: Ingreso, Escape, Intrusión, Salida o "-" (marca sin estado).
  - exitoso: false si el equipo no reconoció a la persona.
  - pendientes: marcas que quedan en cola para el envío siguiente.
  - rec_no: número de registro del equipo; no se repite. Una marca se puede
    enviar más de una vez, así que el endpoint debe ignorar las que ya tenga.
  Cualquier respuesta 2xx se toma como recibida.

  LED azul de la placa (GPIO2, sin nada extra que conectar):
    - Encendido fijo: funcionando; el último ciclo leyó el equipo y envió todo.
    - Parpadeando cada segundo: está arrancando o el último ciclo falló; se
      reintenta solo. Durante un ciclo (unos segundos) puede quedarse quieto.
    - Apagado: sin corriente.

  Monitor Serie a 115200 baudios. Las claves van en secretos.h, que no se sube
  al repositorio.
*/

#include <ESP8266WiFi.h>
#include <ESP8266HTTPClient.h>
#include <WiFiClientSecureBearSSL.h>
#include <MD5Builder.h>
#include <sys/time.h>
#include <time.h>

#include "secretos.h"
#include "raices.h"

// --- Configuración -----------------------------------------------------------

const char* EQUIPO_IP = "192.168.3.1";
const int MAX_REGISTROS = 100;        // registros que se piden al equipo por consulta
const int MAX_PENDIENTES = 60;        // marcas que caben en la cola de envío
const int MARCAS_POR_ENVIO = 10;
const int REINTENTOS = 2;             // reintentos de envío dentro del mismo ciclo
const uint32_t ESPERA_REINTENTO = 60 * 1000;  // milisegundos entre reintentos

// LED azul de NodeMCU y Wemos D1 mini; se enciende con LOW.
const int LED = 2;

const uint32_t PERIODO = 30 * 60;     // segundos entre ciclos
const uint32_t TRASLAPE = 10 * 60;    // cada lectura repite los últimos 10 minutos
const int PRIMER_CICLO = 7 * 60;      // 7:00, en minutos desde la medianoche
const int ULTIMO_CICLO = 21 * 60;     // 21:00

// --- Estado ------------------------------------------------------------------

struct Marca {
  int32_t recNo = -1;
  uint32_t hora = 0;      // CreateTime del equipo (segundos desde 1970, UTC)
  char usuario[12] = "";
  char nombre[40] = "";
  int8_t estado = -1;     // AttendanceState
  int16_t metodo = -1;    // Method
  int8_t resultado = -1;  // Status: 1 exitoso, 0 fallido
};

// Resultado de leer una respuesta del equipo.
struct Lectura {
  int recibidas = 0;
  int nuevas = 0;
  bool colaLlena = false;
  bool completa = false;
  time_t ultimaProcesada = 0;  // hora de la última marca que ya no hace falta volver a leer
};

Marca pendientes[MAX_PENDIENTES];
int cantidadPendientes = 0;

time_t ultimaConsulta = 0;  // hasta dónde se leyó el equipo (0 = todavía no)
int32_t ultimoRecNo = -1;   // RecNo más alto puesto en la cola
long ultimoTurno = -1;      // bloque de 30 minutos del último ciclo
bool cicloConError = true;  // el LED parpadea hasta que un ciclo salga bien

enum Red { SIN_RED, RED_EQUIPO, RED_OFICINA };
Red redActual = SIN_RED;

// --- Hora --------------------------------------------------------------------

String formatoFecha(time_t t) {
  struct tm local;
  localtime_r(&t, &local);
  char texto[20];
  strftime(texto, sizeof(texto), "%d-%m-%Y %H:%M:%S", &local);
  return String(texto);
}

String horaISO(time_t t) {
  struct tm utc;
  gmtime_r(&t, &utc);
  char texto[21];
  strftime(texto, sizeof(texto), "%Y-%m-%dT%H:%M:%SZ", &utc);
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
  return minutos >= PRIMER_CICLO && minutos <= ULTIMO_CICLO;
}

time_t proximoCiclo() {
  time_t t = (ultimoTurno + 1) * PERIODO;  // siguiente :00 o :30
  while (!enHorario(t)) t += PERIODO;      // salta la noche
  return t;
}

// --- WiFi ----------------------------------------------------------------------

bool conectarA(Red red) {
  if (redActual == red && WiFi.status() == WL_CONNECTED) return true;

  const char* ssid = red == RED_EQUIPO ? EQUIPO_WIFI_SSID : OFICINA_WIFI_SSID;
  const char* clave = red == RED_EQUIPO ? EQUIPO_WIFI_CLAVE : OFICINA_WIFI_CLAVE;

  redActual = SIN_RED;
  WiFi.disconnect();
  delay(100);
  WiFi.begin(ssid, clave);

  Serial.printf("Conectando a %s", ssid);
  unsigned long inicio = millis();
  while (WiFi.status() != WL_CONNECTED) {
    if (millis() - inicio > 20000) {
      Serial.println(" no se pudo");
      return false;
    }
    Serial.print(".");
    delay(500);
  }
  Serial.printf(" conectado, IP %s\n", WiFi.localIP().toString().c_str());
  redActual = red;
  return true;
}

// --- Autenticación Digest con el equipo ----------------------------------------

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

// --- Marcas ------------------------------------------------------------------------

String textoEstado(int codigo) {
  switch (codigo) {
    case 0: return "-";
    case 1: return "Ingreso";
    case 2: return "Escape";
    case 3: return "Intrusión";
    case 4: return "Salida";
    default: return String(codigo);
  }
}

String textoMetodo(int codigo) {
  return codigo == 15 ? String("Cara") : String(codigo);
}

// Copia un texto sin pasarse del espacio y sin partir una letra con tilde a la mitad.
void copiarTexto(char* destino, size_t espacio, const String& origen) {
  size_t largo = origen.length();
  if (largo >= espacio) {
    largo = espacio - 1;
    while (largo > 0 && (origen[largo] & 0xC0) == 0x80) largo--;
  }
  memcpy(destino, origen.c_str(), largo);
  destino[largo] = '\0';
}

void imprimir(const Marca& m) {
  Serial.printf("  %s | ID %s | %s | %s | %s | %s | RecNo %ld\n",
                formatoFecha(m.hora).c_str(), m.usuario, m.nombre,
                textoEstado(m.estado).c_str(), textoMetodo(m.metodo).c_str(),
                m.resultado == 1 ? "Exitoso" : "Fallido", (long)m.recNo);
}

bool estaEnCola(int32_t recNo) {
  for (int i = 0; i < cantidadPendientes; i++) {
    if (pendientes[i].recNo == recNo) return true;
  }
  return false;
}

void quitarDeLaCola(int cantidad) {
  memmove(pendientes, pendientes + cantidad, (cantidadPendientes - cantidad) * sizeof(Marca));
  cantidadPendientes -= cantidad;
}

void terminarMarca(const Marca& m, Lectura& lectura) {
  lectura.recibidas++;
  if (lectura.colaLlena) return;           // lo que sigue se lee después de enviar
  if (m.recNo < 0 || m.hora == 0) return;  // registro sin RecNo u hora: no se usa

  // Las lecturas se traslapan: lo ya leído tiene un RecNo conocido.
  bool yaLeida = m.recNo <= ultimoRecNo && (time_t)m.hora <= ultimaConsulta;
  if (!yaLeida && !estaEnCola(m.recNo)) {
    if (cantidadPendientes >= MAX_PENDIENTES) {
      lectura.colaLlena = true;
      return;
    }
    pendientes[cantidadPendientes++] = m;
    if (m.recNo > ultimoRecNo) ultimoRecNo = m.recNo;
    imprimir(m);
    lectura.nuevas++;
  }
  lectura.ultimaProcesada = m.hora;
}

// Lee la respuesta línea por línea (records[0].Campo=valor) sin guardarla entera.
Lectura leerRespuesta(HTTPClient& http) {
  WiFiClient& datos = http.getStream();
  int restantes = http.getSize();  // -1 si el equipo no indica el tamaño
  bool tamanoConocido = restantes >= 0;
  unsigned long limite = millis() + 30000;

  Lectura lectura;
  Marca marca;
  int indice = -1;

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

    int i = linea.substring(8, cierre).toInt();
    String campo = linea.substring(cierre + 2, igual);
    String valor = linea.substring(igual + 1);

    if (i != indice) {
      if (indice >= 0) terminarMarca(marca, lectura);
      marca = Marca();
      indice = i;
    }

    if (campo == "RecNo") marca.recNo = valor.toInt();
    else if (campo == "CreateTime") marca.hora = valor.toInt();
    else if (campo == "UserID") copiarTexto(marca.usuario, sizeof(marca.usuario), valor);
    else if (campo == "CardName") copiarTexto(marca.nombre, sizeof(marca.nombre), valor);
    else if (campo == "AttendanceState") marca.estado = valor.toInt();
    else if (campo == "Method") marca.metodo = valor.toInt();
    else if (campo == "Status") marca.resultado = valor.toInt();
  }

  lectura.completa = !tamanoConocido || restantes <= 0;
  // La última marca solo se usa si la respuesta llegó entera: si se cortó, puede
  // estar a medias, y la plataforma no corrige una marca que ya tiene.
  if (indice >= 0 && lectura.completa) terminarMarca(marca, lectura);
  return lectura;
}

// Lee del equipo las marcas nuevas y las pone en la cola. Devuelve true si la
// lectura salió bien; faltaLeer queda en true si quedaron marcas por leer (la
// cola se llenó o se llegó al límite por consulta).
bool leerEquipo(bool& faltaLeer) {
  faltaLeer = false;
  if (!conectarA(RED_EQUIPO) || !sincronizarHora()) return false;

  time_t hasta = time(nullptr);
  // Al arrancar se lee desde ayer, por si quedó algo sin enviar antes de un reinicio.
  time_t desde = ultimaConsulta == 0 ? inicioDelDia(hasta - 24 * 3600) : ultimaConsulta - TRASLAPE;

  String ruta = String("/cgi-bin/recordFinder.cgi?action=find&name=AccessControlCardRec") +
                "&StartTime=" + String((uint32_t)desde) +
                "&EndTime=" + String((uint32_t)hasta) +
                "&count=" + String(MAX_REGISTROS);

  Serial.printf("[%s] Leyendo marcas desde %s\n", formatoFecha(hasta).c_str(), formatoFecha(desde).c_str());

  WiFiClient cliente;
  HTTPClient http;  // después de WiFiClient: se destruyen en orden inverso
  if (!pedirAlEquipo(http, cliente, ruta)) return false;
  Lectura lectura = leerRespuesta(http);
  http.end();

  // Lo ya procesado no hace falta volver a leerlo, aunque la lectura no haya terminado.
  if (lectura.ultimaProcesada > ultimaConsulta) ultimaConsulta = lectura.ultimaProcesada;

  if (!lectura.completa) {
    Serial.println("La respuesta llegó incompleta; el resto se leerá en el ciclo siguiente.");
    return false;
  }

  Serial.printf("Marcas nuevas: %d (en cola: %d)\n", lectura.nuevas, cantidadPendientes);
  if (lectura.colaLlena) {
    Serial.println("La cola se llenó; el resto se leerá después de enviar.");
    faltaLeer = true;
  } else if (lectura.recibidas >= MAX_REGISTROS) {
    Serial.println("Hay más marcas que el límite por consulta; el resto se leerá enseguida.");
    faltaLeer = true;
  } else {
    ultimaConsulta = hasta;
  }
  return true;
}

// --- Envío al endpoint ---------------------------------------------------------

String textoJson(const char* texto) {
  String r;
  for (const char* p = texto; *p; p++) {
    if (*p == '"' || *p == '\\') r += '\\';
    if ((uint8_t)*p < 0x20) r += ' ';
    else r += *p;
  }
  return r;
}

String marcaJson(const Marca& m) {
  return String("{\"rec_no\":") + String((long)m.recNo) +
         ",\"usuario_id\":\"" + textoJson(m.usuario) +
         "\",\"nombre\":\"" + textoJson(m.nombre) +
         "\",\"estado\":\"" + textoEstado(m.estado) +
         "\",\"metodo\":\"" + textoMetodo(m.metodo) +
         "\",\"exitoso\":" + (m.resultado == 1 ? "true" : "false") +
         ",\"hora\":\"" + horaISO(m.hora) + "\"}";
}

// Envía las primeras `cantidad` marcas de la cola. Devuelve true si el endpoint respondió 2xx.
bool enviarLote(HTTPClient& http, WiFiClient& cliente, int cantidad) {
  String cuerpo = "{\"pendientes\":" + String(cantidadPendientes - cantidad) + ",\"marcas\":[";
  for (int i = 0; i < cantidad; i++) {
    if (i > 0) cuerpo += ',';
    cuerpo += marcaJson(pendientes[i]);
  }
  cuerpo += "]}";

  http.begin(cliente, ENDPOINT_URL);
  http.setTimeout(20000);
  http.addHeader("Content-Type", "application/json");
  http.addHeader("x-lector-secret", ENDPOINT_SECRET);
  int codigo = http.POST(cuerpo);

  bool recibido = codigo >= 200 && codigo < 300;
  if (!recibido) {
    Serial.printf("El endpoint respondió %d %s\n", codigo, http.errorToString(codigo).c_str());
    if (codigo > 0) Serial.println(http.getString().substring(0, 300));
  }
  http.end();
  return recibido;
}

// Se conecta al WiFi de la oficina y envía toda la cola, por lotes. Si no hay
// marcas envía la lista vacía, como aviso de que el lector sigue funcionando.
bool hayEndpoint() {
  return strlen(ENDPOINT_URL) > 0 && strstr(ENDPOINT_URL, "TU-PROYECTO") == nullptr;
}

bool enviarCola() {
  if (!hayEndpoint()) {
    Serial.println("Falta poner ENDPOINT_URL en secretos.h; las marcas quedan en cola.");
    return false;
  }
  if (!conectarA(RED_OFICINA)) return false;

  Serial.printf("Enviando %d marcas (memoria libre: %u bytes)\n", cantidadPendientes, ESP.getFreeHeap());

  bool https = strncmp(ENDPOINT_URL, "https://", 8) == 0;
  BearSSL::X509List raices(RAICES_PEM);
  BearSSL::WiFiClientSecure seguro;
  seguro.setTrustAnchors(&raices);
  seguro.setX509Time(time(nullptr));  // el reloj viene del equipo; basta para validar certificados
  WiFiClient simple;
  WiFiClient& cliente = https ? static_cast<WiFiClient&>(seguro) : simple;
  HTTPClient http;  // después de los clientes: se destruye primero
  http.setReuse(true);

  do {
    int cantidad = cantidadPendientes < MARCAS_POR_ENVIO ? cantidadPendientes : MARCAS_POR_ENVIO;
    if (!enviarLote(http, cliente, cantidad)) {
      char error[100];
      if (https && seguro.getLastSSLError(error, sizeof(error)) != 0) Serial.printf("Error HTTPS: %s\n", error);
      Serial.printf("Quedan %d marcas en cola.\n", cantidadPendientes);
      return false;
    }
    quitarDeLaCola(cantidad);
  } while (cantidadPendientes > 0);

  Serial.println("Envío completo.");
  return true;
}

// --- LED -----------------------------------------------------------------------

// Fijo si el último ciclo salió bien; si no, cambia en cada llamada (una por segundo).
void actualizarLed() {
  static bool encendido = false;
  encendido = cicloConError ? !encendido : true;
  digitalWrite(LED, encendido ? LOW : HIGH);
}

// Como delay(), pero mantiene el parpadeo del LED.
void esperar(uint32_t ms) {
  while (ms > 0) {
    uint32_t paso = ms < 1000 ? ms : 1000;
    actualizarLed();
    delay(paso);
    ms -= paso;
  }
}

// --- Ciclo ---------------------------------------------------------------------

// Envía la cola; si falla, lo intenta REINTENTOS veces más, con 1 minuto de separación.
bool enviarConReintentos() {
  for (int intento = 0;; intento++) {
    if (enviarCola()) return true;
    cicloConError = true;  // el LED parpadea mientras espera el reintento
    if (intento == REINTENTOS || !hayEndpoint()) break;
    Serial.printf("Reintento %d de %d en 1 minuto.\n", intento + 1, REINTENTOS);
    esperar(ESPERA_REINTENTO);
  }
  Serial.println("Se volverá a intentar en el ciclo siguiente.");
  return false;
}

void ciclo() {
  // Si quedaron marcas por leer, se envía y se vuelve a leer lo que faltó (hasta 3 vueltas).
  bool leido = false;
  bool enviado = false;
  for (int vuelta = 0; vuelta < 3; vuelta++) {
    bool faltaLeer;
    leido = leerEquipo(faltaLeer);
    enviado = enviarConReintentos();
    if (!faltaLeer || !enviado) break;
  }
  cicloConError = !(leido && enviado);
  actualizarLed();
}

void setup() {
  Serial.begin(115200);
  delay(200);
  Serial.println("\n\nLector Dahua - Lupita");

  pinMode(LED, OUTPUT);
  actualizarLed();  // parpadea hasta que el primer ciclo salga bien

  setenv("TZ", "CST6", 1);  // Costa Rica: UTC-6, sin horario de verano
  tzset();

  WiFi.persistent(false);
  WiFi.mode(WIFI_STA);
  WiFi.setAutoReconnect(true);

  // Sin la hora del equipo no se puede programar nada: se insiste hasta tenerla.
  while (!(conectarA(RED_EQUIPO) && sincronizarHora())) {
    Serial.println("No se pudo tomar la hora del equipo; se reintentará en 10 segundos.");
    esperar(10000);
  }
  Serial.printf("Hora del equipo: %s\n\n", formatoFecha(time(nullptr)).c_str());

  ciclo();  // primera lectura: las marcas de ayer y de hoy

  ultimoTurno = time(nullptr) / PERIODO;
  Serial.printf("Próximo ciclo: %s\n", formatoFecha(proximoCiclo()).c_str());
}

void loop() {
  time_t ahora = time(nullptr);
  long turno = ahora / PERIODO;  // Costa Rica está a -6 h, así que coincide con :00 y :30

  // ">" y no "!=": al corregir el reloj con el del equipo puede retroceder unos segundos.
  if (turno > ultimoTurno) {
    ultimoTurno = turno;
    if (enHorario(ahora)) {
      Serial.println();
      ciclo();
      Serial.printf("Próximo ciclo: %s\n", formatoFecha(proximoCiclo()).c_str());
    }
  }

  esperar(1000);
}
