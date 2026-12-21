/**
 * SMS-GPS трекер: ESP32-C3 Super Mini + SIM800L (+ NEO-6M позже)
 *
 * Команды по SMS (без учёта регистра):
 *   LOC  / GPS  / ГДЕ  — прислать координаты в ответ
 *   PING / ПИНГ        — проверка связи (ответ "OK")
 *
 * Пины и питание — см. README.md
 */

#include <Arduino.h>
#include <HardwareSerial.h>
#include <TinyGPSPlus.h>

// ===== Пины (ESP32-C3 Super Mini) =====
// UART1 → SIM800L
static constexpr int PIN_SIM_RX = 5;   // ESP RX  ← SIM800L TXD
static constexpr int PIN_SIM_TX = 4;   // ESP TX  → SIM800L RXD (через делитель!)
static constexpr int PIN_SIM_RST = 3;  // опционально → SIM800L RST

// UART2 → GPS NEO-6M (подключишь позже)
static constexpr int PIN_GPS_RX = 7;   // ESP RX  ← GPS TX
static constexpr int PIN_GPS_TX = 6;   // ESP TX  → GPS RX (обычно не нужен)

static constexpr uint32_t SIM_BAUD = 9600;
static constexpr uint32_t GPS_BAUD = 9600;

// Если true — отвечать только на SMS с номера ниже (оставьте пустым = любой номер)
static const char ALLOWED_SENDER[] = "";

HardwareSerial SerialSIM(1);
HardwareSerial SerialGPS(2);
TinyGPSPlus gps;

String simBuffer;
String lastLat = "";
String lastLon = "";
bool gpsEverFixed = false;

// ---------- утилиты ----------
static String trimCopy(const String& s) {
  String t = s;
  t.trim();
  return t;
}

static String toUpperRu(String s) {
  s.toUpperCase();
  // простые кириллические команды уже в UTF-8 — сравниваем как есть после trim
  return s;
}

static bool senderAllowed(const String& phone) {
  if (ALLOWED_SENDER[0] == '\0') return true;
  return phone.indexOf(ALLOWED_SENDER) >= 0;
}

// ---------- SIM800L ----------
static void simFlush() {
  while (SerialSIM.available()) SerialSIM.read();
}

static String simReadUntil(const char* token, uint32_t timeoutMs) {
  String out;
  const uint32_t start = millis();
  while (millis() - start < timeoutMs) {
    while (SerialSIM.available()) {
      char c = (char)SerialSIM.read();
      out += c;
      if (out.indexOf(token) >= 0) return out;
    }
    delay(1);
  }
  return out;
}

static bool simCmd(const String& cmd, const char* expect = "OK", uint32_t timeoutMs = 3000) {
  simFlush();
  Serial.printf("AT>> %s\n", cmd.c_str());
  SerialSIM.print(cmd);
  SerialSIM.print("\r\n");
  String resp = simReadUntil(expect, timeoutMs);
  Serial.printf("AT<< %s\n", resp.c_str());
  return resp.indexOf(expect) >= 0;
}

static void simHardReset() {
  pinMode(PIN_SIM_RST, OUTPUT);
  digitalWrite(PIN_SIM_RST, LOW);
  delay(200);
  digitalWrite(PIN_SIM_RST, HIGH);
  delay(3000);
}

static bool simWaitReady(uint32_t timeoutMs = 30000) {
  const uint32_t start = millis();
  while (millis() - start < timeoutMs) {
    if (simCmd("AT", "OK", 1000)) return true;
    delay(500);
  }
  return false;
}

static bool simInit() {
  Serial.println(F("SIM800L: init..."));
  simHardReset();

  if (!simWaitReady()) {
    Serial.println(F("SIM800L: нет ответа на AT. Проверь питание и TX/RX."));
    return false;
  }

  simCmd("ATE0");                 // эхо выкл
  simCmd("AT+CMEE=2");            // подробные ошибки
  simCmd("AT+CFUN=1", "OK", 10000);

  // Ждём сеть (CREG: 0,1 или 0,5)
  Serial.println(F("SIM800L: ждём регистрацию в сети..."));
  for (int i = 0; i < 40; i++) {
    simFlush();
    SerialSIM.println("AT+CREG?");
    String r = simReadUntil("OK", 2000);
    Serial.print(r);
    if (r.indexOf(",1") >= 0 || r.indexOf(",5") >= 0) {
      Serial.println(F("SIM800L: в сети."));
      break;
    }
    delay(1500);
  }

  simCmd("AT+CMGF=1");            // текстовый режим SMS
  simCmd("AT+CSCS=\"GSM\"");
  // новый SMS сразу в UART: +CMT: ...
  simCmd("AT+CNMI=2,2,0,0,0");
  simCmd("AT+CLIP=1");

  Serial.println(F("SIM800L: готов."));
  return true;
}

static bool simSendSms(const String& phone, const String& text) {
  simFlush();
  Serial.printf("SMS → %s: %s\n", phone.c_str(), text.c_str());
  SerialSIM.print("AT+CMGS=\"");
  SerialSIM.print(phone);
  SerialSIM.print("\"\r");
  String prompt = simReadUntil(">", 5000);
  if (prompt.indexOf('>') < 0) {
    Serial.println(F("SMS: нет приглашения '>'"));
    return false;
  }
  SerialSIM.print(text);
  SerialSIM.write(26);  // Ctrl+Z
  String resp = simReadUntil("OK", 30000);
  Serial.print(resp);
  return resp.indexOf("OK") >= 0;
}

// ---------- GPS ----------
static void gpsPoll() {
  while (SerialGPS.available()) {
    if (gps.encode(SerialGPS.read())) {
      if (gps.location.isValid()) {
        lastLat = String(gps.location.lat(), 6);
        lastLon = String(gps.location.lng(), 6);
        gpsEverFixed = true;
      }
    }
  }
}

static String buildLocationReply() {
  gpsPoll();
  if (gps.location.isValid() || gpsEverFixed) {
    String maps = "https://maps.google.com/?q=" + lastLat + "," + lastLon;
    String msg = "Lat: " + lastLat + "\nLon: " + lastLon + "\n" + maps;
    if (gps.satellites.isValid()) {
      msg += "\nSats: " + String(gps.satellites.value());
    }
    return msg;
  }
  // Пока GPS не подключён / нет фикса — честный ответ
  return String("GPS: нет фикса.\nПодключи NEO-6M (TX→GPIO7) и вынеси антенну на улицу.");
}

// ---------- разбор входящих SMS ----------
// Формат после CNMI=2,2:
// +CMT: "+79...","","yy/mm/dd,hh:mm:ss+zz"
// текст сообщения
static void handleIncomingLine(const String& line) {
  static bool expectBody = false;
  static String sender;

  String t = trimCopy(line);
  if (t.length() == 0) return;

  if (t.startsWith("+CMT:")) {
    // номер между первыми кавычками
    int q1 = t.indexOf('"');
    int q2 = t.indexOf('"', q1 + 1);
    if (q1 >= 0 && q2 > q1) {
      sender = t.substring(q1 + 1, q2);
    } else {
      sender = "";
    }
    expectBody = true;
    Serial.printf("SMS от: %s\n", sender.c_str());
    return;
  }

  if (!expectBody) return;
  expectBody = false;

  if (!senderAllowed(sender)) {
    Serial.println(F("SMS: номер не в белом списке, игнор."));
    return;
  }

  String body = toUpperRu(trimCopy(t));
  Serial.printf("SMS текст: %s\n", body.c_str());

  if (body == "PING" || body == "ПИНГ" || body.indexOf("PING") == 0) {
    simSendSms(sender, "OK");
    return;
  }

  if (body == "LOC" || body == "GPS" || body == "ГДЕ" ||
      body.indexOf("LOC") == 0 || body.indexOf("GPS") == 0 || body.indexOf("ГДЕ") == 0) {
    simSendSms(sender, buildLocationReply());
    return;
  }

  simSendSms(sender, "Команды: LOC / GPS / ГДЕ / PING");
}

static void simPoll() {
  while (SerialSIM.available()) {
    char c = (char)SerialSIM.read();
    if (c == '\r') continue;
    if (c == '\n') {
      if (simBuffer.length()) {
        handleIncomingLine(simBuffer);
        simBuffer = "";
      }
    } else {
      simBuffer += c;
      if (simBuffer.length() > 512) simBuffer.remove(0, simBuffer.length() - 256);
    }
  }
}

// ---------- Arduino ----------
void setup() {
  Serial.begin(115200);
  delay(1500);
  Serial.println();
  Serial.println(F("=== SMS-GPS tracker (ESP32-C3 + SIM800L) ==="));

  SerialSIM.begin(SIM_BAUD, SERIAL_8N1, PIN_SIM_RX, PIN_SIM_TX);
  SerialGPS.begin(GPS_BAUD, SERIAL_8N1, PIN_GPS_RX, PIN_GPS_TX);

  if (!simInit()) {
    Serial.println(F("Продолжаем без сети — перезапусти после проверки проводки."));
  }

  Serial.println(F("Готово. Жду SMS: LOC / GPS / ГДЕ / PING"));
}

void loop() {
  simPoll();
  gpsPoll();
  delay(5);
}
