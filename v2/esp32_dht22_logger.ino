// HeatWatch v2 - indoor temperature/humidity logger (ESP32 + DHT22, about Rs 500 for board and sensor,
// about Rs 960 a kit with case and USB power).
// Reads every 10 minutes, computes heat index and wet-bulb on the device, and posts JSON to a
// Google Apps Script web app (which appends a row to a Google Sheet). Buffers readings in RAM
// when Wi-Fi is down and sends them when it comes back.
// Libraries: "DHT sensor library" (Adafruit), "Adafruit Unified Sensor". Board: ESP32 Dev Module.

#include <WiFi.h>
#include <HTTPClient.h>
#include <DHT.h>
#include <time.h>

#define DHTPIN 4
#define DHTTYPE DHT22
const char* WIFI_SSID = "YOUR_WIFI";          // fill in on the device, never commit real values
const char* WIFI_PASS = "YOUR_PASSWORD";
const char* ENDPOINT  = "https://script.google.com/macros/s/YOUR_DEPLOYMENT_ID/exec";
const char* UNIT_ID   = "S01";                // unit code; household link kept on paper only
const float CAL_OFFSET_C = 0.0;               // from side-by-side calibration
const unsigned long INTERVAL_MS = 10UL * 60UL * 1000UL;

DHT dht(DHTPIN, DHTTYPE);
String queue[48];                             // up to 8 hours of readings
int qn = 0;

float wetBulbStull(float t, float rh) {
  return t * atan(0.151977 * sqrt(rh + 8.313659)) + atan(t + rh) - atan(rh - 1.676331)
       + 0.00391838 * pow(rh, 1.5) * atan(0.023101 * rh) - 4.686035;
}

void connectWifi() {
  if (WiFi.status() == WL_CONNECTED) return;
  WiFi.begin(WIFI_SSID, WIFI_PASS);
  for (int i = 0; i < 20 && WiFi.status() != WL_CONNECTED; i++) delay(500);
}

void setup() {
  Serial.begin(115200);
  dht.begin();
  connectWifi();
  configTime(19800, 0, "pool.ntp.org");       // IST = UTC+5:30
}

void loop() {
  float t = dht.readTemperature() + CAL_OFFSET_C;
  float rh = dht.readHumidity();
  bool ok = !isnan(t) && !isnan(rh) && rh >= 0 && rh <= 100 && t > 15 && t < 50;   // QC on device
  time_t now = time(nullptr);
  bool clockOk = now > 1700000000;            // false until NTP has synced; then the timestamp would read 1970
  char ts[25];
  strftime(ts, sizeof(ts), "%Y-%m-%dT%H:%M:%S", localtime(&now));
  String row = String("{\"unit\":\"") + UNIT_ID + "\",\"ts\":\"" + ts + "\",\"t\":" + (ok ? String(t, 1) : "null")
             + ",\"rh\":" + (ok ? String(rh, 0) : "null")
             + ",\"hi\":" + (ok ? String(dht.computeHeatIndex(t, rh, false), 1) : "null")
             + ",\"tw\":" + (ok ? String(wetBulbStull(t, rh), 1) : "null")
             + ",\"qc\":\"" + (ok && clockOk ? "OK" : "CHECK") + "\"}";
  if (qn < 48) queue[qn++] = row;

  connectWifi();
  if (WiFi.status() == WL_CONNECTED) {
    int sent = 0;
    for (int i = 0; i < qn; i++) {
      HTTPClient http;
      http.begin(ENDPOINT);
      http.addHeader("Content-Type", "application/json");
      if (http.POST(queue[i]) > 0) sent++; else { http.end(); break; }
      http.end();
    }
    for (int i = sent; i < qn; i++) queue[i - sent] = queue[i];
    qn -= sent;
  }
  Serial.println(row);
  delay(INTERVAL_MS);
}
