
/*
 * This file is part of librarY.
 *HHH
 * librarY is free software: you can redistribute it and/or modify
 * it under the terms of the GNU Affero General Public License as
 * published by the Free Software Foundation, either version 3 of
 * the License, or (at your option) any later version.
 *
 * librarY is distributed in the hope that it will be useful,
 * but WITHOUT ANY WARRANTY; without even the implied warranty of
 * MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.
 * See the LICENSE file for details.
 */

/*
 * Library Register System - ESP32-WROOM firmware
 *  sd card module and nfc card reader module  uses vspi and hspi protocol not same serial spi
 * Hardware assumed:
 *   ESP32-WROOM (Bluetooth Classic capable)
 *   MFRC522 RC522 NFC reader (SPI)
 *   DS3231 RTC (I2C)
 *   microSD module (SPI)
 *
 * Libraries (Arduino Library Manager):
 *   MFRC522 by GithubCommunity
 *   RTClib by Adafruit
 *   SD and SPI (ESP32 Arduino core)
 *   BluetoothSerial (ESP32 Arduino core)
 *
 * NFC card format:
 *   NFC Forum Type 2 stickers (NXP MIFARE Ultralight / NTAG213 family,
 *   ISO 14443-3A, SAK 0x00), writable, no key needed.
 *   Visitor fields are stored ON the card, not in a UID lookup table.
 *   The 96-byte record uses user pages 4-27 (24 pages x 4 bytes); NTAG213
 *   has user pages 4-39, so the lock/config pages after them are never touched.
 *   Writing a card replaces any NDEF data on it.
 *   Card contents: USN/Roll No, name, department, year, visitor type, optional section.
 *
 * USB Serial clock commands (115200 baud, Newline):
 *   LIVE ON / LIVE OFF         Show or hide USB clock ticks (on at boot).
 *   CLOCK READ                 App probe and fresh RTC reading.
 *   TIME                       Read the local clock.
 *   TIME|YYYY-MM-DD HH:MM:SS   Set the current local date and time.
 * USB Serial registration command:
 *   WRITE|USN|Name|Department|Year|VisitorType[|Section]
 * Example:
 *   WRITE|4SF23CS001|Student 01|CSE|2|STUDENT|A
 * Send WRITE first, then present the sticker when prompted.
 *
 * Bluetooth protocol (matches Python backend):
 *   PING\n -> PONG|LibraryRegister-ESP32|1\n
 *   LIST\n -> FILE|DD_MM_YYYY.csv|size\n ... END\n
 *   GET|DD_MM_YYYY.csv\n -> DATA|filename|size\n followed by exactly size raw bytes.
 *
 * CSV columns:
 *   roll no/usn no,name,department,year,visitor_type,date,in_time,out_time,section
 *
 * Behaviour:
 *   First scan today creates a row with in_time and blank out_time.
 *   Next scan today fills out_time. A later scan starts a new visit.
 *   10-second per-card cooldown prevents repeated reads.
 */


#include <Arduino.h>
#include <SPI.h>
#include <SD.h>
#include <Wire.h>
#include <RTClib.h>
#include <Preferences.h>
#include <MFRC522.h>
#include <BluetoothSerial.h>
#include <ctype.h>


#define STATUS_LED 2
#define LED_ON LOW   // Common for active-low onboard LEDs
bool successLedActive = false;
uint32_t ledStartedAt = 0;


// --------------------------- Pin configuration ---------------------------
static constexpr uint8_t RFID_SS_PIN  = 5;
static constexpr uint8_t RFID_RST_PIN = 22;
static constexpr uint8_t SD_CS_PIN    = 4;   // Change if your SD module uses another CS pin.
static constexpr int I2C_SDA_PIN      = 21;
static constexpr int I2C_SCL_PIN      = 26;

// VSPI defaults on a classic ESP32-WROOM: SCK=18, MISO=19, MOSI=23.
// RC522 and SD share SPI but have separate CS pins.

static constexpr uint32_t CARD_COOLDOWN_MS = 10000UL;
static constexpr char DEVICE_NAME[] = "LibraryRegister-ESP32";
static constexpr char LEGACY_HEADER[] =
  "roll no/usn no,name,department,year,visitor_type,date,in_time,out_time";
static constexpr char CSV_HEADER[] =
  "roll no/usn no,name,department,year,visitor_type,date,in_time,out_time,section\n";

MFRC522 rfid(RFID_SS_PIN, RFID_RST_PIN);
RTC_DS3231 rtc;
BluetoothSerial SerialBT;

bool sdReady = false;
bool rtcReady = false;
SPIClass sdSPI(HSPI);
// ------------------------------ Card record ------------------------------
#pragma pack(push, 1)
struct VisitorCard {
  char magic[4];       // "LIBR"
  uint8_t version;     // 1: original, 2: section in reserved space
  char usn[17];        // 16 chars + NUL
  char name[25];       // 24 chars + NUL
  char department[13]; // 12 chars + NUL
  char year[5];        // 4 chars + NUL
  char visitorType[13];// 12 chars + NUL
  char section[9];     // 8 ASCII characters + NUL
  uint8_t reserved[9];
};
#pragma pack(pop)
static_assert(sizeof(VisitorCard) == 96, "VisitorCard must occupy 24 Type 2 pages");

// Type 2 tag layout: 4-byte pages; user memory starts at page 4.
static constexpr byte CARD_FIRST_PAGE = 4;
static constexpr byte CARD_PAGE_SIZE = 4;
static constexpr byte CARD_PAGE_COUNT = sizeof(VisitorCard) / CARD_PAGE_SIZE;   // 24
static constexpr byte CARD_READ_SIZE = 16;   // one READ returns 4 pages
static_assert(sizeof(VisitorCard) % CARD_READ_SIZE == 0, "record must be whole 16-byte reads");

// Store binary UIDs so a busy class change needs no heap allocation.
// Never evict a card that is still within its cooldown.
struct RecentCard {
  uint32_t seenAt;
  byte size;
  byte uid[sizeof(rfid.uid.uidByte)];
};
static constexpr size_t COOLDOWN_SLOTS = 256;
RecentCard recentCards[COOLDOWN_SLOTS] = {};
size_t recentStart = 0;
size_t recentCount = 0;

// ------------------------------- Utilities --------------------------------
String twoDigits(int value) {
  return (value < 10 ? "0" : "") + String(value);
}

String dateString(const DateTime &now) {
  return twoDigits(now.day()) + "_" +
         twoDigits(now.month()) + "_" +
         String(now.year());
}

String isoDate(const DateTime &now) {
  return String(now.year()) + "-" + twoDigits(now.month()) + "-" + twoDigits(now.day());
}

String timeString(const DateTime &now) {
  return twoDigits(now.hour()) + ":" + twoDigits(now.minute()) + ":" + twoDigits(now.second());
}

void blinkSuccessLED() {
  digitalWrite(STATUS_LED, LED_ON);
  ledStartedAt = millis();
  successLedActive = true;
}

void updateSuccessLED() {
  if (successLedActive &&
      (uint32_t)(millis() - ledStartedAt) >= 2000UL) {
    digitalWrite(STATUS_LED, !LED_ON);
    successLedActive = false;
  }
}

// The compiler supplies a wall-clock time, not the upload time or a time zone.
// Keep local time on the DS3231. USB TIME can correct upload delay or a zone change.
bool validClock(const DateTime &dt) {
  return dt.year() >= 2000 && dt.year() <= 2099 && dt.month() >= 1 && dt.month() <= 12 &&
         dt.day() >= 1 && dt.day() <= 31 && dt.hour() < 24 && dt.minute() < 60 &&
         dt.second() < 60 && dt.isValid();
}

// Read time and oscillator status together. RTClib 2.1.4 now() does not
// expose a failed I2C transfer, so check the byte count before decoding.
static constexpr uint8_t CLOCK_OK = 0, CLOCK_IO = 1, CLOCK_STOPPED = 2, CLOCK_INVALID = 3;
bool clockWriteUnverified = false;

uint8_t clockBCD(uint8_t value) {
  if ((value & 15) > 9 || (value >> 4) > 9) return 255;
  return (value >> 4) * 10 + (value & 15);
}

DateTime readClock(uint8_t &state) {
  state = CLOCK_IO;
  constexpr uint8_t address = 0x68;
  uint8_t data[16];  // DS3231 registers 0x00 (seconds) through 0x0F (status)
  for (int attempt = 0; attempt < 3; ++attempt) {
    if (attempt) delay(20);
    Wire.beginTransmission(address);
    Wire.write(uint8_t(0));
    if (Wire.endTransmission(false) != 0 ||
        Wire.requestFrom(address, sizeof(data)) != sizeof(data)) continue;
    for (uint8_t &byteValue : data) byteValue = Wire.read();
    if (data[15] & 0x80) {
      state = CLOCK_STOPPED;
      break;
    }
    state = CLOCK_INVALID;
    if (data[2] & 0x80 || data[5] & 0x80) break;  // Reserved bit or year 2100+.
    uint8_t hour = clockBCD(data[2]);
    if (data[2] & 0x40) {  // 12-hour mode
      hour = clockBCD(data[2] & 0x1F);
      if (hour < 1 || hour > 12) break;
      hour = hour % 12 + ((data[2] & 0x20) ? 12 : 0);
    }
    DateTime value(2000 + clockBCD(data[6]), clockBCD(data[5]), clockBCD(data[4]),
                   hour, clockBCD(data[1]), clockBCD(data[0]));
    if (validClock(value)) state = CLOCK_OK;
    return value;
  }
  return DateTime();
}

bool checkClock(uint8_t state) {
  rtcReady = state == CLOCK_OK && !clockWriteUnverified;
  if (state == CLOCK_IO) {
    Serial.println(F("DS3231 read failed. Check power, GND, SDA 21 and SCL 26. Retry STATUS."));
  } else if (!rtcReady) {
    if (state == CLOCK_STOPPED) Serial.println(F("DS3231 oscillator stopped. Check backup battery if repeated."));
    else if (state == CLOCK_INVALID) Serial.println(F("DS3231 date or time is invalid."));
    else Serial.println(F("RTC update not verified."));
    Serial.println(F("Connect USB and use Reader clock in the app, or send TIME|YYYY-MM-DD HH:MM:SS"));
  }
  return rtcReady;
}

// Keep machine replies separate from the human-readable live stream.
void reportClock(Print &out) {
  uint8_t state;
  const DateTime now = readClock(state);
  out.print(F("LibraryRegister-ESP32|RTC|2|"));
  if (state == CLOCK_IO) out.println(F("NO_DEVICE"));
  else if (state == CLOCK_STOPPED) out.println(F("STOPPED"));
  else if (state == CLOCK_INVALID || clockWriteUnverified) out.println(F("INVALID"));
  else out.println(isoDate(now) + " " + timeString(now));
}

void printClock() {
  uint8_t state;
  const DateTime current = readClock(state);
  if (checkClock(state)) {
    Serial.println("RTC local time: " + isoDate(current) + " " + timeString(current));
  }
}

bool setClock(const DateTime &target) {
  rtcReady = false;
  if (!rtc.begin()) {
    Serial.println(F("WARNING: DS3231 not detected. Check SDA 21 and SCL 26."));
    return false;
  }
  rtc.adjust(target);
  uint8_t state;
  const DateTime actual = readClock(state);
const uint32_t actualTime = actual.unixtime();
const uint32_t targetTime = target.unixtime();

  rtcReady = state == CLOCK_OK &&
           actualTime >= targetTime &&
           actualTime - targetTime <= 1U;
  clockWriteUnverified = !rtcReady;
  if (!rtcReady) Serial.println(F("RTC update failed verification. Check wiring and resend TIME|YYYY-MM-DD HH:MM:SS."));
  return rtcReady;
}


void startClock() {
  uint8_t state;
  readClock(state);

  const DateTime built(F(__DATE__), F(__TIME__));

  Preferences settings;

  if (validClock(built) && settings.begin("library-rtc", false)) {
    const uint32_t stamp = built.unixtime();
    const uint32_t savedStamp = settings.getUInt("build", 0);

    if (stamp > savedStamp) {
      bool initialisationSuccessful = false;

      if (state == CLOCK_STOPPED || state == CLOCK_INVALID) {
        Serial.println(F("Setting approximate local time from new build. Verify with TIME."));

        // Only consider the build processed if RTC setup succeeds.
        initialisationSuccessful = setClock(built);

        if (!initialisationSuccessful) {
          Serial.println(F("RTC initialisation failed. Will retry on next boot."));
        }
      }
      else if (state == CLOCK_OK) {
        // Existing RTC time is valid. Do not overwrite it.
        initialisationSuccessful = true;
      }
      else {
        // CLOCK_IO: RTC is unavailable. Do not consume the build marker.
        Serial.println(F("RTC unavailable. Automatic setup will retry on next boot."));
      }

      // Save the marker only after successful initialisation
      // or confirmation that the existing RTC clock is valid.
      if (initialisationSuccessful) {
        if (settings.putUInt("build", stamp) != sizeof(stamp)) {
          Serial.println(F("Could not save RTC build marker."));
        }
      }
    }

    settings.end();
  }
  else {
    Serial.println(F("Automatic RTC setup unavailable. Use USB TIME."));
  }

  printClock();

  if (rtcReady) {
    Serial.println(F("DS3231 ready."));
  }
}


// Only display readings from the DS3231. A slow Bluetooth transfer may skip
// display updates, but the chip continues to keep time independently.
bool liveClock = true;
uint32_t previousTick = 0;

void pollLiveClock() {
  const uint32_t now = millis();
  if (!liveClock || uint32_t(now - previousTick) < 1000U) return;
  previousTick = now;
  uint8_t state;
  const DateTime current = readClock(state);
  if (state != CLOCK_OK || clockWriteUnverified) {
    if (rtcReady) checkClock(state);
    return;
  }
  if (!rtcReady) Serial.println(F("DS3231 clock recovered."));
  rtcReady = true;
  Serial.println("RTC local time: " + isoDate(current) + " " + timeString(current));
}

// A running clock can only be nudged over Bluetooth, never reset to another
// day. Do not move behind a visit saved during this boot.
uint32_t lastVisitTime = 0;
bool clockAdjusted = false;
uint32_t lastAdjustmentMs = 0;

bool allowClockSync(const DateTime &target) {
  uint8_t state;
  const DateTime current = readClock(state);
  if (state == CLOCK_IO || clockWriteUnverified || target.unixtime() < lastVisitTime) return false;
  if (clockAdjusted && uint32_t(millis() - lastAdjustmentMs) < 600000UL) return false;
  if (state == CLOCK_STOPPED || state == CLOCK_INVALID) return true;
  const int64_t delta = int64_t(target.unixtime()) - current.unixtime();
  return isoDate(target) == isoDate(current) &&
         ((delta >= 2 && delta <= 120) || (delta <= -2 && delta >= -120));
}

void applyClockCommand(const String &line, bool wireless) {
  Print &out = wireless ? static_cast<Print &>(SerialBT) : static_cast<Print &>(Serial);
  const char pattern[] = "TIME|####-##-## ##:##:##";
  bool valid = line.length() == sizeof(pattern) - 1;
  for (size_t i = 0; valid && i < sizeof(pattern) - 1; ++i) {
    valid = pattern[i] == '#' ? isDigit(line[i]) : line[i] == pattern[i];
  }
  if (!valid) {
    out.println(F("RTC|SET|INVALID"));
    return;
  }
  const int year = line.substring(5, 9).toInt();
  const DateTime target(year, line.substring(10, 12).toInt(), line.substring(13, 15).toInt(),
                        line.substring(16, 18).toInt(), line.substring(19, 21).toInt(),
                        line.substring(22, 24).toInt());
  if (year < 2000 || year > 2099 || !validClock(target)) {
    out.println(F("RTC|SET|INVALID"));
  } else if (wireless && !allowClockSync(target)) {
    out.println(F("RTC|SET|DEFERRED"));
  } else if (!setClock(target)) {
    out.println(F("RTC|SET|FAILED"));
  } else {
    lastAdjustmentMs = millis();
    clockAdjusted = true;
    out.println(F("RTC|SET|OK"));
    if (!wireless) printClock();
  }
}

String dailyFilename(const DateTime &now) {
  return "/" + dateString(now) + ".csv";
}

String cardUidString() {
  String value;
  for (byte i = 0; i < rfid.uid.size; i++) {
    if (rfid.uid.uidByte[i] < 0x10) value += '0';
    value += String(rfid.uid.uidByte[i], HEX);
  }
  value.toUpperCase();
  return value;
}

bool canLogCard() {
  const uint32_t now = millis();
  // Only successful saves are appended, so expired entries form a prefix.
  while (recentCount && (uint32_t)(now - recentCards[recentStart].seenAt) >= CARD_COOLDOWN_MS) {
    recentStart = (recentStart + 1) % COOLDOWN_SLOTS;
    --recentCount;
  }
  if (!rfid.uid.size || rfid.uid.size > sizeof(rfid.uid.uidByte)) return false;
  for (size_t i = 0; i < recentCount; ++i) {
    const RecentCard &card = recentCards[(recentStart + i) % COOLDOWN_SLOTS];
    if (card.size == rfid.uid.size && memcmp(card.uid, rfid.uid.uidByte, card.size) == 0) {
      return false;
    }
  }
  if (recentCount == COOLDOWN_SLOTS) {
    Serial.println(F("Reader busy. Visit not saved. Please tap again shortly."));
    return false;
  }
  return true;
}

void rememberCard() {
  RecentCard &card = recentCards[(recentStart + recentCount) % COOLDOWN_SLOTS];
  card.seenAt = millis();
  card.size = rfid.uid.size;
  memcpy(card.uid, rfid.uid.uidByte, card.size);
  ++recentCount;
}

String csvEscape(const String &input) {
  String out = "\"";
  for (size_t i = 0; i < input.length(); ++i) {
    if (input[i] == '"') out += "\"\"";
    else out += input[i];
  }
  out += '"';
  return out;
}

// Parse one CSV line, including quoted commas and doubled quotes.
int parseCsvLine(const String &line, String fields[], int maxFields) {
  int count = 0;
  String field;
  bool quoted = false;
  for (size_t i = 0; i < line.length(); ++i) {
    char c = line[i];
    if (c == '"') {
      if (quoted && i + 1 < line.length() && line[i + 1] == '"') {
        field += '"'; ++i;
      } else quoted = !quoted;
    } else if (c == ',' && !quoted) {
      if (count == maxFields) return 0;
      fields[count++] = field;
      field = "";
    } else field += c;
  }
  if (quoted || count == maxFields) return 0;
  fields[count++] = field;
  return count;
}

bool safeField(const String &s, size_t maxLen) {
  if (s.length() == 0 || s.length() > maxLen) return false;
  bool hasContent = false;
  for (size_t i = 0; i < s.length(); ++i) {
    if (s[i] == '\n' || s[i] == '\r' || s[i] == '|') return false;
    if (!isspace(static_cast<unsigned char>(s[i]))) hasContent = true;
  }
  return hasContent;
}

// ------------------------------ NFC access --------------------------------
// The stickers are NFC Forum Type 2 (Ultralight/NTAG): no authentication,
// READ returns 16 bytes (4 pages), WRITE stores one 4-byte page.
bool isType2Tag() {
  MFRC522::PICC_Type type = rfid.PICC_GetType(rfid.uid.sak);
  if (type != MFRC522::PICC_TYPE_MIFARE_UL) {
    Serial.print(F("Unsupported tag type: "));
    Serial.println(rfid.PICC_GetTypeName(type));
    Serial.println(F("Use NFC Forum Type 2 stickers (MIFARE Ultralight / NTAG213)."));
    return false;
  }
  return true;
}

bool validSection(const String &value) {
  if (!value.length() || value.length() > 8) return false;
  for (size_t i = 0; i < value.length(); ++i) {
    char c = value[i];
    if (!isalnum(static_cast<unsigned char>(c)) && c != '-' && c != '_') return false;
  }
  return true;
}

bool readVisitorCard(VisitorCard &record) {
  if (!isType2Tag()) return false;
  uint8_t *destination = reinterpret_cast<uint8_t *>(&record);
  for (byte offset = 0; offset < sizeof(VisitorCard); offset += CARD_READ_SIZE) {
    byte page = CARD_FIRST_PAGE + offset / CARD_PAGE_SIZE;
    byte buffer[18];   // 16 data bytes + 2 CRC bytes
    byte size = sizeof(buffer);
    MFRC522::StatusCode status = rfid.MIFARE_Read(page, buffer, &size);
    if (status != MFRC522::STATUS_OK) {
      Serial.print(F("NFC read failed: "));
      Serial.println(rfid.GetStatusCodeName(status));
      return false;
    }
    memcpy(destination + offset, buffer, CARD_READ_SIZE);
  }

  if (memcmp(record.magic, "LIBR", 4) != 0) return false;
  if (record.version == 1) {
    record.section[0] = 0;  // Legacy reserved bytes have no meaning.
  } else if (record.version != 2 || !memchr(record.section, 0, sizeof(record.section)) ||
             !validSection(record.section)) {
    return false;
  }
  record.usn[16] = '\0';
  record.name[24] = '\0';
  record.department[12] = '\0';
  record.year[4] = '\0';
  record.visitorType[12] = '\0';
  return safeField(record.usn, 16) && safeField(record.name, 24) &&
         safeField(record.department, 12) && safeField(record.year, 4) &&
         safeField(record.visitorType, 12);
}

// Page 3 is the Capability Container; byte 2 is the data area size / 8
// (0x12 = 144 bytes on NTAG213, 0x06 = 48 bytes on plain Ultralight).
bool hasRoomForRecord() {
  byte buffer[18];
  byte size = sizeof(buffer);
  if (rfid.MIFARE_Read(3, buffer, &size) != MFRC522::STATUS_OK) {
    Serial.println(F("Could not read the sticker's size."));
    return false;
  }
  uint16_t capacity = (uint16_t)buffer[2] * 8;
  if (capacity < sizeof(VisitorCard)) {
    Serial.print(F("Sticker too small: "));
    Serial.print(capacity);
    Serial.println(F(" bytes, need 96. Use NTAG213 or larger."));
    return false;
  }
  return true;
}

bool writeVisitorCard(const VisitorCard &record) {
  if (!isType2Tag() || !hasRoomForRecord()) return false;
  const uint8_t *source = reinterpret_cast<const uint8_t *>(&record);
  // Page 0 holds the "LIBR" marker. Blank it first and write it last, so a sticker
  // pulled away part-way reads as empty instead of a mix of old and new details.
  byte blankPage[CARD_PAGE_SIZE] = {0, 0, 0, 0};
  MFRC522::StatusCode blanked =
      rfid.MIFARE_Ultralight_Write(CARD_FIRST_PAGE, blankPage, CARD_PAGE_SIZE);
  if (blanked != MFRC522::STATUS_OK) {
    Serial.print(F("NFC write failed at page "));
    Serial.print(CARD_FIRST_PAGE);
    Serial.print(F(": "));
    Serial.println(rfid.GetStatusCodeName(blanked));
    return false;
  }
  for (byte n = 1; n <= CARD_PAGE_COUNT; ++n) {
    byte i = n % CARD_PAGE_COUNT;   // pages 1..23, then page 0 last
    byte buffer[CARD_PAGE_SIZE];
    memcpy(buffer, source + i * CARD_PAGE_SIZE, CARD_PAGE_SIZE);
    MFRC522::StatusCode status =
        rfid.MIFARE_Ultralight_Write(CARD_FIRST_PAGE + i, buffer, CARD_PAGE_SIZE);
    if (status != MFRC522::STATUS_OK) {
      Serial.print(F("NFC write failed at page "));
      Serial.print(CARD_FIRST_PAGE + i);
      Serial.print(F(": "));
      Serial.println(rfid.GetStatusCodeName(status));
      return false;
    }
  }

  // Read back and compare so a sticker pulled away mid-write is reported.
  VisitorCard check{};
  if (!readVisitorCard(check) || memcmp(&check, &record, sizeof(VisitorCard)) != 0) {
    Serial.println(F("NFC verify failed: keep the sticker on the reader and write again."));
    return false;
  }
  return true;
}

bool waitForCard(uint32_t timeoutMs) {
  uint32_t start = millis();
  while ((uint32_t)(millis() - start) < timeoutMs) {
    if (rfid.PICC_IsNewCardPresent() && rfid.PICC_ReadCardSerial()) return true;
    delay(30);
  }
  return false;
}

void finishCardSession() {
  rfid.PICC_HaltA();
  rfid.PCD_StopCrypto1();
}

// ------------------------------- CSV log ----------------------------------
bool validDailyFilename(const String &name);

// A missing canonical file with a backup indicates an interrupted replacement.
bool restoreDailyFile(const String &path) {
  String backupPath = path + ".bak";
  return SD.exists(path) || !SD.exists(backupPath) || SD.rename(backupPath, path);
}

bool restoreInterruptedFiles() {
  bool restored = true;
  String previous;
  for (;;) {
    File root = SD.open("/");
    if (!root) return false;
    String next;
    for (File entry = root.openNextFile(); entry; entry = root.openNextFile()) {
      if (!entry.isDirectory()) {
        String name = entry.name();
        int slash = name.lastIndexOf('/');
        if (slash >= 0) name = name.substring(slash + 1);
        if (name.endsWith(".bak")) {
          name = name.substring(0, name.length() - 4);
          if (validDailyFilename(name) && name > previous &&
              (!next.length() || name < next) && !SD.exists("/" + name)) {
            next = name;
          }
        }
      }
      entry.close();
    }
    root.close();
    if (!next.length()) return restored;
    if (!restoreDailyFile("/" + next)) restored = false;
    previous = next;
  }
}

bool copyCsvBytes(File &source, File &destination, size_t bytes) {
  uint8_t buffer[256];
  while (bytes) {
    size_t count = bytes < sizeof(buffer) ? bytes : sizeof(buffer);
    if (source.read(buffer, count) != count || destination.write(buffer, count) != count) {
      return false;
    }
    bytes -= count;
  }
  return true;
}

// Upgrade only the active legacy file, inside the same staged write as the visit.
// Copy whole rows without buffering the day. Keep old section values blank.
bool copyLegacyRows(File &source, File &destination, size_t bytes, size_t &expectedSize) {
  bool pending = false;
  while (bytes--) {
    int c = source.read();
    if (c < 0) return false;
    if (c == '\r' || c == '\n') {
      if (pending) {
        if (destination.write(static_cast<uint8_t>(',')) != 1) return false;
        ++expectedSize;
      }
      pending = false;
    } else {
      pending = true;
    }
    if (destination.write(static_cast<uint8_t>(c)) != 1) return false;
  }
  if (pending) {
    ++expectedSize;
    return destination.write(static_cast<uint8_t>(',')) == 1;
  }
  return true;
}

bool writeDailyFile(const String &path, File &source, size_t oldSize,
                    size_t before, size_t after, const String &row, bool needsHeader,
                    bool needsSeparator, size_t legacyHeaderSize) {
  String stagingPath = path + ".new";
  File staged = SD.open(stagingPath, FILE_WRITE);
  bool complete = static_cast<bool>(staged);
  size_t expectedSize = before + row.length() + oldSize - after;
  if (complete && (needsHeader || legacyHeaderSize)) {
    size_t headerSize = sizeof(CSV_HEADER) - 1;
    complete = staged.write(reinterpret_cast<const uint8_t *>(CSV_HEADER), headerSize) == headerSize;
    expectedSize = expectedSize - legacyHeaderSize + headerSize;
  }
  if (complete && before) {
    complete = source.seek(legacyHeaderSize) &&
               (legacyHeaderSize ? copyLegacyRows(source, staged, before - legacyHeaderSize, expectedSize)
                                 : copyCsvBytes(source, staged, before));
  }
  if (complete && needsSeparator) {
    complete = staged.write(static_cast<uint8_t>('\n')) == 1;
    ++expectedSize;
  }
  if (complete) {
    complete = staged.write(reinterpret_cast<const uint8_t *>(row.c_str()), row.length()) == row.length();
  }
  if (complete && after < oldSize) {
    complete = source.seek(after) &&
               (legacyHeaderSize ? copyLegacyRows(source, staged, oldSize - after, expectedSize)
                                 : copyCsvBytes(source, staged, oldSize - after));
  }
  bool hasOriginal = static_cast<bool>(source);
  source.close();
  staged.close();

  if (complete) {
    File check = SD.open(stagingPath, FILE_READ);
    complete = check && check.size() == expectedSize;
    check.close();
  }
  if (!complete) {
    SD.remove(stagingPath);
    return false;
  }

  String backupPath = path + ".bak";
  if (hasOriginal && ((SD.exists(backupPath) && !SD.remove(backupPath)) ||
                      !SD.rename(path, backupPath))) {
    SD.remove(stagingPath);
    return false;
  }
  if (!SD.rename(stagingPath, path)) {
    restoreDailyFile(path);
    SD.remove(stagingPath);
    return false;
  }
  if (hasOriginal) SD.remove(backupPath);
  return true;
}

bool recordVisit(const VisitorCard &visitor) {
  if (!sdReady) {
    Serial.println(F("Cannot record: microSD unavailable."));
    return false;
  }

  uint8_t state;
  const DateTime now = readClock(state);
  if (!checkClock(state)) {
    Serial.println(F("Visit not saved. Resolve RTC issue and scan again."));
    return false;
  }
  String path = dailyFilename(now);
  if (!restoreDailyFile(path)) {
    Serial.println(F("Could not restore the daily CSV backup."));
    return false;
  }
  File input = SD.open(path, FILE_READ);
  if (!input && SD.exists(path)) {
    Serial.println(F("Could not open the daily CSV."));
    return false;
  }

  String targetUSN = String(visitor.usn);
  String targetDate = isoDate(now);
  String currentLine;
  String latestOpenLine;
  size_t oldSize = input ? input.size() : 0;
  size_t lineStart = 0;
  size_t legacyHeaderSize = 0;
  size_t latestOpenStart = 0;
  size_t latestOpenEnd = 0;
  int lastByte = '\n';
  auto rememberOpenLine = [&](size_t end) {
    String fields[9];
    int n = parseCsvLine(currentLine, fields, 9);
    if (n == (legacyHeaderSize ? 8 : 9) && fields[0] == targetUSN && fields[5] == targetDate && !fields[7].length()) {
      latestOpenLine = currentLine;
      latestOpenStart = lineStart;
      latestOpenEnd = end;
    }
  };

  for (size_t offset = 0; offset < oldSize; ++offset) {
    int ch = input.read();
    if (ch < 0) {
      input.close();
      Serial.println(F("Could not read the daily CSV."));
      return false;
    }
    lastByte = ch;
    if (ch == '\n') {
      if (lineStart) {
        rememberOpenLine(offset + 1);
      } else if (currentLine == LEGACY_HEADER) {
        legacyHeaderSize = offset + 1;
      } else if (currentLine + "\n" != CSV_HEADER) {
        input.close();
        Serial.println(F("Unknown CSV header; existing file preserved."));
        return false;
      }
      currentLine = "";
      lineStart = offset + 1;
    } else if (ch != '\r') {
      currentLine += static_cast<char>(ch);
    }
  }
  if (lineStart && currentLine.length()) rememberOpenLine(oldSize);

  bool checkout = latestOpenLine.length();
  bool needsHeader = !lineStart;
  String row;
  if (checkout) {
    String fields[9];
    parseCsvLine(latestOpenLine, fields, 9);
    fields[7] = timeString(now);
    for (int i = 0; i < 9; ++i) {
      if (i) row += ',';
      row += csvEscape(fields[i]);
    }
  } else {
    row = csvEscape(visitor.usn) + "," + csvEscape(visitor.name) + "," +
          csvEscape(visitor.department) + "," + csvEscape(visitor.year) + "," +
          csvEscape(visitor.visitorType) + "," + csvEscape(targetDate) + "," +
          csvEscape(timeString(now)) + ",\"\"," + csvEscape(visitor.section);
  }
  row += '\n';

  // Old firmware could leave a short header behind after a failed write.
  // Rebuild exact prefixes of the expected header and preserve other content.
  if (needsHeader && (oldSize >= sizeof(CSV_HEADER) ||
                     strncmp(CSV_HEADER, currentLine.c_str(), oldSize) != 0)) {
    input.close();
    Serial.println(F("Incomplete daily CSV header; existing file preserved."));
    return false;
  }
  size_t before = checkout ? latestOpenStart : (needsHeader ? 0 : oldSize);
  size_t after = checkout ? latestOpenEnd : oldSize;
  if (!writeDailyFile(path, input, oldSize, before, after, row, needsHeader,
                      !checkout && !needsHeader && lastByte != '\n', legacyHeaderSize)) {
    Serial.println(F("Visit write failed: could not save the daily CSV."));
    return false;
  }
  blinkSuccessLED();  
  lastVisitTime = now.unixtime();
  Serial.println(checkout ? F("CHECK-OUT recorded.") : F("CHECK-IN recorded."));
  
  return true;
}

// --------------------------- Bluetooth protocol --------------------------
bool validDailyFilename(const String &name) {
  if (name.length() != 14 || !name.endsWith(".csv")) return false;
  for (int i = 0; i < 10; ++i) {
    if (i == 2 || i == 5) { if (name[i] != '_') return false; }
    else if (!isDigit(name[i])) return false;
  }
  return true;
}

void bluetoothList() {
  if (!restoreInterruptedFiles()) {
    SerialBT.println("ERROR|SD_RESTORE_FAILED");
    return;
  }
  File root = SD.open("/");
  if (!root) { SerialBT.println("ERROR|SD_OPEN_FAILED"); return; }
  File entry = root.openNextFile();
  while (entry) {
    if (!entry.isDirectory()) {
      String name = String(entry.name());
      int slash = name.lastIndexOf('/');
      if (slash >= 0) name = name.substring(slash + 1);
      if (validDailyFilename(name)) {
        SerialBT.print("FILE|");
        SerialBT.print(name);
        SerialBT.print('|');
        SerialBT.println((uint32_t)entry.size());
      }
    }
    entry.close();
    entry = root.openNextFile();
  }
  root.close();
  SerialBT.println("END");
}

void bluetoothGet(const String &filename) {
  if (!validDailyFilename(filename)) {
    SerialBT.println("ERROR|INVALID_FILENAME");
    return;
  }
  String path = "/" + filename;
  if (!restoreDailyFile(path)) {
    SerialBT.println("ERROR|SD_RESTORE_FAILED");
    return;
  }
  File file = SD.open(path, FILE_READ);
  if (!file) {
    SerialBT.println("ERROR|NOT_FOUND");
    return;
  }
  uint32_t remaining = file.size();
  SerialBT.print("DATA|");
  SerialBT.print(filename);
  SerialBT.print('|');
  SerialBT.println(remaining);
  // Once the binary body starts, the desktop expects the advertised byte count.
  // Stop on I/O failure so it rejects the short transfer rather than reading an
  // error message as CSV data.
  uint8_t buffer[128];
  while (remaining) {
    size_t requested = remaining < sizeof(buffer) ? remaining : sizeof(buffer);
    size_t count = file.read(buffer, requested);
    if (count == 0 || count > requested) {
      Serial.println(F("Bluetooth transfer stopped: could not read the daily CSV."));
      break;
    }
    if (SerialBT.write(buffer, count) != count) {
      Serial.println(F("Bluetooth transfer stopped: could not send the daily CSV."));
      break;
    }
    remaining -= count;
  }
  file.close();
}

void handleBluetoothCommand(const String &command) {
  if (command == "PING") {
    SerialBT.println("PONG|LibraryRegister-ESP32|1");
  } else if (command == "CLOCK READ") {
    reportClock(SerialBT);
  } else if (command.startsWith("CLOCK SYNC|")) {
    applyClockCommand("TIME|" + command.substring(11), true);
  } else if (command == "LIST") {
    if (sdReady) bluetoothList(); else SerialBT.println("ERROR|SD_UNAVAILABLE");
  } else if (command.startsWith("GET|")) {
    if (sdReady) bluetoothGet(command.substring(4)); else SerialBT.println("ERROR|SD_UNAVAILABLE");
  } else {
    SerialBT.println("ERROR|UNKNOWN_COMMAND");
  }
}

void pollBluetooth() {
  static String command;
  while (SerialBT.available()) {
    char c = (char)SerialBT.read();
    if (c == '\n') {
      command.trim();
      if (command.length()) handleBluetoothCommand(command);
      command = "";
    } else if (c != '\r' && command.length() < 100) command += c;
  }
}

// -------------------------- USB card registration ------------------------
void writeCardFromSerial(const String &line) {
  String values[7];
  int valueCount = 0;
  int start = 0;
  for (int i = 0; i <= line.length(); ++i) {
    if (i == line.length() || line[i] == '|') {
      if (valueCount < 7) values[valueCount] = line.substring(start, i);
      ++valueCount;
      start = i + 1;
    }
  }
  if ((valueCount != 6 && valueCount != 7) || values[0] != "WRITE") {
    Serial.println(F("Usage: WRITE|USN|Name|Department|Year|VisitorType[|Section]"));
    return;
  }
  if (valueCount == 7) {
    values[6].trim();
    values[6].toUpperCase();
    if (!validSection(values[6])) {
      Serial.println(F("Section must be 1-8 letters, digits, hyphens or underscores."));
      return;
    }
  }
  if (!safeField(values[1], 16) || !safeField(values[2], 24) ||
      !safeField(values[3], 12) || !safeField(values[4], 4) ||
      !safeField(values[5], 12)) {
    Serial.println(F("Invalid field: check lengths and avoid | or newlines."));
    return;
  }
  Serial.println(F("Hold a writable NFC sticker (Type 2 / NTAG213) on the reader within 10 seconds..."));
  if (!waitForCard(10000)) {
    Serial.println(F("No card detected."));
    return;
  }
  VisitorCard record{};
  memcpy(record.magic, "LIBR", 4);
  record.version = valueCount == 7 ? 2 : 1;
  values[6].toCharArray(record.section, sizeof(record.section));
  values[1].toCharArray(record.usn, sizeof(record.usn));
  values[2].toCharArray(record.name, sizeof(record.name));
  values[3].toCharArray(record.department, sizeof(record.department));
  values[4].toCharArray(record.year, sizeof(record.year));
  values[5].toCharArray(record.visitorType, sizeof(record.visitorType));
  bool ok = writeVisitorCard(record);
  finishCardSession();
  Serial.println(ok ? F("Card registration successful.") : F("Card write failed. Check it is a writable Type 2 sticker (not read-only)."));
}

void pollUsbSerial() {
  static String line;
  while (Serial.available()) {
    char c = (char)Serial.read();
    if (c == '\n') {
      line.trim();
      if (line.startsWith("WRITE|")) writeCardFromSerial(line);
      else if (line == "CLOCK READ") reportClock(Serial);
      else if (line == "CLOCK?") Serial.println(F("LibraryRegister-ESP32|RTC|1"));
      else if (line == "LIVE ON" || line == "LIVE OFF") {
        liveClock = line == "LIVE ON";
        previousTick = millis();
        if (liveClock) printClock();
        else Serial.println(F("Live clock off."));
      }
      else if (line == "TIME") printClock();
      else if (line.startsWith("TIME|")) applyClockCommand(line, false);
      else if (line == "STATUS") {
        printClock();
        Serial.printf("SD=%s RTC=%s Bluetooth=%s\n", sdReady ? "OK" : "FAIL", rtcReady ? "OK" : "FAIL", "LibraryRegister-ESP32");
      }
      line = "";
    } else if (c != '\r' && line.length() < 120) line += c;
  }
}

// ------------------------------- Main loop --------------------------------
void scanForVisitor() {
  if (!rfid.PICC_IsNewCardPresent() || !rfid.PICC_ReadCardSerial()) return;
  if (!canLogCard()) {
    finishCardSession();
    return;
  }

  VisitorCard visitor{};
  bool valid = readVisitorCard(visitor);
  if (!valid) {
    Serial.print(F("Unknown/invalid card. UID="));
    Serial.println(cardUidString());
    finishCardSession();
    return;
  }

  Serial.print(F("Visitor: "));
  Serial.print(visitor.name);
  Serial.print(F(" | USN: "));
  Serial.println(visitor.usn);
  // Start the cooldown only if the visit was saved, so a failed write
  // (e.g. SD error) lets the visitor tap again right away.
  if (recordVisit(visitor)) rememberCard();
  finishCardSession();
}

void setup() {
  Serial.begin(115200);
  delay(500);
  Serial.println();
  Serial.println(F("Library Register ESP32 starting..."));
  Serial.print("Build date: ");
  Serial.println(__DATE__);

  Serial.print("Build time: ");
  Serial.println(__TIME__);

  SPI.begin(18, 19, 23);
  sdSPI.begin(14, 27, 13, SD_CS_PIN);
  pinMode(RFID_SS_PIN, OUTPUT);
  pinMode(SD_CS_PIN, OUTPUT);
  digitalWrite(RFID_SS_PIN, HIGH);
  digitalWrite(SD_CS_PIN, HIGH);
  pinMode(STATUS_LED, OUTPUT);
  digitalWrite(STATUS_LED, !LED_ON);
  Wire.begin(I2C_SDA_PIN, I2C_SCL_PIN);
  startClock();

  sdReady = SD.begin(SD_CS_PIN, sdSPI);
  Serial.println(sdReady ? F("microSD ready.") : F("WARNING: microSD initialisation failed."));
  if (sdReady && !restoreInterruptedFiles()) {
    Serial.println(F("Could not restore all daily CSV backups."));
  }

  rfid.PCD_Init();
  delay(4);
  Serial.println(F("RC522 version check:"));
  rfid.PCD_DumpVersionToSerial();
  Serial.println(F("RC522 initialised."));

  if (SerialBT.begin(DEVICE_NAME)) Serial.println(F("Bluetooth Classic ready: LibraryRegister-ESP32"));
  else Serial.println(F("WARNING: Bluetooth start failed."));

  Serial.println(F("USB clock: LIVE OFF hides ticks, LIVE ON resumes. TIME reads the clock."));
  if (rtcReady && sdReady) Serial.println(F("Ready. Scan a registered NFC card."));
  else Serial.println(F("Logging paused. Send STATUS for details."));
  Serial.println(F("Register card over USB Serial: WRITE|USN|Name|Department|Year|VisitorType[|Section]"));
}

void loop() {
  pollUsbSerial();
  pollBluetooth();
  scanForVisitor();
  pollLiveClock();
  updateSuccessLED();
  delay(10);
}
