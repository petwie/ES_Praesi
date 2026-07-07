const pptxgen = require("pptxgenjs");
const path = require("path");
// ---------- Palette ----------
const INK    = "0E2233"; // deep slate-navy (dark bg)
const INK2   = "13314A"; // slightly lighter navy
const TEAL   = "14B8A6"; // primary accent
const TEALD  = "0F766E"; // deep teal
const AMBER  = "F59E0B"; // human/AI highlight accent
const GREEN  = "16A34A"; // fulfilled status
const RED    = "DC2626"; // open status
const SLATE  = "334155"; // body text
const MUTED  = "64748B"; // captions
const LIGHT  = "FFFFFF";
const CARD   = "F1F5F9"; // card tint
const CARD2  = "E8F2F1"; // teal-tinted card

const FH = "Cambria";    // header serif (safe)
const FB = "Calibri";    // body sans (safe)

let p = new pptxgen();
p.defineLayout({ name: "W", width: 13.333, height: 7.5 });
p.layout = "W";
p.author = "Laurenz Untiedt & Peter Wienken";
p.title  = "KI-gestützte Firmware-Entwicklung — Smart USB-PD Power Bank";

const W = 13.333, H = 7.5;
const shadow = () => ({ type: "outer", color: "000000", blur: 7, offset: 3, angle: 90, opacity: 0.12 });

// ---------- helpers ----------
function pageNum(s, n) {
  s.addText(String(n).padStart(2, "0"), { x: W-0.9, y: H-0.55, w: 0.6, h: 0.35, fontFace: FB, fontSize: 10, color: MUTED, align: "right" });
}
function tag(s, txt, x, y, col) {
  s.addText(txt.toUpperCase(), { x, y, w: 6, h: 0.3, fontFace: FB, fontSize: 11, bold: true, color: col || TEALD, charSpacing: 2, margin: 0 });
}
function header(s, kicker, title, speaker) {
  s.background = { color: LIGHT };
  tag(s, kicker, 0.7, 0.55, TEALD);
  s.addText(title, { x: 0.7, y: 0.85, w: 9.0, h: 0.9, fontFace: FH, fontSize: 30, bold: true, color: INK, margin: 0 });
  if (speaker) {
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: W-3.7, y: 0.62, w: 3.0, h: 0.5, fill: { color: CARD2 }, rectRadius: 0.1 });
    s.addText([{ text: "Vortrag:  ", options: { color: MUTED } }, { text: speaker, options: { bold: true, color: TEALD } }],
      { x: W-3.7, y: 0.62, w: 3.0, h: 0.5, fontFace: FB, fontSize: 11, align: "center", valign: "middle", margin: 0 });
  }
}
function divider(s, part, title, sub) {
  s.background = { color: INK };
  s.addShape(p.shapes.OVAL, { x: 0.7, y: 2.5, w: 0.32, h: 0.32, fill: { color: TEAL } });
  s.addText(part.toUpperCase(), { x: 1.15, y: 2.42, w: 8, h: 0.4, fontFace: FB, fontSize: 14, bold: true, color: TEAL, charSpacing: 3, margin: 0 });
  s.addText(title, { x: 0.7, y: 2.95, w: 11.8, h: 1.4, fontFace: FH, fontSize: 38, bold: true, color: LIGHT, margin: 0 });
  if (sub) s.addText(sub, { x: 0.72, y: 4.55, w: 11.0, h: 0.9, fontFace: FB, fontSize: 16, color: "9FB3C8", margin: 0 });
}
function chip(s, txt, x, y, col) {
  s.addShape(p.shapes.OVAL, { x, y, w: 0.55, h: 0.55, fill: { color: col || TEAL } });
  s.addText(txt, { x, y, w: 0.55, h: 0.55, fontFace: FB, fontSize: 18, bold: true, color: LIGHT, align: "center", valign: "middle", margin: 0 });
}
function placeholder(s, x, y, w, h, label) {
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w, h, fill: { color: CARD }, line: { color: "94A3B8", width: 1.25, dashType: "dash" }, rectRadius: 0.08 });
  s.addText([{ text: "BILD-PLATZHALTER\n", options: { bold: true, color: "64748B", fontSize: 13, breakLine: true } },
             { text: label, options: { color: "94A3B8", fontSize: 11 } }],
    { x: x+0.2, y, w: w-0.4, h, fontFace: FB, align: "center", valign: "middle", margin: 0 });
}
function card(s, x, y, w, h, tint) {
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w, h, fill: { color: tint || CARD }, rectRadius: 0.09, shadow: shadow() });
}

let n = 0;

// ===================== 1. TITLE
{
  let s = p.addSlide(); n++;
  s.background = { color: INK };
  s.addShape(p.shapes.OVAL, { x: 10.4, y: -2.2, w: 6.5, h: 6.5, fill: { color: INK2 } });
  s.addShape(p.shapes.OVAL, { x: 11.6, y: 3.7, w: 4.2, h: 4.2, fill: { color: TEALD, transparency: 55 } });
  tag(s, "Abschlusspräsentation · ESP · Team 4", 0.9, 1.15, TEAL);
  s.addText("Smart USB-PD Power Bank  ·  ESP32-C3", { x: 0.85, y: 1.7, w: 10.5, h: 2.3, fontFace: FH, fontSize: 52, bold: true, color: LIGHT, lineSpacingMultiple: 0.95, margin: 0 });
  s.addText("KI-unterstützte\nFirmware-Entwicklung", { x: 0.9, y: 4.25, w: 10, h: 0.5, fontFace: FB, fontSize: 20, color: TEAL, margin: 0 });
  s.addShape(p.shapes.LINE, { x: 0.92, y: 5.95, w: 4.2, h: 0, line: { color: TEALD, width: 1.5 } });
  s.addText([{ text: "Laurenz Untiedt", options: { bold: true, color: LIGHT } }, { text: "   ·   USB / PD, State Machine, BLE, OLED\n", options: { color: "9FB3C8", breakLine: true } },
             { text: "Peter Wienken", options: { bold: true, color: LIGHT } }, { text: "   ·   Power / Charger, Telemetry, Safety", options: { color: "9FB3C8" } }],
    { x: 0.9, y: 6.15, w: 11, h: 0.9, fontFace: FB, fontSize: 14, margin: 0 });
  s.addText("Modulleiter: Prof. Norbert Kellersohn  ·  TH Köln", { x: 0.9, y: H-0.55, w: 8, h: 0.35, fontFace: FB, fontSize: 11, color: MUTED, margin: 0 });
  s.addNotes("Einstieg: Produkt nennen (eigene USB-PD-Powerbank auf ESP32-C3) und Kernbotschaft: nicht der Code steht im Fokus, sondern die Vorgehensweise beim Arbeiten MIT der KI. [Datum/Ort ergänzen.]");
}

// ===================== 2. AGENDA
{
  let s = p.addSlide(); n++;
  header(s, "Überblick", "Ablauf der Präsentation", null);
  const items = [
    ["1", "System- & Softwarearchitektur", "Hardware-Stack, Supervisor-Firmware, portierter PD-Stack — kurz.", "Laurenz + Peter", TEAL],
    ["2", "Vorgehensweise: Arbeiten mit der KI", "Der Rahmen (AGENTS.md), Phasen-Workflow, Verifikation & Review.", "beide, nach Domäne", TEALD],
    ["3", "Fallbeispiel & Erkenntnisse", "Der 10-ms-Tick-Bug im PD-Sink-Spike — Mensch debuggt, KI codet.", "Laurenz", AMBER],
  ];
  let y = 1.95;
  items.forEach(([num, t, d, who, col]) => {
    card(s, 0.7, y, 11.9, 1.45);
    chip(s, num, 1.0, y+0.45, col);
    s.addText(t, { x: 1.85, y: y+0.22, w: 8.2, h: 0.5, fontFace: FH, fontSize: 20, bold: true, color: INK, margin: 0 });
    s.addText(d, { x: 1.85, y: y+0.72, w: 8.3, h: 0.55, fontFace: FB, fontSize: 13.5, color: SLATE, margin: 0 });
    s.addText(who, { x: 10.3, y: y+0.5, w: 2.15, h: 0.45, fontFace: FB, fontSize: 12, bold: true, italic: true, color: MUTED, align: "right", valign: "middle", margin: 0 });
    y += 1.65;
  });
  s.addText("Gesamtdauer 30 Min.  ·  jede:r stellt die eigene Domäne / Arbeitspakete vor (AGENTS.md §11).",
    { x: 0.7, y: H-0.7, w: 11, h: 0.4, fontFace: FB, fontSize: 12.5, italic: true, color: MUTED, margin: 0 });
  pageNum(s, n);
  s.addNotes("Kellersohn will je Person ~12 Min. eigene Arbeit; Methodik ist geteilt, wir splitten nach Domäne (Peter: Power/Charger/Safety, Laurenz: USB/PD/State/BLE). Architektur-Intro: Laurenz System, Peter Software.");
}

// ===================== 3. DIVIDER Teil 1
{
  let s = p.addSlide(); n++;
  divider(s, "Teil 1", "System- & Softwarearchitektur", "Kurzzusammenfassung — worauf die Firmware läuft und wie sie aufgebaut ist.");
  pageNum(s, n);
  s.addNotes("Übergang: erst das WAS (Architektur), dann das WIE (Vorgehen). Bewusst kurz halten.");
}

// ===================== 4. SYSTEMARCHITEKTUR
{
  let s = p.addSlide(); n++;
  header(s, "Teil 1 · Architektur", "Systemarchitektur — Hardware-Stack", "Laurenz");
  const hw = [
    ["ESP32-C3 WROOM", "MCU · Single-Core RISC-V · BLE (NimBLE)"],
    ["BQ25798 (TI)", "Buck-Boost-Charger + ADC · I²C"],
    ["FUSB302B (OnSemi)", "USB-C PD-PHY + CC-Analog · I²C"],
    ["OLED (SSD13xx)", "Display · selber I²C-Bus"],
    ["4S1P Li-Ion + BMS", "Energie · Zellschutz OV/UV/OC/OT in HW"],
  ];
  let y = 1.95;
  hw.forEach(([t, d], i) => {
    card(s, 0.7, y, 6.55, 0.82, i % 2 ? CARD : CARD2);
    s.addText(t, { x: 0.95, y: y+0.11, w: 6.1, h: 0.35, fontFace: FB, fontSize: 15, bold: true, color: INK, margin: 0 });
    s.addText(d, { x: 0.95, y: y+0.44, w: 6.1, h: 0.32, fontFace: FB, fontSize: 12, color: SLATE, margin: 0 });
    y += 0.95;
  });
  placeholder(s, 7.55, 1.95, 5.05, 3.6, "Blockschaltbild System / eigene Platine\n(ESP32-C3 · gemeinsamer I²C-Bus · Charger · PD-PHY · Pack)");
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 7.55, y: 5.75, w: 5.05, h: 1.0, fill: { color: INK }, rectRadius: 0.08 });
  s.addText([{ text: "Ein I²C-Controller für alle drei Geräte  ·  ", options: { color: LIGHT } },
             { text: "Zugriff nur über i2c_bus_mutex", options: { bold: true, color: TEAL } }],
    { x: 7.75, y: 5.75, w: 4.65, h: 1.0, fontFace: FB, fontSize: 13, valign: "middle", margin: 0 });
  pageNum(s, n);
  s.addNotes("Kernaussage System: Sicherheit liegt in Hardware (BMS, Charger-Schutz), Firmware ist Supervisor. Drei I²C-Geräte teilen einen Bus -> Arbitrierung per Mutex. Blockschaltbild + Foto der eigenen Platine einfügen.");
}
// ===================== 6. EIGENE HARDWARE
{
  let s = p.addSlide(); n++;
  header(s, "Teil 1 · Architektur", "Unsere eigene Hardware", "Laurenz / Peter");
  placeholder(s, 0.7, 1.95, 7.1, 4.8, "Foto(s) der selbst gebauten Platine / des Aufbaus\n(Bestückung, Anschlüsse, Messaufbau)");
  card(s, 8.05, 1.95, 4.55, 4.8, CARD);
  s.addText("Selbst entworfen & aufgebaut", { x: 8.3, y: 2.2, w: 4.1, h: 0.5, fontFace: FH, fontSize: 18, bold: true, color: INK, margin: 0 });
  s.addText([
    { text: "Schaltung & Layout in Eigenarbeit", options: { bullet: true, breakLine: true } },
    { text: "Bestückung der Leistungs- und PD-Sektion", options: { bullet: true, breakLine: true } },
    { text: "Gemeinsamer I²C-Bus für Charger, PD-PHY, OLED", options: { bullet: true, breakLine: true } },
    { text: "Bring-up in Mini-Schritten auf echter Hardware", options: { bullet: true } },
  ], { x: 8.3, y: 2.85, w: 4.1, h: 3.6, fontFace: FB, fontSize: 13.5, color: SLATE, paraSpaceAfter: 10, margin: 0 });
  pageNum(s, n);
  s.addNotes("Prof-Wunsch: Hardware kurz zeigen, weil selbst gemacht. 1–2 Fotos, ggf. ein Detail. Live-Showcase läuft separat, nicht in der pptx.");
}

// ===================== 6b. HARDWARE STACKUP & LAYOUT
{
  let s = p.addSlide(); n++;
  header(s, "Teil 1 · Architektur", "Leiterplatte — Stackup & Layout", "Laurenz / Peter");
  placeholder(s, 0.7, 1.95, 4.15, 4.8, "PCB-Stackup\n(Lagenaufbau: Signal / GND / Power / Signal,\nKupfer- & Prepreg-Dicken, Materialangabe)");
  placeholder(s, 5.0, 1.95, 4.15, 4.8, "Layout-Screenshots\n(Top-/Bottom-Copper, Bestückungsplan)");
  card(s, 9.3, 1.95, 3.3, 4.8, CARD);
  s.addText("Designentscheidungen", { x: 9.55, y: 2.2, w: 2.85, h: 0.5, fontFace: FH, fontSize: 16, bold: true, color: INK, margin: 0 });
  s.addText([
    { text: "Lagenzahl & Aufbau", options: { bullet: true, bold: true, breakLine: true, color: INK } },
    { text: "[Anzahl Lagen ergänzen]", options: { breakLine: true, italic: true, color: MUTED, fontSize: 11 } },
    { text: "USB-Datenpaar", options: { bullet: true, bold: true, breakLine: true, color: INK } },
    { text: "[Impedanz / Routing ergänzen]", options: { breakLine: true, italic: true, color: MUTED, fontSize: 11 } },
    { text: "Leistungs-/Charger-Sektion", options: { bullet: true, bold: true, breakLine: true, color: INK } },
    { text: "[Kupferflächen, Thermik ergänzen]", options: { breakLine: true, italic: true, color: MUTED, fontSize: 11 } },
    { text: "Masse & Entkopplung", options: { bullet: true, bold: true, breakLine: true, color: INK } },
    { text: "[GND-Konzept ergänzen]", options: { italic: true, color: MUTED, fontSize: 11 } },
  ], { x: 9.55, y: 2.75, w: 2.85, h: 3.9, fontFace: FB, fontSize: 12.5, color: SLATE, paraSpaceAfter: 4, margin: 0 });
  pageNum(s, n);
  s.addNotes("Platzhalter für echte Board-Daten: Stackup (Lagenaufbau), Layout-Screens (Top/Bottom), Designpunkte. Bewusst KEINE erfundenen Zahlen — die eckigen Klammern mit euren realen Werten füllen (Lagenzahl, Impedanz der USB-Leitungen, Kupferflächen der Leistungssektion, GND-Konzept).");
}

// ===================== 5. SOFTWAREARCHITEKTUR
{
  let s = p.addSlide(); n++;
  header(s, "Teil 1 · Softwarearchitektur", "PD-Stack: portiert statt geschrieben", "Peter");
  const layers = [
    ["Applikation", "state_machine · power_management · telemetry · safety_supervisor · display_ui · ble_service", TEAL],
    ["PD-Host-Task (pd_policy)", "treibt den Tick tc→dpm→pe→prl→tc · empfängt FUSB302B INT_N · enthält keine PD-Logik", TEALD],
    ["Adapter-Ring (port/)", "einziger Plattform-Kontakt: I²C-Glue, Timer, Task-Notify, Board-Policy (PDOs)", "1C7293"],
    ["Vendored PD-Core (ec/)", "ChromiumOS-EC TCPMv2, read-only, near-verbatim — nicht handgepatcht", INK2],
  ];
  let y = 1.95;
  layers.forEach(([t, d, col]) => {
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 0.7, y, w: 7.4, h: 0.95, fill: { color: col }, rectRadius: 0.08 });
    s.addText(t, { x: 0.95, y: y+0.12, w: 7.0, h: 0.35, fontFace: FB, fontSize: 15, bold: true, color: LIGHT, margin: 0 });
    s.addText(d, { x: 0.95, y: y+0.47, w: 7.0, h: 0.42, fontFace: FB, fontSize: 11, color: "DCEAF0", margin: 0 });
    y += 1.08;
  });
  card(s, 8.35, 1.95, 4.25, 4.35, CARD2);
  s.addText("Grundprinzipien", { x: 8.6, y: 2.15, w: 3.8, h: 0.4, fontFace: FH, fontSize: 17, bold: true, color: INK, margin: 0 });
  s.addText([
    { text: "PD-Stack portieren, nicht schreiben", options: { bullet: true, bold: true, breakLine: true, color: INK } },
    { text: "keine esp_/FreeRTOS-Calls im Core", options: { bullet: true, breakLine: true, color: SLATE } },
    { text: "ESP-IDF + FreeRTOS · reines C", options: { bullet: true, breakLine: true, color: SLATE } },
    { text: "Treiber kapselt Chip — kein direkter I²C aus Tasks", options: { bullet: true, breakLine: true, color: SLATE } },
    { text: "Task-Kommunikation nur über Queues & Event-Groups", options: { bullet: true, color: SLATE } },
  ], { x: 8.6, y: 2.65, w: 3.8, h: 3.5, fontFace: FB, fontSize: 12.5, paraSpaceAfter: 8, margin: 0 });
  pageNum(s, n);
  s.addNotes("Kernaussage Software: Wir haben den PD-Stack NICHT selbst geschrieben, sondern TCPMv2 aus ChromiumOS-EC portiert und nur an definierten Nähten (Adapter-Ring) angebunden. Layer-Diagramm ggf. als Grafik ersetzen.");
}

// ===================== 5b. FREERTOS TASK-ARCHITEKTUR
{
  let s = p.addSlide(); n++;
  header(s, "Teil 1 · Architektur", "FreeRTOS-Task-Architektur", "Peter");
  s.addText("Single-Core-Scheduling, Prioritäten 1–10. Kommunikation nur über Queues & Event-Groups — nie über globale Variablen. Alle I²C-Zugriffe serialisiert über i2c_bus_mutex (Priority-Inheritance).",
    { x: 0.7, y: 1.72, w: 8.9, h: 0.75, fontFace: FB, fontSize: 12.5, color: SLATE, margin: 0 });
  const rows = [
    ["pd_policy", "8", "FUSB302B INT_N", TEAL],
    ["safety_supervisor", "7", "100 ms + Fault-IRQ", TEAL],
    ["state_machine", "6", "Event-Queue", TEAL],
    ["power_management", "5", "Kommandos", TEALD],
    ["telemetry", "4", "250 ms", TEALD],
    ["ble_service", "3", "NimBLE + on-change", TEALD],
    ["user_input", "3", "GPIO9-ISR (20 ms)", TEALD],
    ["display_ui", "2", "200 ms", "1C7293"],
    ["diagnostics", "1", "5 s + Fault", "1C7293"],
  ];
  const roleMap = {
    "pd_policy": "USB-PD-Stack: Pakete parsen, Caps, Request, PS_RDY; hält PD-Timings",
    "safety_supervisor": "BQ-Fault-Register & NTC lesen, Plausibilität, Safe-State auslösen",
    "state_machine": "Zentrale Policy Standby→Charge→Discharge→OTG→Fault",
    "power_management": "BQ25798 konfigurieren: Ladestrom/-spannung, OTG, enable/disable",
    "telemetry": "BQ-ADC lesen (VBUS/IBUS/VBAT/IBAT/TS/TDIE) → SystemState",
    "ble_service": "GATT-Server: Notify, Heartbeat 2 s, Config empfangen",
    "user_input": "Drucklänge nach IRQ, postet Short/Long-Events",
    "display_ui": "Rendert aus SystemState, skippt Tick bei PD_NEGOTIATING",
    "diagnostics": "Fehler-Ringpuffer in NVS, Diagnoseframes über BLE",
  };
  let ty = 2.55; const rh = 0.44;
  // header row
  s.addText("Task", { x: 0.7, y: ty, w: 2.6, h: rh, fontFace: FB, fontSize: 11.5, bold: true, color: MUTED, valign: "middle", margin: 0 });
  s.addText("Prio", { x: 3.35, y: ty, w: 0.7, h: rh, fontFace: FB, fontSize: 11.5, bold: true, color: MUTED, align: "center", valign: "middle", margin: 0 });
  s.addText("Auslösung", { x: 4.15, y: ty, w: 2.3, h: rh, fontFace: FB, fontSize: 11.5, bold: true, color: MUTED, valign: "middle", margin: 0 });
  s.addText("Aufgabe", { x: 6.55, y: ty, w: 6.1, h: rh, fontFace: FB, fontSize: 11.5, bold: true, color: MUTED, valign: "middle", margin: 0 });
  ty += rh + 0.05;
  rows.forEach(([task, prio, trig, col], i) => {
    if (i % 2 === 0) s.addShape(p.shapes.RECTANGLE, { x: 0.6, y: ty, w: 12.15, h: rh, fill: { color: CARD } });
    s.addShape(p.shapes.OVAL, { x: 3.4, y: ty+0.05, w: 0.34, h: 0.34, fill: { color: col } });
    s.addText(prio, { x: 3.4, y: ty+0.05, w: 0.34, h: 0.34, fontFace: FB, fontSize: 12, bold: true, color: LIGHT, align: "center", valign: "middle", margin: 0 });
    s.addText(task, { x: 0.75, y: ty, w: 2.6, h: rh, fontFace: "Consolas", fontSize: 12.5, bold: true, color: INK, valign: "middle", margin: 0 });
    s.addText(trig, { x: 4.15, y: ty, w: 2.35, h: rh, fontFace: FB, fontSize: 11, color: SLATE, valign: "middle", margin: 0 });
    s.addText(roleMap[task], { x: 6.55, y: ty, w: 6.1, h: rh, fontFace: FB, fontSize: 10.5, color: SLATE, valign: "middle", margin: 0 });
    ty += rh;
  });
  pageNum(s, n);
  s.addNotes("Peters Kernthema. Betonen: 9 Tasks nach Priorität, IPC ausschließlich über Queues (state_event_q, pm_cmd_q) und Event-Groups (safety_event_group, display_event_group), shared SystemState nur mutex-geschützt. TWDT auf pd_policy, state_machine, safety_supervisor. Prioritäten spiegeln Echtzeit-Kritikalität: PD-Timing (8) vor Safety (7) vor Policy (6).");
}

// ===================== 5c. STATE MACHINE
{
  let s = p.addSlide(); n++;
  header(s, "Teil 1 · Architektur", "Zentrale State Machine", "Peter");

  const stateBox = (label, x, y, w, col, txtcol = LIGHT, h = 0.56) => {
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w, h, fill: { color: col }, rectRadius: 0.08, shadow: shadow() });
    s.addText(label, { x, y, w, h, fontFace: "Consolas", fontSize: 9.5, bold: true, color: txtcol, align: "center", valign: "middle", margin: 0 });
  };

  const ln = (x, y, w, h, end = false) =>
    s.addShape(p.shapes.LINE, { x, y, w, h, line: { color: "94A3B8", width: 1.1, endArrowType: end ? "triangle" : undefined } });

  const edgeLabel = (txt, x, y, w = 1.8) =>
    s.addText(txt, { x, y, w, h: 0.18, fontFace: "Consolas", fontSize: 5.8, italic: true, color: MUTED, align: "center", margin: 0 });

  s.addText("Transition Policy: Events rein, nächster Zustand raus. FAULT_RAISED hat globale Priorität.",
    { x: 0.62, y: 1.36, w: 8.6, h: 0.32, fontFace: FB, fontSize: 10.5, color: SLATE, margin: 0 });

  // Zustände
  stateBox("BOOT", 0.40, 2.55, 1.25, INK2);
  stateBox("STANDBY", 2.10, 2.55, 1.55, TEALD);
  stateBox("NEGOTIATION", 4.10, 2.55, 2.00, TEAL);
  stateBox("CHARGING", 6.85, 2.05, 1.75, TEAL);
  stateBox("OTG", 6.85, 3.05, 1.75, TEAL);
  stateBox("SLEEP_PREPARE", 2.10, 3.78, 1.55, "1C7293");

  // Hauptfluss
  ln(1.65, 2.83, 0.45, 0, true); edgeLabel("BOOT_DONE", 1.50, 2.58, 0.9);
  ln(3.65, 2.83, 0.45, 0, true); edgeLabel("USB_ATTACHED", 3.45, 2.58, 1.2);

  // Negotiation-Verzweigung
  ln(6.10, 2.83, 0.40, 0);
  ln(6.50, 2.83, 0, -0.50);
  ln(6.50, 2.83, 0, 0.50);
  ln(6.50, 2.33, 0.35, 0, true); edgeLabel("PD_SINK_CONTRACT_READY", 5.85, 2.05, 1.95);
  ln(6.50, 3.33, 0.35, 0, true); edgeLabel("PD_SOURCE_CONTRACT_READY", 5.85, 3.37, 1.95);

  // Sleep
  ln(3.18, 3.11, 0, 0.67, true); edgeLabel("IDLE_TIMEOUT", 3.25, 3.34, 1.1);
  ln(2.62, 3.78, 0, -0.67, true); edgeLabel("USER_SHORT/LONG", 1.95, 3.35, 1.2);

  // Rückführungen zu Standby
  ln(8.60, 2.33, 0.25, 0, true);
  ln(8.85, 2.33, 0, -0.60);
  ln(8.85, 1.73, -6.00, 0);
  ln(2.85, 1.73, 0, 0.82, true);
  edgeLabel("CHARGE_COMPLETE / USB_DETACHED", 4.55, 1.48, 2.7);

  ln(8.60, 3.33, 0.25, 0, true);
  ln(8.85, 3.33, 0, 0.55);
  ln(8.85, 3.88, -6.00, 0);
  ln(2.85, 3.88, 0, -0.77, true);
  edgeLabel("OUTPUT_IDLE_TIMEOUT / USB_DETACHED", 4.45, 4.02, 3.1);

  edgeLabel("NEGOTIATION_FAILED / USB_DETACHED → STANDBY", 4.00, 2.95, 2.9);

  // FAULT-Bereich
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 0.40, y: 4.78, w: 8.45, h: 0.92, fill: { color: "FEF3E2" }, rectRadius: 0.08 });
  stateBox("FAULT", 0.65, 5.02, 1.45, AMBER, LIGHT, 0.45);
  s.addText("FAULT_RAISED: aus jedem Zustand → FAULT / Safe-State. FAULT_CLEARED → STANDBY.",
    { x: 2.35, y: 4.93, w: 6.2, h: 0.55, fontFace: FB, fontSize: 9.4, bold: true, color: "9A3412", valign: "middle", margin: 0 });

  // Kompakte Event-Tabelle rechts
  const rows = [
    ["BOOT_DONE", "BOOT→STANDBY"],
    ["USB_ATTACHED", "STANDBY/SLEEP→NEG."],
    ["USB_DETACHED", "NEG./CHG/OTG/SLEEP→STBY"],
    ["PD_SINK_READY", "NEG.→CHARGING"],
    ["PD_SOURCE_READY", "NEG.→OTG"],
    ["PD_NEG_FAILED", "NEG.→STANDBY"],
    ["CHARGE_COMPLETE", "CHARGING→STANDBY"],
    ["OUTPUT_IDLE_TIMEOUT", "OTG→STANDBY"],
    ["IDLE_TIMEOUT", "STANDBY→SLEEP"],
    ["USER_SHORT/LONG", "SLEEP→STANDBY"],
    ["FAULT_RAISED", "ANY→FAULT"],
    ["FAULT_CLEARED", "FAULT→STANDBY"]
  ];

  const tx = 9.25, ty = 1.55, rh = 0.29;
  s.addText("Event-Tabelle", { x: tx, y: 1.18, w: 3.25, h: 0.25, fontFace: FB, fontSize: 11, bold: true, color: INK2, margin: 0 });

  s.addText("Event", { x: tx, y: ty, w: 1.55, h: rh, fontFace: FB, fontSize: 7.5, bold: true, color: LIGHT, fill: { color: INK2 }, margin: 0.03 });
  s.addText("Übergang", { x: tx + 1.55, y: ty, w: 2.0, h: rh, fontFace: FB, fontSize: 7.5, bold: true, color: LIGHT, fill: { color: INK2 }, margin: 0.03 });

  rows.forEach((r, i) => {
    const y = ty + rh * (i + 1), fill = i % 2 ? "F8FAFC" : "EEF6F5";
    s.addText(r[0], { x: tx, y, w: 1.55, h: rh, fontFace: "Consolas", fontSize: 5.8, color: SLATE, fill: { color: fill }, margin: 0.03 });
    s.addText(r[1], { x: tx + 1.55, y, w: 2.0, h: rh, fontFace: "Consolas", fontSize: 5.8, color: SLATE, fill: { color: fill }, margin: 0.03 });
  });

  s.addText("Alle nicht definierten Event/Zustand-Kombinationen bleiben im aktuellen Zustand.",
    { x: 9.25, y: 5.35, w: 3.55, h: 0.45, fontFace: FB, fontSize: 7.8, color: MUTED, margin: 0 });

  pageNum(s, n);
}

// ===================== 5d. EVENT-HERKUNFT
{
  let s = p.addSlide(); n++;
  header(s, "Teil 1 · Architektur", "Welche Tasks rufen welche Events auf?", "Peter");
  s.addText("Die State Machine selbst pollt keine Hardware. Andere Tasks verdichten IRQs, Messwerte und Nutzeraktionen zu Events und posten sie in die zentrale state_event_q.",
    { x: 0.7, y: 1.42, w: 11.8, h: 0.45, fontFace: FB, fontSize: 11.5, color: SLATE, margin: 0 });

  const qx = 5.05, qy = 3.02, qw = 2.55, qh = 0.72;
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: qx, y: qy, w: qw, h: qh, fill: { color: INK2 }, rectRadius: 0.08, shadow: shadow() });
  s.addText("state_event_q", { x: qx, y: qy + 0.1, w: qw, h: 0.24, fontFace: "Consolas", fontSize: 12, bold: true, color: LIGHT, align: "center", margin: 0 });
  s.addText("Eingang der state_machine", { x: qx, y: qy + 0.38, w: qw, h: 0.2, fontFace: FB, fontSize: 8.5, color: "CFE8EA", align: "center", margin: 0 });

  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 8.42, y: 2.82, w: 3.18, h: 1.1, fill: { color: TEALD }, rectRadius: 0.08, shadow: shadow() });
  s.addText("state_machine", { x: 8.42, y: 3.02, w: 3.18, h: 0.28, fontFace: "Consolas", fontSize: 13, bold: true, color: LIGHT, align: "center", margin: 0 });
  s.addText("Transition Policy", { x: 8.42, y: 3.34, w: 3.18, h: 0.23, fontFace: FB, fontSize: 9, color: "DCEAF0", align: "center", margin: 0 });
  s.addShape(p.shapes.LINE, { x: qx + qw, y: qy + qh / 2, w: 0.82, h: 0, line: { color: "94A3B8", width: 1.25, endArrowType: "triangle" } });

  const eventBox = (task, detail, events, x, y, w, h, col) => {
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w, h, fill: { color: "F8FAFC" }, line: { color: "D7E3EA", width: 0.8 }, rectRadius: 0.08, shadow: shadow() });
    s.addShape(p.shapes.RECTANGLE, { x, y, w, h: 0.35, fill: { color: col } });
    s.addText(task, { x: x + 0.15, y: y + 0.07, w: w - 0.3, h: 0.18, fontFace: "Consolas", fontSize: 8.4, bold: true, color: LIGHT, margin: 0 });
    s.addText(detail, { x: x + 0.15, y: y + 0.45, w: w - 0.3, h: 0.23, fontFace: FB, fontSize: 7.4, color: MUTED, margin: 0 });
    s.addText(events, { x: x + 0.15, y: y + 0.78, w: w - 0.3, h: h - 0.88, fontFace: "Consolas", fontSize: 7.2, color: SLATE, fit: "shrink", breakLine: false, margin: 0 });
    s.addShape(p.shapes.LINE, { x: x + w, y: y + h / 2, w: qx - (x + w), h: (qy + qh / 2) - (y + h / 2), line: { color: "94A3B8", width: 0.9, endArrowType: "triangle" } });
  };

  eventBox("pd_policy", "FUSB302B INT_N, PD-Stack-Ergebnis",
    "USB_ATTACHED\nUSB_DETACHED\nPD_SINK_CONTRACT_READY\nPD_SOURCE_CONTRACT_READY\nNEGOTIATION_FAILED",
    0.70, 2.05, 3.35, 1.68, TEAL);

  eventBox("safety_supervisor", "BQ-Fault-IRQ + 100-ms-Checks",
    "FAULT_RAISED\nFAULT_CLEARED",
    0.70, 4.10, 3.35, 1.22, AMBER);

  eventBox("telemetry", "ADC-Werte + Energie-/Lastlogik",
    "CHARGE_COMPLETE\nOUTPUT_IDLE_TIMEOUT\nIDLE_TIMEOUT",
    0.70, 5.72, 3.35, 1.05, "1C7293");

  eventBox("user_input", "GPIO9-ISR, entprellte Drucklaenge",
    "USER_SHORT\nUSER_LONG",
    8.92, 1.58, 3.65, 1.05, TEALD);

  eventBox("main / boot", "Initialisierung abgeschlossen",
    "BOOT_DONE",
    8.92, 4.42, 3.65, 0.9, INK2);

  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 4.86, y: 4.34, w: 3.0, h: 1.17, fill: { color: CARD2 }, rectRadius: 0.08 });
  s.addText("Wichtig", { x: 5.08, y: 4.52, w: 2.6, h: 0.25, fontFace: FH, fontSize: 13, bold: true, color: INK, margin: 0 });
  s.addText("power_management, display_ui, ble_service und diagnostics konsumieren Kommandos bzw. SystemState. Sie treiben die Policy nicht direkt.",
    { x: 5.08, y: 4.88, w: 2.6, h: 0.42, fontFace: FB, fontSize: 7.8, color: SLATE, fit: "shrink", margin: 0 });

  pageNum(s, n);
  s.addNotes("Direkt nach der State-Machine zeigen: Nicht jede Task darf Zustandswechsel auslösen. Quellen sind pd_policy, safety_supervisor, telemetry, user_input und Boot-Code. power_management bekommt nur Kommandos von state_machine; display_ui/BLE lesen bzw. notifizieren aus SystemState.");
}

// ===================== 6c. PFLICHTENHEFT-STATUS
{
  let s = p.addSlide(); n++;
  header(s, "Teil 1 · Abgleich", "Pflichtenheft — was ist erfüllt?", "Laurenz / Peter");
  s.addText("Abgleich gegen Pflichtenheft v0.2: MUSS-Anforderungen sind abnahmerelevant; SOLL/KANN werden als Prototypenstand eingeordnet.",
    { x: 0.7, y: 1.68, w: 11.8, h: 0.38, fontFace: FB, fontSize: 12.2, color: SLATE, margin: 0 });

  const statusPill = (txt, x, y, col) => {
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 1.15, h: 0.36, fill: { color: col }, rectRadius: 0.08 });
    s.addText(txt, { x, y: y+0.02, w: 1.15, h: 0.28, fontFace: FB, fontSize: 9.4, bold: true, color: LIGHT, align: "center", valign: "middle", margin: 0 });
  };
  const reqRow = (x, y, id, title, detail, col) => {
    s.addShape(p.shapes.OVAL, { x, y: y+0.02, w: 0.34, h: 0.34, fill: { color: col } });
    s.addText(id, { x: x+0.44, y: y-0.01, w: 0.86, h: 0.22, fontFace: FB, fontSize: 9.6, bold: true, color: col, margin: 0 });
    s.addText(title, { x: x+1.05, y: y-0.02, w: 4.35, h: 0.22, fontFace: FB, fontSize: 10.4, bold: true, color: INK, margin: 0, fit: "shrink" });
    s.addText(detail, { x: x+0.44, y: y+0.22, w: 4.95, h: 0.36, fontFace: FB, fontSize: 8.8, color: SLATE, margin: 0, fit: "shrink" });
  };

  card(s, 0.7, 2.22, 5.9, 3.9, CARD2);
  statusPill("ERFUELLT", 1.0, 2.45, GREEN);
  s.addText("Umgesetzt / demonstrierbar", { x: 2.3, y: 2.42, w: 3.9, h: 0.38, fontFace: FH, fontSize: 17, bold: true, color: INK, margin: 0 });
  const done = [
    ["F1/F2", "USB-C als Lade-/Entladepfad", "Bidirektionaler Power-Pfad ueber BQ25798 und USB-C."],
    ["F4", "30-W-Ausgangsleistung", "30 W wurden erreicht; final im Messprotokoll dokumentieren."],
    ["F3/F6/F9", "USB-C-PD-Aushandlung", "FUSB302B + portierter TCPMv2-Stack; Profile werden per Policy freigegeben."],
    ["F7/F8", "Schutzlogik", "Safety-Supervisor, Fault-Auswertung, Temperatur-/Rueckstromschutz im Konzept."],
    ["F13", "Smartphone-Anbindung", "BLE-Service stellt Telemetrie und Statusdaten bereit."]
  ];
  done.forEach((r, i) => reqRow(1.0, 3.02 + i*0.56, r[0], r[1], r[2], GREEN));

  card(s, 6.9, 2.22, 5.7, 3.9, CARD);
  statusPill("OFFEN", 7.2, 2.45, RED);
  s.addText("In Arbeit / noch nachzuweisen", { x: 8.5, y: 2.42, w: 3.8, h: 0.38, fontFace: FH, fontSize: 17, bold: true, color: INK, margin: 0 });
  const open = [
    ["F10/F11", "OLED-Anzeige am Geraet", "Schnittstellen und Display-UI stehen; OLED ist noch nicht angeschlossen."],
    ["F5", "Notebook-Kapazitaet ~45 Wh", "Akkupack-Dimensionierung vorhanden; Laufzeitnachweis steht aus."],
    ["F12/F15", "Warnungen bei niedrigem Akku", "Schwellenwerte und Anzeige-/Warnverhalten muessen final parametriert werden."],
    ["F14", "Erweiterte Statistiken", "Wirkungsgrad, Restlaufzeit und Historie sind nachgelagert."],
    ["F16/NF9", "Drahtloses Firmware-Update", "Als Erweiterung vorgesehen, im Prototyp noch nicht umgesetzt."]
  ];
  open.forEach((r, i) => reqRow(7.2, 3.02 + i*0.56, r[0], r[1], r[2], i < 2 ? AMBER : RED));

  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 0.7, y: 6.35, w: 11.9, h: 0.52, fill: { color: INK }, rectRadius: 0.08 });
  s.addText("Abnahmefokus: Live-Demo fuer Laden/Entladen, PD-Verhandlung, Anzeige, Telemetrie und Sicherheitsreaktionen; offene Punkte transparent begruenden.",
    { x: 0.95, y: 6.48, w: 11.35, h: 0.24, fontFace: FB, fontSize: 10.7, bold: true, color: LIGHT, align: "center", margin: 0, fit: "shrink" });
  pageNum(s, n);
  s.addNotes("Diese Folie basiert auf dem Pflichtenheft Smart IoT Power Bank v0.2. Beim Vortrag klar trennen: umgesetzt bzw. demonstrierbar vs. noch nicht final nachgewiesen. F4/F5 sind besonders sensibel, weil MUSS: nicht behaupten, sondern mit Messung oder ehrlicher Einordnung belegen.");
}

// ===================== 7. DIVIDER Teil 2
{
  let s = p.addSlide(); n++;
  divider(s, "Teil 2", "Vorgehensweise: mit der KI arbeiten", "Wie wir Claude/Codex einen Rahmen geben, in dem sie Code erzeugen — über die Projektphasen.");
  pageNum(s, n);
  s.addNotes("Kellersohns Kern: nicht den Code beschreiben, sondern den ABLAUF der KI-gestützten Codeerzeugung über die Phasen. Ziel: den anderen Teams die Methode vermitteln.");
}

// ===================== 8. KERNIDEE
{
  let s = p.addSlide(); n++;
  header(s, "Teil 2 · Kernidee", "Wir geben der KI einen Rahmen", null);
  card(s, 0.7, 2.0, 5.75, 4.4, CARD);
  s.addText("„Schreib mir eine Powerbank-Firmware.\"", { x: 0.95, y: 2.25, w: 5.25, h: 0.7, fontFace: FH, fontSize: 16, bold: true, italic: true, color: "9A3412", margin: 0 });
  s.addText([
    { text: "ein Prompt, ganzer Treiber auf einmal", options: { bullet: true, breakLine: true } },
    { text: "erfundene Register-Werte, keine Prüfung", options: { bullet: true, breakLine: true } },
    { text: "niemand versteht den Code", options: { bullet: true, breakLine: true } },
    { text: "Output = Blackbox, nicht debugbar", options: { bullet: true } },
  ], { x: 0.95, y: 3.15, w: 5.25, h: 2.7, fontFace: FB, fontSize: 14, color: SLATE, paraSpaceAfter: 12, margin: 0 });
  s.addText("→ Arbeit ausgelagert", { x: 0.95, y: 5.95, w: 5.25, h: 0.35, fontFace: FB, fontSize: 13, bold: true, color: "9A3412", margin: 0 });
  card(s, 6.85, 2.0, 5.75, 4.4, CARD2);
  s.addText("Rahmen + Phasen + Verifikation", { x: 7.1, y: 2.25, w: 5.25, h: 0.7, fontFace: FH, fontSize: 16, bold: true, color: TEALD, margin: 0 });
  s.addText([
    { text: "Vertrag (AGENTS.md): Regeln, Fakten, Grenzen", options: { bullet: true, breakLine: true } },
    { text: "Phasen-Workflow: erst planen, dann Code", options: { bullet: true, breakLine: true } },
    { text: "Register-Werte gegen Datenblatt verifiziert", options: { bullet: true, breakLine: true } },
    { text: "Review: „Verstehen vor Übernehmen\"", options: { bullet: true } },
  ], { x: 7.1, y: 3.15, w: 5.25, h: 2.7, fontFace: FB, fontSize: 14, color: SLATE, paraSpaceAfter: 12, margin: 0 });
  s.addText("→ mit der KI gearbeitet, Kontrolle bleibt bei uns", { x: 7.1, y: 5.95, w: 5.25, h: 0.35, fontFace: FB, fontSize: 13, bold: true, color: TEALD, margin: 0 });
  pageNum(s, n);
  s.addNotes("These der gesamten Präsentation. Der Kontrast ist die Botschaft für die anderen Teams: KI ist Werkzeug in einem Rahmen, nicht Ersatz-Entwickler.");
}

// ===================== 9. AGENTS.md
{
  let s = p.addSlide(); n++;
  header(s, "Teil 2 · Der Rahmen", "AGENTS.md — der Vertrag", null);
  s.addText("Eine einzige Datei, die beide KI-CLIs bei jeder Session automatisch laden. Sie definiert, WIE gearbeitet wird — das WAS liegt verlinkt in docs/.",
    { x: 0.7, y: 1.8, w: 11.9, h: 0.6, fontFace: FB, fontSize: 15, color: SLATE, margin: 0 });
  const blocks = [
    ["Hardware & Fakten", "Chip-Rollen, ein I²C-Bus, BQ25792↔25798-Deltas prüfen"],
    ["Konventionen", "snake_case, Doxygen, keine Magic Numbers, esp_err_t prüfen"],
    ["PD-Regel (fix)", "TCPMv2 portieren, Core read-only, Plattform nur im Adapter-Ring"],
    ["Verifikation", "nie Register raten — Datenblatt-Seite oder registers/*.md zitieren"],
    ["Git & Review", "Feature-Branch, Conventional Commits, MR vom Partner reviewt"],
    ["Harte Grenzen", "kein OTA, kein C++, kein I²C am Mutex vorbei"],
  ];
  let x = 0.7, y = 2.6;
  blocks.forEach(([t, d], i) => {
    card(s, x, y, 3.83, 1.8, i % 2 ? CARD : CARD2);
    s.addShape(p.shapes.OVAL, { x: x+0.25, y: y+0.27, w: 0.28, h: 0.28, fill: { color: TEAL } });
    s.addText(t, { x: x+0.65, y: y+0.2, w: 3.0, h: 0.55, fontFace: FB, fontSize: 14, bold: true, color: INK, valign: "middle", margin: 0 });
    s.addText(d, { x: x+0.25, y: y+0.82, w: 3.35, h: 0.85, fontFace: FB, fontSize: 12, color: SLATE, margin: 0 });
    x += 4.03; if ((i + 1) % 3 === 0) { x = 0.7; y += 1.98; }
  });
  pageNum(s, n);
  s.addNotes("AGENTS.md ist unser Alleinstellungsmerkmal. CLAUDE.md ist nur Import-Brücke darauf. Beide Entwickler (Claude Code + Codex) bekommen identisches KI-Verhalten. Zitat aus der Datei zeigen, wenn Zeit.");
}

// ===================== 10. Phasen-Workflow
{
  let s = p.addSlide(); n++;
  header(s, "Teil 2 · Ablauf", "Phasen-Workflow 0–7", null);
  s.addText("Das Schwierigste zuerst entrisken: der PD-Stack kommt gleich nach dem HAL, nicht am Ende. Jede Phase wird erst kurz vorher detailliert.",
    { x: 0.7, y: 1.78, w: 11.9, h: 0.6, fontFace: FB, fontSize: 14.5, color: SLATE, margin: 0 });
  const phases = [
    ["0", "Toolchain, Skelett, Build"],
    ["1", "HAL: I²C, GPIO, Logging"],
    ["2", "FUSB302 + PD-Core + Sink-Spike  —  Go/No-Go-Gate"],
    ["3", "BQ25798-Treiber (Register, ADC)"],
    ["4", "Task-Architektur + State Machine"],
    ["5", "PD-Source + OTG"],
    ["6", "OLED-UI + BLE"],
    ["7", "Safety, Sleep, Hardening"],
  ];
  let y = 2.55;
  phases.forEach(([num, t], i) => {
    const col = i === 2 ? AMBER : (i < 5 ? TEAL : TEALD);
    card(s, 0.7, y, 11.9, 0.52, i === 2 ? "FEF3E2" : (i % 2 ? CARD : LIGHT));
    s.addShape(p.shapes.OVAL, { x: 0.9, y: y+0.09, w: 0.34, h: 0.34, fill: { color: col } });
    s.addText(num, { x: 0.9, y: y+0.09, w: 0.34, h: 0.34, fontFace: FB, fontSize: 13, bold: true, color: LIGHT, align: "center", valign: "middle", margin: 0 });
    s.addText(t, { x: 1.45, y: y, w: 11, h: 0.52, fontFace: FB, fontSize: 14, bold: i === 2, color: i === 2 ? "9A3412" : SLATE, valign: "middle", margin: 0 });
    y += 0.58;
  });
  pageNum(s, n);
  s.addNotes("Betonen: Phase 2 (Sink-Spike) war das Go/No-Go-Gate — wenn das Portieren scheitert, wird hier umgeplant. Es hat funktioniert. 'Sink before source' als Leitprinzip.");
}

// ===================== 11. Arbeitsweise pro Phase
{
  let s = p.addSlide(); n++;
  header(s, "Teil 2 · Ablauf", "Arbeitsweise pro Phase", null);
  const steps = [
    ["A", "/phase-start n", "KI erklärt die Phase, stellt Rückfragen — schreibt zunächst KEINEN Code.", TEAL],
    ["B", "Logik zuerst", "Nicht-triviale Module: 5–8 Bullet-Pseudocode; wir korrigieren auf Logik-Ebene, bevor C entsteht.", TEALD],
    ["C", "Tutor statt Vendor", "Socratic Mode bei harten Teilen (PD-State-Machine, Mutex); „velocity mode\" nur bei Deadline.", "1C7293"],
    ["D", "Inkrementell umsetzen", "Phase-Doc mit Akzeptanzkriterien → implementieren → Hardware-Bring-up in Mini-Schritten → MR.", AMBER],
  ];
  let y = 2.0;
  steps.forEach(([c, t, d, col]) => {
    card(s, 0.7, y, 11.9, 1.05);
    chip(s, c, 1.0, y+0.25, col);
    s.addText(t, { x: 1.85, y: y+0.18, w: 3.7, h: 0.7, fontFace: "Consolas", fontSize: 16, bold: true, color: INK, valign: "middle", margin: 0 });
    s.addText(d, { x: 5.6, y: y+0.12, w: 6.8, h: 0.85, fontFace: FB, fontSize: 13.5, color: SLATE, valign: "middle", margin: 0 });
    y += 1.2;
  });
  pageNum(s, n);
  s.addNotes("Kernpunkt: Die KI schreibt nicht sofort Code. Erst Verständnis angleichen ('bis wir sicher sind, dass wir dasselbe meinen'). Verhindert Übernahme von Blackbox-Code.");
}

// ===================== 11b. PROMPT-ABLAUF (BEISPIEL)
{
  let s = p.addSlide(); n++;
  header(s, "Teil 2 · Ablauf", "So sieht das konkret aus", null);
  s.addText("Vereinfachtes Beispiel", { x: W-3.4, y: 0.7, w: 2.7, h: 0.35, fontFace: FB, fontSize: 11.5, italic: true, bold: true, color: MUTED, align: "right", margin: 0 });
  // chat bubbles
  function bubble(side, y, h, who, txt, mono) {
    const wBox = 6.4;
    const x = side === "dev" ? W - 0.7 - wBox : 0.7;
    const fill = side === "dev" ? TEALD : CARD;
    const tcol = side === "dev" ? LIGHT : SLATE;
    const lcol = side === "dev" ? "CFF0EA" : TEALD;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: wBox, h, fill: { color: fill }, rectRadius: 0.09, shadow: shadow() });
    s.addText(who, { x: x+0.25, y: y+0.1, w: wBox-0.5, h: 0.28, fontFace: FB, fontSize: 10.5, bold: true, color: lcol, charSpacing: 1, margin: 0 });
    s.addText(txt, { x: x+0.25, y: y+0.36, w: wBox-0.5, h: h-0.46, fontFace: mono ? "Consolas" : FB, fontSize: mono ? 12.5 : 12.5, bold: !!mono, color: tcol, valign: "top", margin: 0 });
  }
  bubble("dev", 1.55, 0.62, "ENTWICKLER", "/phase-start 3   — BQ25798-Treiber", true);
  bubble("ki", 2.32, 1.02, "CLAUDE", "Bevor Code: Die BOM listet BQ25792, das Board hat BQ25798. Ich prüfe die Register-Deltas beider Datenblätter. Welche ADC-Kanäle zuerst — VBAT/IBAT?");
  bubble("dev", 3.5, 0.62, "ENTWICKLER", "Ja, Deltas prüfen. Erst VBAT & IBAT. Ladestrom konservativ.");
  bubble("ki", 4.27, 1.02, "CLAUDE", "Logik zuerst (noch kein C):  1) REG03.ICHG setzen  2) ADC-Mode enable  3) VBAT/IBAT lesen  4) Fault-Register prüfen.  Passt die Reihenfolge?");
  bubble("dev", 5.45, 0.62, "ENTWICKLER", "Logik ok — aber ICHG nach dem Schreiben zurücklesen und loggen.");
  bubble("ki", 6.22, 0.95, "CLAUDE", "C + Doxygen geschrieben. datasheet-verifier bestätigt REG03 gegen docs/registers/bq25798.md.  → MR an Peter zum Review.");
  pageNum(s, n);
  s.addNotes("Das ist DIE Folie für Kellersohns Auftrag: zeigt den Ablauf statt den Code. Beispiel angelehnt an Phase 3 (BQ25798). Betonen: (1) KI codet nicht sofort, sondern klärt Fakten & Reihenfolge, (2) Entwickler korrigiert auf Logik-Ebene (Read-back), (3) Verifikation + Review am Ende. Bewusst als vereinfachtes Beispiel markiert.");
}

// ===================== 12. Guardrails
{
  let s = p.addSlide(); n++;
  header(s, "Teil 2 · Kontrolle", "Guardrails gegen Halluzination", null);
  card(s, 0.7, 2.0, 5.9, 4.4, CARD2);
  s.addText("Regel: nie Register raten", { x: 0.95, y: 2.25, w: 5.4, h: 0.5, fontFace: FH, fontSize: 18, bold: true, color: TEALD, margin: 0 });
  s.addText([
    { text: "Jede Register-Adresse / jedes Bitfeld mit Quelle: Datenblatt-Seite oder docs/registers/*.md", options: { bullet: true, breakLine: true } },
    { text: "Wert nicht bestätigbar? → sagen und stoppen, keine plausible Zahl erfinden", options: { bullet: true, breakLine: true } },
    { text: "Register erst nach docs/registers/ extrahieren, dann verwenden", options: { bullet: true } },
  ], { x: 0.95, y: 2.9, w: 5.45, h: 3.3, fontFace: FB, fontSize: 14, color: SLATE, paraSpaceAfter: 14, margin: 0 });
  card(s, 6.95, 2.0, 5.65, 4.4, CARD);
  s.addText("datasheet-verifier", { x: 7.2, y: 2.25, w: 5.2, h: 0.5, fontFace: "Consolas", fontSize: 18, bold: true, color: INK, margin: 0 });
  s.addText([
    { text: "Subagent, läuft in Claude Code automatisch nach jeder Treiber-Änderung", options: { bullet: true, breakLine: true } },
    { text: "meldet halluzinierte oder nicht belegte Konstanten", options: { bullet: true, breakLine: true } },
    { text: "/register-check <chip> <reg> für gezielte Prüfung", options: { bullet: true, breakLine: true } },
    { text: "in Codex manuell via /prompts:datasheet-verifier", options: { bullet: true } },
  ], { x: 7.2, y: 2.9, w: 5.2, h: 3.3, fontFace: FB, fontSize: 13.5, color: SLATE, paraSpaceAfter: 12, margin: 0 });
  pageNum(s, n);
  s.addNotes("Bestes konkretes Beispiel für 'KI kontrollieren'. Bei Embedded ist ein falscher Register-Wert gefährlich (Ladeströme!). Deshalb harte Verifikationspflicht mit Zitat.");
}

// ===================== 12b. SAFETY-ENVELOPE
{
  let s = p.addSlide(); n++;
  header(s, "Teil 2 · Kontrolle", "Guardrails in Aktion: Safety-Envelope", "Peter");
  s.addText("Für den Charger klassifizieren wir jeden Register-Write nach Risiko — die KI darf „rote\" Register nie eigenmächtig lockern. Leitsatz: Hardware schützt, Firmware überwacht.",
    { x: 0.7, y: 1.72, w: 12.0, h: 0.6, fontFace: FB, fontSize: 13, color: SLATE, margin: 0 });
  const tiers = [
    ["RED", "990011", "Batterie-/Schutz-Envelope", "VREG, ICHG, CELL, Thermal/NTC, OTG — nie lockern; read-back & assert."],
    ["YELLOW", "D97706", "erlaubt, aber Wert prüfen", "Watchdog, HIZ, ADC-Enable, Timer — der Wert ist das Review-Ziel, nicht der Write."],
    ["GREEN", "0F766E", "die eigentliche Phase-3-Arbeit", "Input-Limits IINDPM/VINDPM ≤ PD-Contract; Telemetrie & Fault-Register lesen."],
  ];
  let y = 2.5;
  tiers.forEach(([lbl, col, t, d]) => {
    card(s, 0.7, y, 6.55, 1.2, CARD);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 0.95, y: y+0.28, w: 1.35, h: 0.62, fill: { color: col }, rectRadius: 0.08 });
    s.addText(lbl, { x: 0.95, y: y+0.28, w: 1.35, h: 0.62, fontFace: FB, fontSize: 12.5, bold: true, color: LIGHT, align: "center", valign: "middle", margin: 0 });
    s.addText(t, { x: 2.5, y: y+0.16, w: 4.6, h: 0.4, fontFace: FB, fontSize: 14, bold: true, color: INK, margin: 0 });
    s.addText(d, { x: 2.5, y: y+0.55, w: 4.65, h: 0.6, fontFace: FB, fontSize: 11.5, color: SLATE, margin: 0 });
    y += 1.35;
  });
  // recorded decision card
  card(s, 7.55, 2.5, 5.05, 4.05, CARD2);
  s.addText("Dokumentierte Entscheidung", { x: 7.8, y: 2.7, w: 4.6, h: 0.35, fontFace: FB, fontSize: 11.5, bold: true, color: TEALD, charSpacing: 1, margin: 0 });
  s.addText("REG03.ICHG  1000 → 2000 mA", { x: 7.8, y: 3.03, w: 4.6, h: 0.45, fontFace: "Consolas", fontSize: 16, bold: true, color: INK, margin: 0 });
  s.addText([
    { text: "Grund: ", options: { bold: true, color: INK } },
    { text: "30-W-Ziel; Headroom, damit das Input-Limit der bestimmende Hebel bleibt.", options: { color: SLATE, breakLine: true } },
    { text: "Guard: ", options: { bold: true, color: INK } },
    { text: "nach dem Schreiben zurückgelesen & geloggt (WARN bei Quantisierungs-Abweichung).", options: { color: SLATE, breakLine: true } },
    { text: "Kein Resistor-Clamp — ", options: { bold: true, color: "990011" } },
    { text: "einziger HW-Backstop ist der Pack-BMS-Überstrom.", options: { color: SLATE, breakLine: true } },
    { text: "Sign-off: ", options: { bold: true, color: INK } },
    { text: "absolute Pack-Grenze / C-Rate bleibt Peters Bench-Freigabe.", options: { color: SLATE } },
  ], { x: 7.8, y: 3.6, w: 4.6, h: 2.85, fontFace: FB, fontSize: 12.5, paraSpaceAfter: 9, margin: 0 });
  pageNum(s, n);
  s.addNotes("Peters Domäne, zugleich Beleg für die Verifikationsdisziplin. Kernaussage: nicht jeder Register-Write ist gleich — rote (Batterie/Schutz) werden nur read-back-and-assert behandelt, nie eigenmächtig erhöht. Die eine legitime aktive Erhöhung (ICHG 2000 mA fürs 30-W-Ziel) ist dokumentiert, zurückgelesen, geloggt und wartet auf Peters absolute Pack-Freigabe. Quelle: docs/architecture/bq25798-safety-envelope.md §2/§8.");
}

// ===================== 13. Testen & Bringup
{
  let s = p.addSlide(); n++;
  header(s, "Teil 2 · Kontrolle", "Testen & Hardware-Bring-up", null);
  card(s, 0.7, 2.0, 5.9, 4.4, CARD);
  s.addText("Host-Tests (Unity)", { x: 0.95, y: 2.25, w: 5.4, h: 0.5, fontFace: FH, fontSize: 18, bold: true, color: INK, margin: 0 });
  s.addText([
    { text: "reine Logik ohne Hardware: PD-State-Machine, SoC-Rechnung, Plausibilität, Fehlerklassen", options: { bullet: true, breakLine: true } },
    { text: "Änderung an PD-Core / Safety-Logik → Host-Test dazu", options: { bullet: true, breakLine: true } },
    { text: "Core muss host-testbar bleiben — sonst ist die Änderung falsch", options: { bullet: true } },
  ], { x: 0.95, y: 2.9, w: 5.45, h: 3.3, fontFace: FB, fontSize: 14, color: SLATE, paraSpaceAfter: 14, margin: 0 });
  card(s, 6.95, 2.0, 5.65, 4.4, CARD2);
  s.addText("Bring-up in Mini-Schritten", { x: 7.2, y: 2.25, w: 5.2, h: 0.5, fontFace: FH, fontSize: 18, bold: true, color: TEALD, margin: 0 });
  const micro = ["I²C-Scan", "ein Register lesen", "ein Register schreiben", "ADC-Wert lesen", "höhere Funktion"];
  let my = 2.9;
  micro.forEach((m, i) => {
    s.addShape(p.shapes.OVAL, { x: 7.2, y: my, w: 0.3, h: 0.3, fill: { color: i === micro.length-1 ? AMBER : TEAL } });
    s.addText(String(i+1), { x: 7.2, y: my, w: 0.3, h: 0.3, fontFace: FB, fontSize: 11, bold: true, color: LIGHT, align: "center", valign: "middle", margin: 0 });
    s.addText(m, { x: 7.65, y: my-0.03, w: 4.7, h: 0.36, fontFace: FB, fontSize: 14, color: SLATE, valign: "middle", margin: 0 });
    if (i < micro.length-1) s.addShape(p.shapes.LINE, { x: 7.35, y: my+0.3, w: 0, h: 0.32, line: { color: "94A3B8", width: 1 } });
    my += 0.62;
  });
  s.addText("Nie einen ganzen, ungetesteten Treiber auf einmal flashen.", { x: 7.2, y: my+0.05, w: 5.2, h: 0.5, fontFace: FB, fontSize: 12.5, italic: true, bold: true, color: TEALD, margin: 0 });
  pageNum(s, n);
  s.addNotes("Zwei Kontrollebenen: automatisierte Host-Tests für Logik, disziplinierter Mikroschritt-Bringup auf Hardware. Nach jedem Schritt auf echter Hardware prüfen.");
}

// ===================== 14. Review / zwei CLIs
{
  let s = p.addSlide(); n++;
  header(s, "Teil 2 · Kontrolle", "Verstehen vor Übernehmen", null);
  card(s, 0.7, 2.0, 7.2, 4.5, CARD2);
  s.addText("Der Mensch als Kontrollinstanz", { x: 0.95, y: 2.25, w: 6.7, h: 0.5, fontFace: FH, fontSize: 19, bold: true, color: TEALD, margin: 0 });
  s.addText([
    { text: "Jede Änderung landet über einen Merge Request — reviewt von der anderen Person.", options: { bullet: true, breakLine: true } },
    { text: "Der Reviewer muss den Code erklären können, bevor er genehmigt.", options: { bullet: true, breakLine: true } },
    { text: "Reviewer baut lokal (idf.py build) und lässt Host-Tests laufen — keine CI.", options: { bullet: true, breakLine: true } },
    { text: "Ein logischer Schritt pro Commit (erleichtert git bisect bei HW-Bugs).", options: { bullet: true, breakLine: true } },
    { text: "Sicherheitskritische Charger-Writes: explizites Sign-off der Power-Domäne.", options: { bullet: true } },
  ], { x: 0.95, y: 2.9, w: 6.75, h: 3.5, fontFace: FB, fontSize: 14, color: SLATE, paraSpaceAfter: 12, margin: 0 });
  card(s, 8.25, 2.0, 4.35, 4.5, INK);
  s.addText("Zwei CLIs, ein Vertrag", { x: 8.5, y: 2.25, w: 3.9, h: 0.5, fontFace: FH, fontSize: 17, bold: true, color: LIGHT, margin: 0 });
  s.addText([
    { text: "Claude Code", options: { bold: true, color: TEAL, breakLine: true } },
    { text: "lädt CLAUDE.md → AGENTS.md\n", options: { color: "9FB3C8", fontSize: 12, breakLine: true } },
    { text: "OpenAI Codex", options: { bold: true, color: TEAL, breakLine: true } },
    { text: "lädt AGENTS.md direkt\n", options: { color: "9FB3C8", fontSize: 12, breakLine: true } },
    { text: "→ identisches KI-Verhalten, egal wer welche CLI nutzt.", options: { italic: true, color: LIGHT, fontSize: 13 } },
  ], { x: 8.5, y: 2.95, w: 3.9, h: 3.4, fontFace: FB, fontSize: 14, paraSpaceAfter: 8, margin: 0 });
  pageNum(s, n);
  s.addNotes("Pointe: Die KI produziert, aber übernommen wird nur, was ein Mensch verstanden und reviewt hat. Der geteilte Vertrag sorgt für gleiches Verhalten beider Tools.");
}

// ===================== 15. DIVIDER Teil 3
{
  let s = p.addSlide(); n++;
  divider(s, "Teil 3", "Fallbeispiel: der 10-ms-Tick-Bug", "Ein konkretes Problem aus dem PD-Sink-Spike — die KI schrieb den Code, wir fanden den Fehler auf der Hardware.");
  pageNum(s, n);
  s.addNotes("Übergang zum konkreten Beispiel. Zeigt exemplarisch die Mensch-KI-Arbeitsteilung beim Debugging.");
}

// ===================== 16. Fallbeispiel
{
  let s = p.addSlide(); n++;
  header(s, "Teil 3 · Fallbeispiel", "PD-Sink-Spike: Timing statt Logik-Fehler", "Laurenz");
  const steps = [
    ["Symptom", "Sink negoziiert nicht stabil — Contract kommt nicht sauber zustande.", TEAL],
    ["Hypothese prüfen", "Mit PulseView die CC-Leitung mitgeschnitten und die PDOs dekodiert.", TEALD],
    ["Befund", "TX-Pfad funktioniert — unsere Request-Message geht korrekt raus.", "1C7293"],
    ["Root Cause", "CONFIG_FREERTOS_HZ 100→1000: 10-ms-Tick verpasst das ~26-ms-Fenster tSenderResponse.", AMBER],
  ];
  let y = 2.0;
  steps.forEach(([t, d, col], i) => {
    card(s, 0.7, y, 6.3, 1.02, i === 3 ? "FEF3E2" : CARD);
    s.addShape(p.shapes.OVAL, { x: 0.95, y: y+0.32, w: 0.38, h: 0.38, fill: { color: col } });
    s.addText(String(i+1), { x: 0.95, y: y+0.32, w: 0.38, h: 0.38, fontFace: FB, fontSize: 14, bold: true, color: LIGHT, align: "center", valign: "middle", margin: 0 });
    s.addText(t, { x: 1.5, y: y+0.12, w: 5.3, h: 0.35, fontFace: FB, fontSize: 14.5, bold: true, color: INK, margin: 0 });
    s.addText(d, { x: 1.5, y: y+0.45, w: 5.35, h: 0.5, fontFace: FB, fontSize: 12, color: SLATE, margin: 0 });
    y += 1.13;
  });
  placeholder(s, 7.25, 2.0, 5.35, 3.05, "PulseView-Screenshot: dekodierte PDOs\n(Nachweis: TX-Pfad korrekt)");
  card(s, 7.25, 5.25, 5.35, 1.5, INK);
  s.addText([{ text: "Arbeitsteilung:  ", options: { bold: true, color: TEAL } },
             { text: "KI erzeugte den PD-Code — der Timing-Bug war ein System-/Hardware-Verständnisproblem, das wir mit dem Logic-Analyzer gelöst haben.", options: { color: LIGHT } }],
    { x: 7.5, y: 5.25, w: 4.85, h: 1.5, fontFace: FB, fontSize: 12.5, valign: "middle", margin: 0 });
  pageNum(s, n);
  s.addNotes("Deine Story: PulseView-PDO-Decode zeigte, dass der TX-Pfad sauber war — also kein Logikfehler im Stack, sondern Timing. Ursache: FreeRTOS-Tick 100 Hz → Request verpasste tSenderResponse (~26 ms). Fix: HZ auf 1000. Perfektes Beispiel, dass die KI nicht 'alles' macht.");
}

// ===================== 16b. MENSCH-KI-ARBEITSTEILUNG
{
  let s = p.addSlide(); n++;
  header(s, "Abschluss", "Klare Arbeitsteilung — keine Blackbox", null);
  s.addText("Die KI erzeugt, der Mensch verantwortet. Wir haben in jeder Phase entschieden, was übernommen wird.",
    { x: 0.7, y: 1.75, w: 12.0, h: 0.5, fontFace: FB, fontSize: 14, color: SLATE, margin: 0 });
  // KI column
  card(s, 0.7, 2.45, 5.85, 4.15, CARD);
  s.addText("KI erzeugt", { x: 0.95, y: 2.68, w: 5.35, h: 0.5, fontFace: FH, fontSize: 19, bold: true, color: "1C7293", margin: 0 });
  s.addText([
    { text: "Code nach Vorgabe (Treiber, Boilerplate)", options: { bullet: true, breakLine: true } },
    { text: "Pseudocode-Entwürfe zur Diskussion", options: { bullet: true, breakLine: true } },
    { text: "Register-Extraktion aus dem Datenblatt (Vorschlag)", options: { bullet: true, breakLine: true } },
    { text: "Host-Test-Gerüste", options: { bullet: true, breakLine: true } },
    { text: "Routine-Refactorings & Doku", options: { bullet: true } },
  ], { x: 0.95, y: 3.3, w: 5.35, h: 3.1, fontFace: FB, fontSize: 14, color: SLATE, paraSpaceAfter: 12, margin: 0 });
  // Mensch column
  card(s, 6.75, 2.45, 5.85, 4.15, CARD2);
  s.addText("Mensch verantwortet", { x: 7.0, y: 2.68, w: 5.35, h: 0.5, fontFace: FH, fontSize: 19, bold: true, color: TEALD, margin: 0 });
  s.addText([
    { text: "Rahmen & Grenzen (AGENTS.md), Phasenplan", options: { bullet: true, breakLine: true } },
    { text: "Logik-Entscheidungen & Review — „Verstehen vor Übernehmen\"", options: { bullet: true, breakLine: true } },
    { text: "Hardware-Bring-up & Timing-Debug (Logic-Analyzer)", options: { bullet: true, breakLine: true } },
    { text: "Datenblatt-Verifikation freigeben", options: { bullet: true, breakLine: true } },
    { text: "Sicherheitsfreigaben (kritische Charger-Writes)", options: { bullet: true } },
  ], { x: 7.0, y: 3.3, w: 5.35, h: 3.1, fontFace: FB, fontSize: 14, color: SLATE, paraSpaceAfter: 12, margin: 0 });
  pageNum(s, n);
  s.addNotes("Neutral gerahmt als Arbeitsteilung, nicht als Rechtfertigung. Kernaussage: Kontrolle, Entscheidungen und alles Hardware-/Sicherheitskritische liegen beim Menschen; die KI liefert Rohmaterial in einem Rahmen. Überleitung zu den Erkenntnissen.");
}

// ===================== 17. Erkenntnisse
{
  let s = p.addSlide(); n++;
  header(s, "Abschluss", "Erkenntnisse für andere Teams", null);
  const takeaways = [
    ["Rahmen schlägt Prompt", "Ein Vertrag (AGENTS.md) mit Fakten, Regeln und Grenzen liefert konstant besseren Code als Einzel-Prompts."],
    ["Phasen & Mini-Schritte", "Schwierigstes zuerst entrisken, nie einen ganzen Treiber blind flashen."],
    ["Verifizieren, nicht vertrauen", "Register-Werte gegen Datenblatt; halluzinierte Konstanten aktiv abfangen."],
    ["Verstehen vor Übernehmen", "Review durch den Menschen ist die eigentliche Qualitätsstufe — nicht das Modell."],
  ];
  let x = 0.7, y = 2.0;
  takeaways.forEach(([t, d], i) => {
    card(s, x, y, 5.8, 2.05, i % 2 ? CARD : CARD2);
    s.addShape(p.shapes.OVAL, { x: x+0.3, y: y+0.3, w: 0.5, h: 0.5, fill: { color: TEAL } });
    s.addText(String(i+1), { x: x+0.3, y: y+0.3, w: 0.5, h: 0.5, fontFace: FB, fontSize: 18, bold: true, color: LIGHT, align: "center", valign: "middle", margin: 0 });
    s.addText(t, { x: x+0.95, y: y+0.3, w: 4.6, h: 0.55, fontFace: FH, fontSize: 17, bold: true, color: INK, valign: "middle", margin: 0 });
    s.addText(d, { x: x+0.3, y: y+0.95, w: 5.2, h: 0.95, fontFace: FB, fontSize: 13, color: SLATE, margin: 0 });
    x += 6.1; if ((i+1) % 2 === 0) { x = 0.7; y += 2.25; }
  });
  pageNum(s, n);
  s.addNotes("Zusammenfassung als Botschaft an die anderen Teams — genau Kellersohns Ziel: 'Einblick in die Vorgehensweise vermitteln'.");
}

// ===================== 18. Danke
{
  let s = p.addSlide(); n++;
  s.background = { color: INK };
  s.addShape(p.shapes.OVAL, { x: -2.0, y: 4.3, w: 6.5, h: 6.5, fill: { color: INK2 } });
  s.addShape(p.shapes.OVAL, { x: 10.9, y: -2.4, w: 5.0, h: 5.0, fill: { color: TEALD, transparency: 55 } });
  s.addText("Vielen Dank.", { x: 0.9, y: 2.5, w: 11, h: 1.2, fontFace: FH, fontSize: 52, bold: true, color: LIGHT, margin: 0 });
  s.addText("Fragen & Diskussion", { x: 0.92, y: 3.8, w: 10, h: 0.6, fontFace: FB, fontSize: 22, color: TEAL, margin: 0 });
  s.addText("Live-Showcase der Powerbank im Anschluss.", { x: 0.92, y: 4.5, w: 10, h: 0.5, fontFace: FB, fontSize: 15, italic: true, color: "9FB3C8", margin: 0 });
  s.addText("Laurenz Untiedt  ·  Peter Wienken  —  ESP Team 4", { x: 0.9, y: H-0.6, w: 10, h: 0.35, fontFace: FB, fontSize: 12, color: MUTED, margin: 0 });
  s.addNotes("Optional auf Showcase überleiten. Für Fragen bereithalten: Warum TCPMv2-Port statt Eigenbau; wie die Domänen-Aufteilung mit den Commits zusammenpasst.");
}

p.writeFile({
  fileName: path.join(__dirname, "Abschlusspraesentation_ESP_Team4.pptx")
})
.then(() => {
  console.log("PowerPoint erfolgreich erstellt: Abschlusspraesentation_ESP_Team4.pptx");
})
.catch((err) => {
  console.error("Fehler beim Erstellen der PowerPoint:");
  console.error(err);
});
