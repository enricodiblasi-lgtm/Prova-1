# Routine dei report Snoots — versione snellita (17/12/2026)

Da 7 routine a 4. Ogni testo qui sotto va incollato in un'attività programmata dell'app desktop Claude (Cowork), al posto delle vecchie.
Il blocco **REGOLE COMUNI** va messo in testa a tutte e quattro, uguale.

Orari: la serale prende il posto delle routine delle 20:00, 20:01 e 20:20 (si tiene quella delle 20:00);
quella del sabato prende il posto delle routine delle 14:30 e 18:01 (se ne tiene una e la si sposta alle 19:30).

Vecchie routine da disattivare dopo aver creato le nuove:
- KPI giornalieri, Giornale di Cassa e Analisi giornaliera: sostituite dalla **1. Serale**.
- Performance settimanale e Andamento settimanale clienti: sostituite dalla **2. Sabato**.
- Patologie: sostituita dalla **3. Lunedì patologie**.
- Morosi: sostituita dalla **4. Lunedì morosi**.

---

## REGOLE COMUNI (in testa a ogni routine)

```
REGOLE COMUNI — Clinica Veterinaria Di Blasi S.r.l.s.
- Esecuzione automatica: non fare domande, non chiedere conferma, scegli l'interpretazione più ragionevole.
- Lingua italiana. Date in Europe/Rome: OGGI = `TZ=Europe/Rome date +%F`.
- Snoots (connettore Snoots-MCP) SOLO in lettura. `to` è esclusivo: per includere il giorno D usa D+1.
  Se una chiamata fallisce, riprova una volta dopo 30 secondi.
- Settimana clinica = lunedì→sabato. La domenica la clinica è chiusa: non si analizza e non compare nei grafici.
- Dati affidabili dall'11/09/2026: prima ci sono solo gli import del vecchio gestionale.
- Fatturato = imponibile netto IVA ed ENPAV (rateable). Lordo→netto: dividi per 1,2444.
  Clienti = clienti distinti. Categorie: antiparassitari in Prevenzione, endoscopia in Diagnostica, ortopedia in Chirurgia.
- Giorno o settimana senza vendite (chiusura, festivo): NON inviare nulla.
- Email: HTML largo 640px, solo tabelle e stili inline, blu #1A3A6B dominante, rosso #C0272D solo per i cali, niente JS/SVG; unica immagine il logo della clinica.
- Destinatario: SOLO enrico.diblasi@gmail.com. Mai altri.
- Invio: Gmail (send_message, corpo HTML). Se Gmail non è disponibile: Brevo, nuovo template con mittente id 2 e templates_send_test_template agli stessi destinatari.
- Se Snoots non risponde: manda una mail breve "Report non generato" con il messaggio d'errore e il consiglio di ricollegare il connettore Snoots MCP su claude.ai.
- Non fare commit né push. Mai dati di clienti nei repository.
- Se il report di quel periodo risulta già inviato (stesso oggetto nella posta inviata), non rimandarlo.
```

---

## 1. Serale — lunedì→sabato alle 20:00

```
[REGOLE COMUNI]

Usa la skill report-snoots-diblasi in modalità SERALE per OGGI.
Una sola email (KPI del giorno + Giornale di Cassa + clienti) a enrico.diblasi@gmail.com,
con aggiornamento dell'archivio e della web app Giornale di Cassa come dice la skill.
Esecuzione automatica: invia senza chiedere conferma.
```

---

## 2. Sabato — alle 19:30

```
[REGOLE COMUNI]

Usa la skill report-snoots-diblasi in modalità SABATO per la settimana lunedì→OGGI.
Una sola email (performance, giorni della settimana, collaboratori, nuovi clienti) a enrico.diblasi@gmail.com.
Esecuzione automatica: invia senza chiedere conferma.
```

---

## 3. Lunedì patologie — lunedì alle 7:30

```
[REGOLE COMUNI]

Report patologie della settimana appena conclusa (lunedì→sabato precedenti), PDF dashboard di 3 pagine + email.
Il testo completo resta quello della routine attuale "Report settimanale patologie", con due modifiche:
- Il confronto con la settimana precedente si CALCOLA da Snoots (stesse chiamate sulla settimana prima):
  togli i numeri di riferimento scritti a mano (09-14/11 e 10-16/10).
- Le regole su date, domenica, invio ed errori sono quelle delle REGOLE COMUNI: toglile dal testo della routine.
Solo dati aggregati: mai nomi di pazienti o proprietari.
```

---

## 4. Lunedì morosi — lunedì alle 8:00

```
[REGOLE COMUNI — tranne l'invio: qui si crea SOLO una bozza Gmail, mai inviata]

Report settimanale dei conti aperti da sollecitare, come BOZZA Gmail a enrico.diblasi@gmail.com.
Il testo resta quello della routine attuale "Report morosi", con una modifica:
- PASSO 1 eliminato: le fatture insolute di Snoots sono vecchie fatture del vecchio gestionale, già pagate.
  Scrivi dati/fatture.json come lista vuota ({"docs": []}) e usa SOLO i conti aperti (PASSO 2).
Il resto (genera_report.py, sequenza di sollecito, bozza con PDF allegato) invariato.
```

---

## Skill usata

Le routine 1 e 2 usano la skill **report-snoots-diblasi** (script in file, logo nell'intestazione).
Sostituisce le skill kpi-giornalieri-diblasi, analisi-giornaliera-diblasi, performance-settimanale-diblasi
e andamento-settimanale-clienti-diblasi, che si possono eliminare dopo averla installata.
