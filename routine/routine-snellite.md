# Routine dei report Snoots — versione snellita (17/12/2026)

Da 7 routine a 4. Ogni testo qui sotto va incollato in un'attività programmata dell'app desktop Claude (Cowork), al posto delle vecchie.
Il blocco **REGOLE COMUNI** va messo in testa a tutte e quattro, uguale.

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
- Email: HTML largo 640px, solo tabelle e stili inline, blu #1A3A6B dominante, rosso #C0272D solo per i cali, niente JS/SVG/immagini.
- Destinatari: enrico.diblasi@gmail.com [, massimoserreri@gmail.com]. Mai altri.
- Invio: Gmail (send_message, corpo HTML). Se Gmail non è disponibile: Brevo, nuovo template con mittente id 2 e templates_send_test_template agli stessi destinatari.
- Se Snoots non risponde: manda una mail breve "Report non generato" con il messaggio d'errore e il consiglio di ricollegare il connettore Snoots MCP su claude.ai.
- Non fare commit né push. Mai dati di clienti nei repository.
- Se il report di quel periodo risulta già inviato (stesso oggetto nella posta inviata), non rimandarlo.
```

---

## 1. Serale — lunedì→sabato alle 20:30

```
[REGOLE COMUNI]

Report serale unico di OGGI: una sola email che sostituisce KPI giornalieri, Giornale di Cassa e Analisi giornaliera.

A. Dati e calcoli: segui la skill kpi-giornalieri-diblasi (passi 0-3) e, per i clienti, i calcoli della skill
   analisi-giornaliera-diblasi (nuovi vs fidelizzati, valore medio per tipo di cliente, concentrazione sui top, specie).
   Le chiamate Snoots comuni alle due skill si fanno UNA volta sola.
B. Archivio Giornale di Cassa: aggiorna app/giornale-di-cassa.html con aggiorna_snapshot.py come nella routine
   precedente (snapshot da FROM = primo giorno del mese precedente) e ripubblica la web app
   https://claude.ai/artifact/YJmESTKCw9XadaPTMy5MJB con label "Archivio <OGGI>". Se fallisce, annota il motivo e prosegui.
C. Email, in quest'ordine:
   1. fatturato del giorno (netto, con lordo, ENPAV e IVA in piccolo), variazione vs stesso giorno della settimana scorsa e vs media 30 giorni;
   2. 4 KPI: documenti, scontrino medio, clienti serviti, nuovi clienti;
   3. incassato per metodo di pagamento e progressivo del mese vs stesso periodo del mese prima;
   4. produzione reale e conti aperti (con anzianità);
   5. centri di ricavo per macro-area e prime 5 prestazioni;
   6. clienti: nuovi vs fidelizzati, valore medio, concentrazione, specie;
   7. produzione per operatore (imponibile);
   8. 3-5 insight e UNA sola azione;
   9. pulsante "Apri il Giornale di Cassa"; in piccolo l'esito dell'aggiornamento dell'archivio.
   Oggetto: "Report serale Di Blasi – <giorno settimana> <giorno> <mese> – Fatturato € <importo netto>".
```

---

## 2. Sabato — alle 18:05

```
[REGOLE COMUNI]

Report settimanale unico della settimana IN CORSO, lunedì→OGGI (sabato). La settimana è completa: NON trattarla come parziale.
Sostituisce Performance settimanale e Andamento settimanale clienti.

A. Dati e calcoli: skill performance-settimanale-diblasi per i KPI della settimana e skill
   andamento-settimanale-clienti-diblasi per il confronto tra i giorni (lun…sab). Chiamate Snoots comuni una volta sola.
   Scarica TUTTE le pagine delle fatture, anche per le settimane di confronto.
B. Produzione per collaboratore: nomi da search-members; per ognuno fatturato netto (search-sale-analytics groupBy member)
   su settimana, settimana precedente e media delle 4 precedenti; documenti, scontrino, quota, giorni attivi;
   appuntamenti assegnati (search-appointments per staffIds, esclusi FERIE/PERMESSO e Informatore scientifico)
   e quanti appuntamenti non hanno un medico assegnato.
C. Nuovi clienti (dati dall'11/09/2026): settimana vs stessi giorni della settimana prima, media delle 4 settimane complete
   precedenti, mese in corso vs stessi giorni del mese prima, totale dall'11/09/2026; primi 5 comuni; nuovi animali per specie
   (in italiano). Solo numeri aggregati. Pulsante "Apri la dashboard nuovi clienti" →
   https://claude.ai/artifact/EnE7sDFAuXE8a85neD5xmu
D. Email, in quest'ordine: KPI della settimana → giorni della settimana → centri di ricavo → conti aperti →
   collaboratori → nuovi clienti → insight e UNA sola azione (clinica e collaboratori insieme). Sotto 30 KB.
   Oggetto: "Report settimanale Di Blasi – <lun gg/mm> – <sab gg/mm/aaaa> – Fatturato € <importo netto>".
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

## Prossimo passo (non ancora fatto)

Una skill unica per le due mail (serale e sabato) con gli script in file, così le routine diventano di 5 righe e non
si riscrive il codice a ogni esecuzione. Da fare con Skill Creator.
