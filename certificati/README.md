# Certificati veterinari — Clinica Veterinaria Di Blasi S.r.l.s.

Modello del **certificato di decesso** in carta intestata (logo, dati della clinica,
filetto rosso), firmato dal Dr. Enrico Di Blasi, iscritto all'Ordine dei Medici
Veterinari della Provincia di Salerno con il n. 622. Stile secondo la skill `diblasi-brand`.

## Come si usa

1. Copiare `esempio_dati.json` e compilarlo con i dati dell'animale, del proprietario,
   del decesso e della visita post mortem (i dati si leggono dal certificato di
   iscrizione all'Anagrafe Canina Regionale).
2. Generare il Word e poi il PDF:

```bash
npm install -g docx   # se manca
node certificati/genera_certificato_decesso.js dati.json
soffice --headless --convert-to pdf Certificato_decesso_*.docx
```

Il formato di consegna è il **PDF**, su una sola pagina.

## Struttura del certificato

- Etichetta "CERTIFICATO DI DECESSO"
- Tabella dati dell'animale (nome, specie/razza, sesso, mantello/taglia, nascita, microchip)
- Tabella dati del proprietario/detentore (nome, nascita, residenza, codice fiscale, telefono)
- Formula: "Il sottoscritto Dr. Enrico Di Blasi … CERTIFICA che l'animale … è deceduto …"
- Visita post mortem (data, luogo), causa presunta, origine presunta
- Elenco dei reperti negativi all'esame esterno
- Nota (necroscopia eseguita o no, finalità del certificato)
- Luogo e data di rilascio, firma con spazio per timbro e firma autografa

I dati dei clienti non vanno salvati in questo repository: `esempio_dati.json`
contiene solo dati di fantasia.
