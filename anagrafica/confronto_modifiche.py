#!/usr/bin/env python3
"""Elenco delle modifiche fatte in Snoots tra due scaricamenti dell'anagrafica.

Uso: python3 confronto_modifiche.py --prima <cartella_json> --dopo <cartella_json> --out <file.xlsx>
Con un foglio dedicato alle email, con l'azione da fare in Brevo per ogni indirizzo.
"""
import argparse
import collections
import glob
import json
import os

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font

from controllo_anagrafica import (HEAD_FILL, HEAD_FONT, addr, cust_label, email_problem, cf_info, cf_surname_code,
                                  cf_name_code, write_sheet)

CAMPI = [("firstName", "Nome"), ("lastName", "Cognome"), ("businessName", "Ragione sociale"), ("type", "Tipo"),
         ("ssn", "Codice fiscale"), ("vatNumber", "Partita IVA"), ("gender", "Sesso"), ("phone", "Telefono"),
         ("alternatePhone", "Telefono alternativo"), ("email", "Email"), ("alternateEmail", "Email alternativa")]
CAMPI_ANIMALE = [("name", "Nome"), ("species", "Specie"), ("breed", "Razza"), ("sex", "Sesso"),
                 ("sterilized", "Sterilizzato"), ("microchip", "Microchip"), ("birthday", "Nascita"),
                 ("deceased", "Deceduto")]


def load(d, kind):
    out = {}
    for f in glob.glob(os.path.join(d, f"*{kind}*")):
        for x in json.load(open(f, encoding="utf-8"))["docs"]:
            out[x["_id"]] = x
    return out


def v(x):
    if isinstance(x, dict):
        return ", ".join(str(x.get(k)) for k in ("address", "zipCode", "city", "state") if x.get(k))
    return "" if x is None else str(x)


def norm_email(e):
    return (e or "").strip().lower()


def cf_matches_name(c):
    ssn = (c.get("ssn") or "").upper()
    if len(ssn) != 16 or cf_info(ssn)[0]:
        return None
    return ssn[:6] == cf_surname_code(c.get("lastName")) + cf_name_code(c.get("firstName"))


def build(prima, dopo, out, doppioni=None):
    Co, Cn = load(prima, "customers"), load(dopo, "customers")
    Po, Pn = load(prima, "patients"), load(dopo, "patients")
    emails_now = collections.defaultdict(list)
    for c in Cn.values():
        for f in ("email", "alternateEmail"):
            if c.get(f):
                emails_now[norm_email(c[f])].append(c)

    # --- tutte le modifiche dei clienti, campo per campo
    mod_rows = []
    for i, c in Cn.items():
        o = Co.get(i)
        if not o:
            continue
        for f, label in CAMPI:
            if v(o.get(f)) != v(c.get(f)):
                mod_rows.append([c["number"], cust_label(c), label, v(o.get(f)), v(c.get(f)), c["updatedAt"][:16].replace("T", " ")])
        if v(o.get("address")) != v(c.get("address")):
            mod_rows.append([c["number"], cust_label(c), "Indirizzo", v(o.get("address")), v(c.get("address")),
                             c["updatedAt"][:16].replace("T", " ")])
    mod_rows.sort(key=lambda r: (r[2], r[1]))

    # gruppi di doppioni del controllo "prima" (file controlli/<data>.json), per sapere a chi è stata unita una scheda
    group_of = {}
    if doppioni:
        for g in json.load(open(doppioni, encoding="utf-8"))["doppioniClienti"]:
            for m in g["membri"]:
                group_of[m["n"]] = [x["n"] for x in g["membri"]]
    live = {c["number"] for c in Cn.values()}

    # --- clienti eliminati: dove sono finiti email e animali
    pet_moves = collections.defaultdict(list)
    for i, p in Pn.items():
        if i in Po and Po[i]["owner"]["_id"] != p["owner"]["_id"]:
            pet_moves[Po[i]["owner"]["_id"]].append((p, Cn.get(p["owner"]["_id"]) or p["owner"]))
    old_pets = collections.defaultdict(list)
    for p in Po.values():
        old_pets[p["owner"]["_id"]].append(p)
    del_rows, check_rows = [], []
    for i, o in Co.items():
        if i in Cn:
            continue
        moved = pet_moves.get(i, [])
        targets = sorted({t["number"] for _, t in moved})
        same_cf = [c["number"] for c in Cn.values() if o.get("ssn") and c.get("ssn") == o.get("ssn")]
        in_group = [n for n in group_of.get(o["number"], []) if n != o["number"] and n in live]
        dest = ", ".join(sorted(set(targets + same_cf + in_group)))
        pets = old_pets.get(i, [])
        lost = [p for p in pets if p["_id"] not in Pn]
        del_rows.append([o["number"], cust_label(o), o.get("ssn") or "", o.get("phone") or "", o.get("email") or "",
                         len(pets), len(moved), len(lost), dest or "nessuna"])
        if not dest and (o.get("ssn") or o.get("email") or o.get("phone")):
            check_rows.append([o["number"], cust_label(o), "Cliente eliminato senza una scheda che lo sostituisca",
                               f"CF {o.get('ssn') or '-'}, email {o.get('email') or '-'}, tel {o.get('phone') or '-'}",
                               "Era una scheda con dati veri e non risulta unita a nessun'altra: verificare che "
                               "l'eliminazione fosse voluta ed eventualmente ricreare il cliente."])
    new_rows = [[c["number"], cust_label(c), c.get("phone") or "", c.get("email") or "",
                 c["createdAt"][:16].replace("T", " "), (c.get("createdBy") or {}).get("name", "")]
                for i, c in Cn.items() if i not in Co]

    # --- schede la cui identità è cambiata (CF di un'altra persona al posto del precedente)
    for i, c in Cn.items():
        o = Co.get(i)
        if not o or not o.get("ssn") or not c.get("ssn") or o["ssn"] == c["ssn"]:
            continue
        if o["ssn"][6:11] != c["ssn"][6:11] and (o.get("firstName") != c.get("firstName")):
            check_rows.append([c["number"], cust_label(c), "La scheda ora è di un'altra persona",
                               f"Prima: {cust_label(o)}, CF {o['ssn']}, email {o.get('email') or '-'}, tel {o.get('phone') or '-'}. "
                               f"Ora: {cust_label(c)}, CF {c['ssn']}, email {c.get('email') or '-'}, tel {c.get('phone') or '-'}",
                               "Nome, codice fiscale, email e telefono sono stati sostituiti con quelli di un'altra "
                               "persona (data di nascita diversa). Verificare: se erano due persone diverse, la "
                               "persona precedente va ricreata con i suoi dati e i suoi animali."])

    # --- email: azione in Brevo
    email_rows = []
    for i, c in Cn.items():
        o = Co.get(i)
        if not o:
            continue
        for f, label in (("email", "Email"), ("alternateEmail", "Email alternativa")):
            a, b = norm_email(o.get(f)), norm_email(c.get(f))
            if a == b:
                continue
            if not a:
                tipo, azione = "Aggiunta", f"Aggiungi {c.get(f)} in Brevo e invia l'informativa privacy."
            elif not b:
                tipo, azione = "Rimossa", f"Togli {o.get(f)} dalla lista in Brevo (verifica prima con il cliente)."
            else:
                typo = sum(x != y for x, y in zip(a, b)) + abs(len(a) - len(b)) <= 3 and a.split("@")[1] == b.split("@")[1]
                tipo = "Corretta (errore di battitura)" if typo else "Cambiata con un altro indirizzo"
                azione = (f"In Brevo sostituisci {o.get(f)} con {c.get(f)} e rinvia l'informativa al nuovo indirizzo. "
                          + ("" if emails_now.get(a) else f"{o.get(f)} non è più in Snoots: toglilo dalla lista."))
            email_rows.append([tipo, c["number"], cust_label(c), label, o.get(f) or "", c.get(f) or "",
                               email_problem(c.get(f)) or "ok", azione, c["updatedAt"][:16].replace("T", " ")])
    for i, o in Co.items():
        if i in Cn or not o.get("email"):
            continue
        holders = emails_now.get(norm_email(o["email"]), [])
        kept = [n for n in group_of.get(o["number"], []) if n != o["number"] and n in live]
        if not holders and kept:
            kc = [c for c in Cn.values() if c["number"] in kept]
            tipo = "Cliente unito: la scheda tenuta ha un'altra email"
            azione = (f"La scheda tenuta {', '.join(kept)} usa {', '.join(c.get('email') or '(nessuna email)' for c in kc)}. "
                      f"In Brevo togli {o['email']} dalla lista, così l'informativa non arriva due volte alla stessa persona.")
            email_rows.append([tipo, o["number"], cust_label(o), "Email", o["email"],
                               ", ".join(c.get("email") or "" for c in kc), "", azione, ""])
            continue
        if holders:
            tipo = "Cliente unito: email passata sulla scheda tenuta"
            azione = (f"Nessuna modifica all'indirizzo in Brevo: ora è su {', '.join(h['number'] for h in holders)}. "
                      "Se in Brevo il contatto ha il codice cliente, aggiornalo.")
            nuova = o["email"]
        else:
            tipo = "Cliente eliminato: email non più in Snoots"
            azione = (f"Verifica: {o['email']} non è più in Snoots. Se il cliente è stato unito a un'altra scheda con "
                      "un'altra email, togli questo indirizzo dalla lista per non mandare l'informativa due volte; se "
                      "l'eliminazione era un errore, lascialo.")
            nuova = ""
        email_rows.append([tipo, o["number"], cust_label(o), "Email", o["email"], nuova, "", azione, ""])
    for i, c in Cn.items():
        if i not in Co and c.get("email"):
            email_rows.append(["Cliente nuovo", c["number"], cust_label(c), "Email", "", c["email"],
                               email_problem(c["email"]) or "ok",
                               f"Aggiungi {c['email']} in Brevo e invia l'informativa privacy.",
                               c["createdAt"][:16].replace("T", " ")])
    order = {"Corretta (errore di battitura)": 0, "Cambiata con un altro indirizzo": 1, "Aggiunta": 2,
             "Cliente nuovo": 3, "Cliente eliminato: email non più in Snoots": 4,
             "Cliente unito: la scheda tenuta ha un'altra email": 5,
             "Cliente unito: email passata sulla scheda tenuta": 6, "Rimossa": 7}
    email_rows.sort(key=lambda r: (order.get(r[0], 9), r[2]))

    # --- animali
    pet_rows = []
    for i, p in Pn.items():
        o = Po.get(i)
        if not o:
            continue
        if o["owner"]["_id"] != p["owner"]["_id"]:
            pet_rows.append([p["number"], p.get("name") or "", "Proprietario", o["owner"].get("number", ""),
                             p["owner"].get("number", ""), p["updatedAt"][:16].replace("T", " ")])
        for f, label in CAMPI_ANIMALE:
            if v(o.get(f)) != v(p.get(f)):
                pet_rows.append([p["number"], p.get("name") or "", label, v(o.get(f)), v(p.get(f)),
                                 p["updatedAt"][:16].replace("T", " ")])
    pet_del = [[p["number"], p.get("name") or "", (Co.get(p["owner"]["_id"]) or p["owner"]).get("number", ""),
                cust_label(Co.get(p["owner"]["_id"]) or {}), p.get("microchip") or ""]
               for i, p in Po.items() if i not in Pn]

    wb = Workbook()
    ws = wb.active
    ws.title = "Riepilogo"
    ws["A1"] = "Modifiche in Snoots tra i due scaricamenti"
    ws["A1"].font = Font(bold=True, size=14)
    stats = [("Email da gestire in Brevo (foglio 'Email per Brevo')", len(email_rows)),
             *[(f"  {k}", n) for k, n in collections.Counter(r[0] for r in email_rows).most_common()],
             ("Da verificare subito (foglio 'Da verificare')", len(check_rows)),
             ("Modifiche ai dati dei clienti", len(mod_rows)),
             *[(f"  {k}", n) for k, n in collections.Counter(r[2] for r in mod_rows).most_common()],
             ("Clienti eliminati", len(del_rows)), ("Clienti nuovi", len(new_rows)),
             ("Modifiche agli animali", len(pet_rows)), ("Animali eliminati", len(pet_del))]
    for r, (k, n) in enumerate(stats, 3):
        ws.cell(row=r, column=1, value=k)
        ws.cell(row=r, column=2, value=n).font = Font(bold=True)
    ws.column_dimensions["A"].width = 62
    write_sheet(wb, "Email per Brevo", ["Tipo", "Codice", "Cliente", "Campo", "Email prima", "Email ora", "Controllo formato",
                                        "Cosa fare in Brevo", "Modificata il"], email_rows,
                {"Tipo": 34, "Cliente": 28, "Email prima": 32, "Email ora": 32, "Cosa fare in Brevo": 70})
    write_sheet(wb, "Da verificare", ["Codice", "Cliente", "Problema", "Dettaglio", "Cosa fare"], check_rows,
                {"Cliente": 28, "Problema": 40, "Dettaglio": 70, "Cosa fare": 70})
    write_sheet(wb, "Tutte le modifiche clienti", ["Codice", "Cliente", "Campo", "Prima", "Dopo", "Modificata il"], mod_rows,
                {"Cliente": 28, "Prima": 40, "Dopo": 40})
    write_sheet(wb, "Clienti eliminati", ["Codice", "Cliente", "Codice fiscale", "Telefono", "Email", "Animali",
                                          "Animali spostati", "Animali eliminati", "Unito a"], del_rows,
                {"Cliente": 28, "Email": 32, "Unito a": 20})
    write_sheet(wb, "Clienti nuovi", ["Codice", "Cliente", "Telefono", "Email", "Creato il", "Creato da"], new_rows,
                {"Cliente": 28, "Email": 32, "Creato da": 28})
    write_sheet(wb, "Modifiche animali", ["Codice", "Animale", "Campo", "Prima", "Dopo", "Modificato il"], pet_rows)
    write_sheet(wb, "Animali eliminati", ["Codice", "Animale", "Codice proprietario", "Proprietario", "Microchip"], pet_del,
                {"Proprietario": 28})
    for wsx in wb.worksheets[1:]:
        for row in wsx.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(wrap_text=True, vertical="top")
    wb.save(out)
    return stats, email_rows, check_rows


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--prima", required=True)
    ap.add_argument("--dopo", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--doppioni", help="controlli/<data>.json del controllo 'prima', per riconoscere le unioni")
    a = ap.parse_args()
    stats, emails, checks = build(a.prima, a.dopo, a.out, a.doppioni)
    for k, n in stats:
        print(f"{k}: {n}")
