"""Relatório de remetentes e assuntos a partir de um export JSONL do outlook_export_index.

Uso: python tools/report_senders_topics.py <arquivo.jsonl> [--top 15] [--json saida.json]

- Remetentes: por endereço e por domínio, separando automáticos (no-reply, alertas, relatórios) de pessoas.
- Assuntos: normaliza (tira RE/ENC/FW, datas, números, códigos) para agrupar e-mails recorrentes do mesmo tipo.
- Conversas: as threads com mais mensagens (assuntos realmente discutidos entre pessoas).
- Volume: por dia da semana e por dia; não lidos.
"""
import argparse
import json
import re
import sys
from collections import Counter, defaultdict
from datetime import datetime

AUTO = re.compile(r"no-?reply|do-?not-?repl|donotrepl|noreply|notification|alerts?[.@]|relatorio|report|pulse|system|mailer|bounce"
                  r"|newsletter|news\b|info@|marketing|margin|collateral|coll\d*@|serviceupdate|automation", re.I)
PREFIX = re.compile(r"^\s*((re|res|enc|fw|fwd|tr|aw|wg|rv)\s*(\[\d+\])?\s*:\s*|\[ext(ernal)?\]\s*|\[external\]\s*)+", re.I)
MONTHS = r"(jan|fev|feb|mar|abr|apr|mai|may|jun|jul|ago|aug|set|sep|out|oct|nov|dez|dec)[a-z]*"


def norm_subject(s):
    s = PREFIX.sub("", s or "").strip()
    s = re.sub(r"\b\d{1,4}[/.-]\d{1,2}([/.-]\d{2,4})?\b", "<data>", s)
    s = re.sub(rf"\b\d{{1,2}}[\s/-]?{MONTHS}([\s/-]?\d{{2,4}})?\b", "<data>", s, flags=re.I)
    s = re.sub(rf"\b{MONTHS}[\s/-]?\d{{2,4}}\b", "<data>", s, flags=re.I)
    s = re.sub(r"\b\d{4}-\d{2}-\d{2}\b", "<data>", s)
    s = re.sub(r"\b[A-Z0-9]{2,}[-_]?\d{3,}[A-Z0-9-]*\b", "<cód>", s)
    s = re.sub(r"\d+([.,]\d+)*", "<n>", s)
    s = re.sub(r"\s+", " ", s).strip(" -|:")
    return s.lower()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("jsonl")
    ap.add_argument("--top", type=int, default=15)
    ap.add_argument("--json", help="grava também o resultado em JSON")
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")

    rows = [json.loads(l) for l in open(a.jsonl, encoding="utf-8") if l.strip()]
    if not rows:
        sys.exit("arquivo vazio")
    n = len(rows)
    for r in rows:
        r["_addr"] = (r.get("from_address") or r.get("from_name") or "?").lower()
        r["_dom"] = r["_addr"].split("@")[-1] if "@" in r["_addr"] else "?"
        r["_auto"] = bool(AUTO.search(r["_addr"]))
        r["_dt"] = datetime.fromisoformat(r["received"])
        r["_topic"] = norm_subject(r.get("subject"))

    names = {}
    for r in rows:
        if r.get("from_name") and r["_addr"] not in names:
            names[r["_addr"]] = r["from_name"]

    by_addr = Counter(r["_addr"] for r in rows)
    by_dom = Counter(r["_dom"] for r in rows)
    people = Counter(r["_addr"] for r in rows if not r["_auto"])
    auto_n = sum(r["_auto"] for r in rows)
    topics = Counter(r["_topic"] for r in rows)
    topic_example = {}
    topic_senders = defaultdict(Counter)
    for r in rows:
        topic_example.setdefault(r["_topic"], r.get("subject"))
        topic_senders[r["_topic"]][r["_dom"]] += 1
    # conversas entre pessoas: threads com mais mensagens e mais participantes
    conv = defaultdict(list)
    for r in rows:
        if r.get("conversation_id"):
            conv[r["conversation_id"]].append(r)
    threads = sorted(
        ([len(v), len({x["_addr"] for x in v}), v] for v in conv.values() if any(not x["_auto"] for x in v)),
        key=lambda t: (t[1] > 1, t[0], t[1]), reverse=True)
    weekday = Counter(r["_dt"].strftime("%a") for r in rows)
    per_day = Counter(r["_dt"].date().isoformat() for r in rows)
    unread = sum(1 for r in rows if not r.get("is_read"))

    first = min(r["_dt"] for r in rows).date()
    last = max(r["_dt"] for r in rows).date()
    mb = rows[0].get("mailbox") or "caixa do usuário"
    out = []
    p = out.append
    p(f"# Remetentes e assuntos: {mb}, {first:%d/%m/%Y} a {last:%d/%m/%Y}\n")
    p(f"**{n} e-mails**, {auto_n} automáticos ({auto_n * 100 // n}%) e {n - auto_n} de pessoas; "
      f"{len(by_addr)} remetentes de {len(by_dom)} domínios; {unread} não lidos ({unread * 100 // n}%).\n")

    p("## Domínios que mais enviam\n\n| Domínio | E-mails | % |\n|---|---:|---:|")
    for d, c in by_dom.most_common(a.top):
        p(f"| {d} | {c} | {c * 100 / n:.1f} |")
    p("\n## Remetentes (todos)\n\n| Remetente | E-mails |\n|---|---:|")
    for ad, c in by_addr.most_common(a.top):
        p(f"| {names.get(ad, ad)} `{ad}` | {c} |")
    p("\n## Pessoas (sem automáticos)\n\n| Pessoa | E-mails |\n|---|---:|")
    for ad, c in people.most_common(a.top):
        p(f"| {names.get(ad, ad)} `{ad}` | {c} |")
    p("\n## Assuntos recorrentes (agrupados)\n\n| Assunto (exemplo) | E-mails | Principal origem |\n|---|---:|---|")
    for t, c in topics.most_common(a.top):
        p(f"| {topic_example[t][:90]} | {c} | {topic_senders[t].most_common(1)[0][0]} |")
    p("\n## Conversas mais movimentadas\n\n| Assunto | Mensagens | Participantes | Período |\n|---|---:|---:|---|")
    for cnt, parts, v in threads[:a.top]:
        v.sort(key=lambda x: x["_dt"])
        subj = PREFIX.sub("", v[0].get("subject") or "")[:80]
        p(f"| {subj} | {cnt} | {parts} | {v[0]['_dt']:%d/%m} a {v[-1]['_dt']:%d/%m} |")
    p("\n## Volume\n")
    order = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]
    pt = dict(zip(order, ["seg", "ter", "qua", "qui", "sex", "sáb", "dom"]))
    p("Por dia da semana: " + " · ".join(f"{pt[d]} {weekday.get(d, 0)}" for d in order))
    busiest = per_day.most_common(3)
    p("\nDias mais cheios: " + ", ".join(f"{datetime.fromisoformat(d):%d/%m} ({c})" for d, c in busiest))
    print("\n".join(out))

    if a.json:
        json.dump({"count": n, "auto": auto_n, "unread": unread, "domains": by_dom.most_common(50), "senders": by_addr.most_common(100),
                   "people": people.most_common(100), "topics": [(topic_example[t], c) for t, c in topics.most_common(100)],
                   "per_day": sorted(per_day.items())}, open(a.json, "w", encoding="utf-8"), ensure_ascii=False, indent=1)


if __name__ == "__main__":
    main()
