"""Renders per-topic lessons (16-part format) from topic_data/*.txt.
Blocks separated by a line '===='. Keys: id,title,level,intro,obj(;),expl,why,ex,demo,pro(|),mist(;),best(;),iv(|),asg,sol
Questions: lines 'B: question => answer' (5 each of B, I, A).
"""
import re
from pathlib import Path
ROOT = Path(__file__).resolve().parents[2]
KEYS = {"id","title","level","intro","obj","expl","why","ex","demo","pro","mist","best","iv","asg","sol"}
def parse(text):
    for blk in text.split("\n====\n"):
        blk = blk.strip()
        if not blk: continue
        d = {"B": [], "I": [], "A": []}; cur = None
        for line in blk.splitlines():
            m = re.match(r"^(B|I|A): (.*?) => (.*)$", line)
            if m: d[m.group(1)].append((m.group(2), m.group(3))); cur = None; continue
            m = re.match(r"^(\w+): (.*)$", line)
            if m and m.group(1) in KEYS:
                cur = m.group(1); d[cur] = m.group(2); continue
            if cur: d[cur] += "\n" + line
        yield d
def bl(s, sep=";"): return "\n".join(f"- {x.strip()}" for x in s.split(sep) if x.strip())
def qs(items): return "\n".join(f"{i}. {q}" for i, (q, a) in enumerate(items, 1))
def ans(items): return "\n".join(f"{i}. {a}" for i, (q, a) in enumerate(items, 1))
def render(d):
    return f"""# Topic {d['id']} – {d['title']}

## 1. Topic introduction
{d['intro']}

## 2. Learning objectives
{bl(d['obj'])}

## 3. Simple explanation
{d['expl']}

## 4. Why it matters in BDA
{d['why']}

## 5. Real-world company example
{d['ex']}

## 6. Practical demonstration
{d['demo']}

## 7. Professional examples
{bl(d['pro'], '|')}

## 8. Common mistakes
{bl(d['mist'])}

## 9. Best practices
{bl(d['best'])}

## 10. Beginner questions
{qs(d['B'])}

## 11. Intermediate questions
{qs(d['I'])}

## 12. Advanced questions
{qs(d['A'])}

## 13. Interview questions
{bl(d['iv'], '|')}

## 14. Practical assignment
{d['asg']}

## 15. Detailed solutions
**Beginner**
{ans(d['B'])}

**Intermediate**
{ans(d['I'])}

**Advanced**
{ans(d['A'])}

**Assignment model answer:** {d['sol']}

## 16. Completion checklist
- [ ] I can explain this topic aloud in 2 minutes without notes
- [ ] I answered all 15 questions before reading the solutions
- [ ] I completed the assignment
- [ ] I practised one interview question aloud
- [ ] I logged this topic in DAILY_PROGRESS.md
"""
def load_extras():
    """Optional deepening text: topic_data/extra/*.txt blocks of the form 'id: X' + 'extra: ...' appended to the explanation."""
    ex = {}
    for f in sorted((Path(__file__).parent / "topic_data" / "extra").glob("*.txt")):
        for blk in f.read_text().split("\n====\n"):
            blk = blk.strip()
            if not blk: continue
            lines = blk.splitlines()
            tid = lines[0].split(":", 1)[1].strip()
            assert lines[1].startswith("extra:"), (f.name, tid)
            ex[tid] = lines[1].split(":", 1)[1].strip() + "\n" + "\n".join(lines[2:])
    return ex
def main():
    made = {}
    extras = load_extras()
    for f in sorted((Path(__file__).parent / "topic_data").glob("*.txt")):
        for d in parse(f.read_text()):
            if d.get("id") in extras:
                d["expl"] = d["expl"] + "\n\n### Going deeper\n" + extras.pop(d["id"]).strip()
            for k in KEYS:
                assert k in d, (f.name, d.get("id"), k)
            assert len(d["B"]) == 5 and len(d["I"]) == 5 and len(d["A"]) == 5, (d["id"], len(d["B"]), len(d["I"]), len(d["A"]))
            slug = re.sub(r"[^a-z0-9]+", "-", d["title"].lower()).strip("-")[:50]
            p = ROOT / d["level"] / "topics" / f"{d['id']}-{slug}.md"
            p.parent.mkdir(parents=True, exist_ok=True); p.write_text(render(d), encoding="utf-8")
            made.setdefault(d["level"], []).append((d["id"], d["title"], p.name))
    assert not extras, ("extras with no topic", list(extras))
    for lvl, items in made.items():
        (ROOT / lvl / "topics" / "README.md").write_text(f"# Per-topic lessons\n\nEach file follows the full 16-part format. Grouped overview lessons are in `../lessons/`.\n\n" + "\n".join(f"- [{i} – {t}]({n})" for i, t, n in sorted(items)) + "\n")
    print({k: len(v) for k, v in made.items()})
main()
