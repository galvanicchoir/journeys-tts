"""Render the encounter cards in the new frame.

    python3 tts/build/render_cards.py <repo folder> [card id ...]

Reads every card except the loot weapons (those are drawn by loot.py): encounter cards, heroes, class cards, starting weapons, ancestries from data/journeys-cards.xlsx and draws each one with
the frame in tts/build/card_frame/ (HTML + CSS, rendered by headless Chromium at 762x1067).

  art      art/encounters/<card name>.png (or .jpg). Missing art is cut out of the card's current export in cards/
           the first time, unless that export only has a placeholder silhouette; then the card shows an ART box.
  output   cards/framed/ + the source_file path under cards/, e.g. cards/framed/encounters/Trouble with Goblins/Goblin Lackey x3.png.
           build.py uses a framed image instead of the export whenever one exists.

Needs:  pip install playwright openpyxl pillow   then   python -m playwright install chromium
Give card ids to render only those (e.g. TWG-004 IGK-003)."""
import html, os, re, sys
from openpyxl import load_workbook
from PIL import Image, ImageChops
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "card_frame"))
import die_icons
import gem_icons
import cache_icons
import scale_icons
DIE_FAMILY = "solid"                        # boss die symbols (A circle, B triangle, C square): solid, outline or ink

ROOT = os.path.abspath(sys.argv[1] if len(sys.argv) > 1 else ".")
ONLY = set(sys.argv[2:])
HERE = os.path.dirname(os.path.abspath(__file__))
FRAME = os.path.join(HERE, "card_frame")
ART = os.path.join(ROOT, "art", "encounters")
OUT = os.path.join(ROOT, "cards", "framed")
OLD_ART_BOX = (64, 168, 698, 620)          # where the art sits on the old 762x1067 export

def rows(ws):
    it = ws.iter_rows(values_only=True); hdr = next(it)
    return [dict(zip(hdr, r)) for r in it if any(v is not None for v in r)]

def s(v): return "" if v is None else str(v).strip()

# ---------------------------------------------------------------- type line -> stacking
# "Goblin - Backline (Generic)": role sets the rank glyph, brackets become the "stacks with" chip.
# "(Behind X)" / "(Front X)" pin the card to the very back / front. Same reading as build.py's stack_info.
def type_info(traits, kind):
    if kind != "Enemy":
        return {"type": traits or kind, "rank": None, "joins": ""}
    m = re.match(r"^(.*?)\s*-\s*([A-Za-z]+)\s*(?:\(([^)]*)\))?\s*$", traits or "")
    if not m:
        return {"type": traits or "Enemy", "rank": "mid", "joins": ""}
    head, role, paren = m.group(1), m.group(2), (m.group(3) or "").strip()
    if role == "Unique":                      # uniques follow their own stacking rules (in their text): star, not bars
        return {"type": f"{head} \u2014 {role}", "rank": "unique", "joins": ""}
    rank = {"Backline": "back", "Vanguard": "front"}.get(role, "mid")
    if re.match(r"(?i)behind\b", paren): rank, paren = "behind", re.sub(r"(?i)^behind\s*", "", paren)
    elif re.match(r"(?i)front\b", paren): rank, paren = "fore", re.sub(r"(?i)^front\s*", "", paren)
    return {"type": f"{head} — {role}", "rank": rank, "joins": paren}

def rank_svg(rank, size=18):
    on, off = "#e6c46a", "rgba(0,0,0,0.35)"
    if rank == "unique":
        return (f'<svg class="rank" width="{size}" height="{size}" viewBox="0 0 16 16"><path d="M8 0.8 10.1 5.6 15.3 6.1 11.4 9.6 '
                f'12.5 14.7 8 12.1 3.5 14.7 4.6 9.6 0.7 6.1 5.9 5.6Z" fill="{on}" stroke="#5c4520" stroke-width="0.6" stroke-linejoin="round"/></svg>')
    slot = {"behind": 1, "back": 1, "mid": 2, "front": 3, "fore": 3}[rank]
    bars = "".join(f'<rect x="2" y="{y}" width="12" height="3.4" rx="1.2" fill="{on if i + 1 == slot else off}" stroke="{on}" stroke-width="0.8"/>'
                   for i, y in enumerate((4, 9.3, 14.6)))
    top = f'<path d="M2 2.2 5 0l3 2.2L11 0l3 2.2" fill="none" stroke="{on}" stroke-width="1.6" stroke-linejoin="round"/>' if rank == "behind" else ""
    bot = f'<path d="M2 19.8 5 22l3-2.2 3 2.2 3-2.2" fill="none" stroke="{on}" stroke-width="1.6" stroke-linejoin="round"/>' if rank == "fore" else ""
    return f'<svg class="rank" width="{round(size * 16 / 22)}" height="{size}" viewBox="0 0 16 22">{top}{bars}{bot}</svg>'

CHAIN = ('<svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="#f0d58c" stroke-width="3" stroke-linecap="round" '
         'stroke-linejoin="round"><path d="M10 13a5 5 0 0 0 7.5.5l3-3a5 5 0 0 0-7-7l-1.7 1.7"/><path d="M14 11a5 5 0 0 0-7.5-.5l-3 3a5 5 0 0 0 7 7l1.7-1.7"/></svg>')
SWORD = ('<svg width="34" height="34" viewBox="0 0 24 24" fill="none" stroke="#e6c46a" stroke-width="2" stroke-linecap="round" '
         'stroke-linejoin="round"><path d="M14.5 17.5 3 6V3h3l11.5 11.5"/><path d="m13 19 6-6"/><path d="m16 16 4 4"/><path d="m19 21 2-2"/></svg>')
SHIELD = ('<svg width="44" height="50" viewBox="0 0 30 33"><path d="M15 1.5 27.5 5.5v10c0 8-6 13.5-12.5 16C8.5 29 2.5 23.5 2.5 15.5v-10z" '
          'fill="{fill}" stroke="#e6c46a" stroke-width="1.6"/><path d="M15 4 25 7.2v8.3c0 6.6-4.9 11.2-10 13.3-5.1-2.1-10-6.7-10-13.3V7.2z" '
          'fill="none" stroke="rgba(0,0,0,0.35)" stroke-width="0.8"/></svg>')
STAR = ('<svg width="34" height="34" viewBox="0 0 24 24"><circle cx="12" cy="12" r="7.2" fill="none" stroke="#b89cf0" stroke-width="1" opacity=".7"/>'
        '<circle cx="12" cy="12" r="7.2" fill="none" stroke="#e6c46a" stroke-width="0.8" stroke-dasharray="1.2 2.2"/>'
        '<path d="M12 2.5 13.7 10.3 21.5 12 13.7 13.7 12 21.5 10.3 13.7 2.5 12 10.3 10.3Z" fill="#fbecc4" stroke="#e6c46a" stroke-width=".6" stroke-linejoin="round"/>'
        '<path d="M12 7.5 12.8 11.2 16.5 12 12.8 12.8 12 16.5 11.2 12.8 7.5 12 11.2 11.2Z" fill="#c9a6ff"/></svg>')
PICTURE = ('<svg width="50" height="50" viewBox="0 0 24 24" fill="none" stroke="#6d5f4c" stroke-width="1.4" stroke-linecap="round" '
           'stroke-linejoin="round"><rect x="3" y="3" width="18" height="18" rx="2"/><circle cx="9" cy="9" r="2"/><path d="m21 15-3.1-3.1a2 2 0 0 0-2.8 0L6 21"/></svg>')

# ---------------------------------------------------------------- rules text
LEAD = r"(Enter|Act|Defeat|Tap|Activate|Action|Imbued|A|B|C)"
def rules_html(text, keywords, name=""):
    t = s(text).replace("{name}", s(name)) if name else s(text)   # "{name}" in card text = the card's own name
    nm = html.escape(s(name), quote=False)
    kws = [k.strip() for k in s(keywords).split(",") if k.strip()]
    flavor = t.startswith('"') and t.endswith('"')
    t_marked = re.sub(r"[&%$]", lambda m: {"&": "\x01", "%": "\x02", "$": "\x03"}[m.group(0)], t)   # cache markers, swapped for sigils below
    out = html.escape(t_marked, quote=False)
    if flavor:
        return f'<p class="flavor">{out}</p>'
    out = re.sub(r"\(([^)]*)\)", r"<i>(\1)</i>", out)                        # reminder text
    out = re.sub(r"(^|(?<=[.:,)>] )|(?<=\n))(" + LEAD + r"(?:, [A-Za-z0-9 ]{1,30}?)?)(\s-\s)", r"\1<b>\2</b>\4", out)   # "Enter - ", "Action, Recycle a card - ", "A - " (also at the start of a line)
    if nm: out = out.replace(nm, "\x00")                                      # the card's own name never gets keyword-bolded
    for k in kws:                                                             # keywords from the keywords column
        out = re.sub(r"(?<![\w>])(" + re.escape(k) + r")(?![\w<])", r"<b>\1</b>", out, flags=re.I)
    out = re.sub(r"(?<![\w>])(reinforces?|cascade)(?![\w<])", r"<b>\1</b>", out, flags=re.I)
    if nm: out = out.replace("\x00", nm)
    gemify = lambda x: re.sub(r"\{([TP])\}", lambda m: scale_icons.svg(m.group(1), 28),        # {T} tier crown, {P} player-count party
                              re.sub(r"(\+?\d+)?\{([rgb])\}", lambda m: gem_icons.svg(m.group(2), 28, label=m.group(1) or ""), x))
    out = gemify(out)
    body = t.replace(s(name), "") if name else t
    missing = [gemify(html.escape(k)) for k in kws if k.lower() not in body.lower()
               and k.lower() != "horde" and not k.lower().startswith("lasting")]   # Lasting gets its own counter well (top right); e.g. "Lasting 2{g}"; "Horde" only marks a horde (blue shield)
    lead = f"<p><b>{' \u00b7 '.join(missing)}</b></p>" if missing else ""            # all keywords on one line: "Focus · Aggro"
    # break before each boss-die result so "A - ... B - ... C - ..." reads as a list
    out = re.sub(r"(?<=\.)\s(?=<b>[ABC]</b> - )", "</p><p>", out)
    out = re.sub(r"<b>([ABC])</b> - ", lambda m: f'<span class="die">{die_icons.icon(DIE_FAMILY, m.group(1), 18)}</span> ', out)
    out = re.sub("[\x01\x02\x03]", lambda m: cache_icons.svg({"\x01": "&", "\x02": "%", "\x03": "$"}[m.group(0)]), out)
    out = re.sub(r"\s*\n\s*", "</p><p>", out.strip())                     # a new line in the card text = a new paragraph
    out = f"<p>{out}</p>" if out else ""
    out = re.sub(r'<p>("[^<]*")</p>', r'<p class="flavor">\1</p>', out)      # a quoted line on its own = flavor text
    return lead + out

def is_short(rules):
    """Short text (up to two lines/paragraphs, e.g. a keyword line + one ability): centre it across as well as down."""
    words = re.sub(r"<[^>]+>", "", rules)
    return len(re.findall(r"<p[ >]", rules)) <= 2 and len(words) <= 110

def clear_html(channel):
    parts = []
    for tok in re.findall(r"\{([rgb])\}|(\|)", s(channel)):
        parts.append(gem_icons.svg(tok[0], 19, "#e6c46a", "pip") if tok[0] else "<em>|</em>")
    return f'<div class="clear"><b>CLEAR</b>{"".join(parts)}</div>'

# ---------------------------------------------------------------- art
HERO_ART_BOX = (60, 150, 702, 810)           # where the art sits on the old hero exports
PLAYER_ART_BOX = (58, 164, 704, 592)          # skills, auras, allies, ancestries
WEAPON_ART_BOX = (60, 194, 702, 624)
def art_for(c):
    hero = s(c["card_type"]) == "Hero"
    player = is_player(c)
    folder = os.path.join(ROOT, "art", "heroes" if hero else "players") if player else ART
    for ext in (".png", ".jpg", ".jpeg", ".webp"):
        p = os.path.join(folder, c["name"] + ext)
        if os.path.exists(p): return p
    src = os.path.join(ROOT, s(c["source_file"]))
    if not os.path.exists(src): return None
    box = HERO_ART_BOX if hero else WEAPON_ART_BOX if s(c["card_type"]) == "Weapon" else PLAYER_ART_BOX if player else OLD_ART_BOX
    crop = Image.open(src).convert("RGB").resize((762, 1067)).crop(box)
    r, g, b = crop.resize((80, 57)).split()
    lo = ImageChops.darker(r, ImageChops.darker(g, b))          # darkest channel per pixel
    white = sum(lo.histogram()[233:]) / (80 * 57)
    if white > 0.30:                                   # the old placeholder silhouette on white: no real art yet
        return None
    if s(c["card_type"]) == "Weapon":                  # the grey "I" panel on the old weapon exports is not art
        return None
    os.makedirs(folder, exist_ok=True)
    p = os.path.join(folder, c["name"] + ".png"); crop.save(p, optimize=True)
    return p

def framed_path(root, source_file):
    """cards/encounters/X/Name x2.png -> <root>/cards/framed/encounters/X/Name x2.png (build.py uses the same rule)."""
    rel = s(source_file).replace("\\", "/")
    rel = rel[len("cards/"):] if rel.startswith("cards/") else rel
    return os.path.join(root, "cards", "framed", rel)

PLAYER_SETS = set()                           # filled in main(): sets with the player back (not loot)
def is_player(c): return s(c["set"]) in PLAYER_SETS

# header colour per class / subclass set (top, bottom of the gradient)
PLAYER_HEAD = {
    "CHR": ("#5a4a2a", "#241c0e"), "ANC": ("#56603a", "#1f2414"),
    "MAG": ("#33508f", "#141d3a"), "MAG-FIR": ("#a04c17", "#3d1907"), "MAG-ICE": ("#3a7f99", "#10303d"),
    "WAR": ("#6a5238", "#2a1d12"), "WAR-BLD": ("#7c2b4c", "#2c0e1b"), "WAR-IRC": ("#56636f", "#1c2228"),
    "ROG": ("#36504c", "#121c1b"), "ROG-ASN": ("#4a2f5e", "#1a1022"), "ROG-OUT": ("#8a6a2a", "#352710"),
    "PRI": ("#9a8650", "#3e3418"), "PRI-ANO": ("#5d7d9c", "#1e2c3a"), "PRI-SER": ("#4f8a6a", "#173024"),
    "DRG": ("#8a5a1a", "#352006"), "DRG-BRD": ("#5e3a6e", "#22122a"), "DRG-SCB": ("#6e2a3a", "#2a0e16"),
}
# Aggro: a blocky red "!" at the left of the header
AGGRO = ('<svg class="aggro" width="21" height="45" viewBox="0 0 24 52" aria-label="Aggro" style="flex-shrink:0;margin:0 -2px 0 -4px;'
         'filter:drop-shadow(0 2px 2px rgba(0,0,0,.7))">'
         '<path d="M4 2.5H20L17 34H7Z" fill="#ff1414" stroke="#120c07" stroke-width="3" stroke-linejoin="round"/>'
         '<path d="M7.2 5.5H12L11 30.5H9.2Z" fill="#ff8a7a" opacity=".55"/>'
         '<rect x="5.5" y="38.5" width="13" height="11" fill="#ff1414" stroke="#120c07" stroke-width="3" stroke-linejoin="round"/></svg>')
HOURGLASS = ('<svg width="38" height="38" viewBox="0 0 24 24" aria-hidden="true">'   # solid hourglass silhouette, faint behind the number
             '<path d="M5.5 2h13v2c0 4-4.5 6-4.5 8s4.5 4 4.5 8v2h-13v-2c0-4 4.5-6 4.5-8S5.5 8 5.5 4z" fill="#e6c46a"/></svg>')
ROMAN = {1: "I", 2: "II", 3: "III", 4: "IV"}

HERO_HEALTH = 10
HERO_CLASS = {"CHR-MAG": "mage", "CHR-WAR": "warrior", "CHR-ROG": "rogue", "CHR-PRI": "priest", "CHR-DRG": "dragonheart"}

# ---------------------------------------------------------------- one card
def card_html(c, set_name):
    kind = s(c["card_type"])
    ti = type_info(s(c["traits"]), kind)
    horde = kind == "Enemy" and ("Horde" in s(c["name"]) or re.search(r"(?i)\b(reinforce|horde)\b", s(c["keywords"])))
    cls = {"Enemy": "horde" if horde else "enemy", "Event": "event", "Obstacle": "obstacle",
           "Hero": "hero " + HERO_CLASS.get(s(c["id"]), "")}.get(kind, "event")
    name = html.escape(s(c["name"]))
    tl = rank_svg(ti["rank"]) if ti["rank"] else ""
    tl += f'<span class="t">{html.escape(ti["type"])}</span>'
    right = ""
    if kind == "Enemy":
        hp = s(c["health"]) or "–"
        acts = s(c["power"]) in ("", "0") and re.search(r"\bAct\s-", s(c["text"]))
        power = (f'<div class="power act" title="Acts">{STAR}</div>' if acts else
                 f'<div class="power">{SWORD}<span>{html.escape(s(c["power"]) or "0")}</span></div>')
        right = (f'<div class="stats">{power}'
                 f'<div class="health">{SHIELD.format(fill="#2f5fb0" if horde else "#a82a24")}'
                 f'<span class="{"small" if len(hp) > 2 else ""}">{html.escape(hp)}</span></div></div>')
    elif kind == "Weapon":                    # starting weapons, laid out like the loot weapons (tier I, power 1)
        right = f'<div class="stats"><div class="power">{SWORD}<span>1</span></div></div>'
    elif kind == "Hero":                      # heroes start at 10 health
        tl = f'<span class="t">Hero \u2014 {html.escape(s(c["traits"]) or s(c["name"]))}</span>'
        right = (f'<div class="stats"><div class="health">{SHIELD.format(fill="#a82a24")}'
                 f'<span>{HERO_HEALTH}</span></div></div>')
    elif kind == "Obstacle" and s(c["channel"]):
        right = clear_html(c["channel"])
    art = art_for(c)
    text = c["text"]
    if kind == "Weapon":                      # "Weapon I. Activate: recycle a card - 1{r}." -> the loot wording
        text = re.sub(r"^Weapon [IV]+\.\s*", "", s(text))
        text = re.sub(r"(?i)^Activate:\s*recycle a card - 1\{r\}\.?$", "Activate - Recycle a card: Deal its Power to an enemy.", text)
        tl = f'<span class="t">{html.escape(s(c["traits"]))} \u00b7 Tier I</span>'
    rules = rules_html(text, c["keywords"], c["name"])
    badge = AGGRO if "aggro" in s(c["keywords"]).lower() else ""
    style = ""
    if is_player(c) and kind != "Hero":
        cls = "player" + (" weapon" if kind == "Weapon" else "")
        top, bot = PLAYER_HEAD.get(s(c["set"]), PLAYER_HEAD["CHR"])
        if kind != "Weapon": style = f'<style>.head{{background:linear-gradient(180deg,{top},{bot})}}</style>'
    art_html = (f'<img src="file://{art}">' if art else f'<div class="ph">{PICTURE}<span>ART</span></div>')
    lasting = re.search(r"(?i)\bLasting\s+(\d+)\{([rgb])\}", s(c["keywords"]))
    if lasting and not right:                 # counter well for Lasting cards, top right: put the counters here; the gem says what it scales with
        right = (f'<div class="lasting" title="Lasting"><div class="well">{HOURGLASS}<span>{lasting.group(1)}</span></div>'
                 f'<div class="lgem">{gem_icons.svg(lasting.group(2), 22)}</div></div>')
    art_cls = "art"
    if kind == "Weapon" and not art:
        art_cls, art_html = 'art loot" style="--tint:#59606a', "<span>I</span>"
    return f"""<!doctype html><html><head><meta charset="utf-8"><link rel="stylesheet" href="frame.css">{style}</head><body>
<div class="card {cls}" id="card">
  <div class="head">{badge}<div class="titles"><div class="name" id="name">{name}</div><div class="typeline">{tl}</div></div>{right}</div>
  <div class="{art_cls}">{art_html}</div>
  <div class="rule"><div class="l"></div><div class="d"></div><div class="o"></div><div class="d"></div><div class="l"></div></div>
  <div class="text{' short' if is_short(rules) else ''}" id="text">{rules}</div>
  <div class="foot"><span>{html.escape(set_name)}</span><span>{html.escape(s(c["id"]))}</span></div>
</div></body></html>"""

FIT = """() => {
  const n = document.getElementById('name');
  let f = 19; while (n.scrollWidth > n.clientWidth && f > 13) { f -= 0.5; n.style.fontSize = f + 'px'; }
  const t = document.getElementById('text');
  f = 19; while (t.scrollHeight > t.clientHeight && f > 11) { f -= 0.5; t.style.fontSize = f + 'px'; }
  return { name: n.scrollWidth <= n.clientWidth, text: t.scrollHeight <= t.clientHeight };
}"""

def main():
    from playwright.sync_api import sync_playwright
    wb = load_workbook(os.path.join(ROOT, "data", "journeys-cards.xlsx"), read_only=True)
    cards, sets = rows(wb["Cards"]), rows(wb["Sets"])
    set_by = {x["set"]: x for x in sets}
    PLAYER_SETS.update(x["set"] for x in sets if x.get("back") == "player" and not str(x["set"]).startswith("LOOT"))
    todo = [c for c in cards if (set_by.get(c["set"], {}).get("back") == "encounter" or is_player(c))
            and (not ONLY or c["id"] in ONLY)]
    tmp = os.path.join(FRAME, "_card.html")
    problems = []
    with sync_playwright() as p:
        browser = p.chromium.launch()
        page = browser.new_page(viewport={"width": 381, "height": 533}, device_scale_factor=2)
        for c in todo:
            with open(tmp, "w", encoding="utf-8") as f:
                f.write(card_html(c, s(set_by[c["set"]]["name"])))
            page.goto("file://" + tmp); page.evaluate("document.fonts.ready")
            fit = page.evaluate(FIT)
            if not all(fit.values()): problems.append(f'{c["id"]} {c["name"]}: {"name" if not fit["name"] else "text"} still too long')
            dest = framed_path(ROOT, c["source_file"])
            os.makedirs(os.path.dirname(dest), exist_ok=True)
            page.locator("#card").screenshot(path=dest, omit_background=True)
            print("rendered", c["id"], c["name"])
        browser.close()
    os.remove(tmp)
    for line in problems: print("CHECK:", line)

if __name__ == "__main__":
    main()
