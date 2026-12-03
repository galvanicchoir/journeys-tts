"""Scaling symbols for rules text, drawn like the gems (inline SVG, gem-sized).

  {T}  crown  - the Tier of the content you're playing (1-4).  "Take {T} damage."
  {P}  party  - the number of players / heroes.               "Summon {P} Goblins."

Solid dark ink, no letter inside. The party's front figure has a parchment outline so it separates
from the two behind it (pass outline= for a dark background)."""
INK = "#2c1f14"
PARCH = "#efe4c8"

def crown(size=28, ink=INK):
    return (f'<svg class="scale" width="{size}" height="{size}" viewBox="0 0 24 24" aria-label="Tier">'
            f'<path d="M1.5 7l5 4L12 2.5l5.5 8.5 5-4-1.8 12.2H3.3z" fill="{ink}"/>'
            f'<rect x="3.3" y="20.2" width="17.4" height="2.6" rx=".7" fill="{ink}"/></svg>')

def party(size=28, ink=INK, outline=PARCH):
    return (f'<svg class="scale" width="{size}" height="{size}" viewBox="0 0 24 24" aria-label="Players">'
            f'<circle cx="6.4" cy="5.6" r="3.5" fill="{ink}"/><circle cx="17.6" cy="5.6" r="3.5" fill="{ink}"/>'
            f'<path d="M0 18c0-4.6 2.8-7.6 6.4-7.6s6.4 3 6.4 7.6zM11.2 18c0-4.6 2.8-7.6 6.4-7.6S24 13.4 24 18z" fill="{ink}"/>'
            f'<circle cx="12" cy="10.2" r="4.1" fill="{ink}" stroke="{outline}" stroke-width="1.4"/>'
            f'<path d="M4.4 23.6c0-5.1 3.3-8.2 7.6-8.2s7.6 3.1 7.6 8.2z" fill="{ink}" stroke="{outline}" stroke-width="1.4"/></svg>')

def svg(sym, size=28):
    return crown(size) if sym == "T" else party(size)
