"""Bounded English inventory requests. No network or stock writes."""
import re
import sqlite3
from contextlib import closing
from datetime import date, timedelta

NUMBERS = 'zero one two three four five six seven eight nine ten eleven twelve'.split()
REFERENCES = {'it', 'this', 'these', 'those', 'them', 'that', 'this one', 'the same model'}


def product(text, context):
    text = re.sub(r' (?:screens?|lcds?|units?|pieces?)$', '', text, flags=re.I)
    if text.lower() in REFERENCES:
        if not context:
            raise ValueError('Check one exact model first, or include its code.')
        return context
    return text


def interpret(raw, context=None):
    text = ' '.join(raw.split()).rstrip('.?!')
    text = re.sub(r'^please ', '', text, flags=re.I)
    lower = text.lower()
    if lower in ('how many are left', 'how many left', 'how many do we have'):
        return 'lookup', product('these', context)
    if lower in ('low stock', 'what needs restocking', 'what should i reorder',
                 'what products should i reorder', 'which products need restocking',
                 'what is low on stock', 'reorder', 'restock', 'show low stock'):
        return 'low', ''
    if lower in ('history', 'show history', 'show transactions', 'stock history'):
        return 'history', ''
    if re.fullmatch(r"(?:show (?:me )?)?(?:today's |this week's )?(?:transactions|changes|history|everything that changed|what changed|stock changes|summary)(?: today| this week)?", lower):
        return 'summary', 'week' if 'week' in lower else 'today'
    if re.match(r'^(?:(?:i|we) )?(add|remove|received|sold)\b', lower):
        m = re.fullmatch(r'(?:(?:i|we) )?(add|remove|received|sold) ([a-z]+|[0-9]{1,6}) (?:more )?(?:units of |of )?(.+?)(?: today)?', text, re.I)
        if not m or '?' in raw:
            raise ValueError('Try “Received 5 DPA100” or “Sold 2 DPA100”.')
        verb, count, model = m.groups()
        count = count.lower()
        qty = NUMBERS.index(count) if count in NUMBERS else int(count) if count.isdigit() else 0
        if not qty or re.search(r'[,;+!?]|\b(and|or|except|not|unless|if|sold|received|remove|add)\b', model, re.I):
            raise ValueError('Use one positive whole quantity and one model per change.')
        action = 'add' if verb.lower() in ('add', 'received') else 'remove'
        return 'adjust', f'{action} {qty} {product(model, context)}'
    text = re.sub(r'^(?:stock(?: of)?|do (?:we|you) have|how many|what about|check stock for|is|are) ', '', text, flags=re.I)
    text = re.sub(r' (?:do we have|are left|left|available|in stock)$', '', text, flags=re.I)
    return 'lookup', product(text, context)


def summary(ledger, period):
    today = date.today()
    first = today - timedelta(days=today.weekday()) if period == 'week' else today
    title = 'This week' if period == 'week' else 'Today'
    if not ledger.version:
        return f'{title} · No local changes.'
    with closing(sqlite3.connect(ledger.path)) as db:
        rows = db.execute("""
            SELECT datetime(stamp,'localtime'),label,action,before_qty,after_qty
            FROM events WHERE date(stamp,'localtime') BETWEEN ? AND ?
            ORDER BY id DESC""", (first.isoformat(), today.isoformat())).fetchall()
    added = sum(new-old for _, _, act, old, new in rows if act in ('Add','Excel Receive'))
    removed = sum(old-new for _, _, act, old, new in rows if act in ('Remove','Excel Sell'))
    lines = [f'{title} · {len(rows)} local events',
             f'Added {added:g}  /  Removed {removed:g}', '']
    lines.extend(f'{stamp} · {act}\n{name} · {old:g} → {new:g}' for stamp, name, act, old, new in rows)
    return '\n'.join(lines)
