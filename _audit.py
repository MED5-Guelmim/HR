"""Inspect the single grade used by all personnel, and all distinct disciplines."""
import re
with open('abdallahi.allal@taalim.ma_20260531.xml', 'r', encoding='utf-8') as f:
    xml = f.read()

def text_of(block, tag):
    if re.search(rf'<{tag}\s*/>', block): return ''
    m = re.search(rf'<{tag}[^>]*>([^<]*)</{tag}>', block)
    return m.group(1).strip() if m else ''

def find_blocks(name):
    return re.findall(rf'<{name}>.*</{name}>', xml, re.DOTALL)

# Find any R_GRADE block whose CD_GRADE matches at least one personnel CD_GRADE
used_grades = set()
for b in find_blocks('DATAIDENTIFPERSONNEL'):
    used_grades.add(text_of(b, 'CD_GRADE'))

print('Used CD_GRADE:', used_grades)
for b in find_blocks('R_GRADE'):
    cd = text_of(b, 'CD_GRADE')
    if cd in used_grades:
        print(f' CD={cd}')
        print(f'   LL_GRADE={text_of(b, "LL_GRADE")!r}')
        print(f'   LA_GRADE={text_of(b, "LA_GRADE")!r}')

# All disciplines used:
used_disc = {}
for b in find_blocks('DATAIDENTIFPERSONNEL'):
    cd = text_of(b, 'CD_DISCIP')
    used_disc.setdefault(cd, 0)
    used_disc[cd] += 1
print('\nDistinct CD_DISCIP in personnel:', len(used_disc))
for b in find_blocks('R_Discip'):
    cd = text_of(b, 'CD_Discip')
    if cd in used_disc:
        print(f' CD={cd}  cnt={used_disc[cd]}  FR={text_of(b,"LL_DISCIP")!r}  AR={text_of(b,"LA_DISCIP") or "(empty)"!r}')

# All distinct function codes used:
used_funcs = {}
for b in find_blocks('DATAIDENTIFPERSONNEL'):
    cd = text_of(b, 'CD_LAST_FONC')
    used_funcs.setdefault(cd, 0)
    used_funcs[cd] += 1
print('\nDistinct CD_LAST_FONC in personnel:', len(used_funcs))
for b in find_blocks('R_FONCT'):
    cd = text_of(b, 'CD_Fonc')
    if cd in used_funcs:
        print(f' CD={cd}  cnt={used_funcs[cd]}  FR={text_of(b,"LL_FONCT")!r}  AR={text_of(b,"LA_Fonc") or "(empty)"!r}')
