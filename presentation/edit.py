"""Export the archived v3 deck to Markdown or apply text changes to a new copy."""
import re
import sys
from pathlib import Path
from pptx import Presentation

here = Path(__file__).resolve().parent
original = here.parent / 'incoming/chatgpt/cognitive_harness_part1_roots_of_liberty_v3.pptx'
deck = Presentation(original)
md = here / 'slides.md'
fields = {}
lines = ['# Когнитивный скафандр · Часть I']
for i, slide in enumerate(deck.slides, 1):
    lines.append(f'<a id="s{i}"></a>\n\n## Слайд {i:02}')
    for shape in slide.shapes:
        if not shape.has_text_frame or not shape.text.strip():
            continue
        for j, par in enumerate(shape.text_frame.paragraphs):
            if not par.text:
                continue
            assert len(par.runs) == 1 and par.text == par.runs[0].text
            key = f'{i}.{shape.shape_id}.{j}'
            fields[key] = par.runs[0]
            lines.append(f'<!-- {key} -->\n{par.text}')
    notes = slide.notes_slide.notes_text_frame
    key = f'{i}.notes'
    fields[key] = notes
    lines.append(f'### Заметки докладчика\n\n<!-- {key} -->\n{notes.text}')

if sys.argv[1:] == ['--export']:
    with md.open('x', encoding='utf-8') as file:
        file.write('\n\n'.join(lines) + '\n')
elif len(sys.argv) == 2 and sys.argv[1].endswith('.pptx'):
    target = Path(sys.argv[1])
    seen = set()
    for block in re.split(r'(?m)^(?=<!-- |<a id=|## |### Заметки докладчика$)', md.read_text(encoding='utf-8')):
        if not block.startswith('<!-- '):
            continue
        label, _, value = block.partition('\n')
        key = label[5:-4]
        if key not in fields or key in seen:
            sys.exit('Проверь метку ' + label)
        seen.add(key)
        field = fields[key]
        if value.rstrip('\n') != field.text.rstrip('\n'):
            field.text = value.rstrip('\n')
    if seen != fields.keys():
        sys.exit('Пропущены метки ' + str(fields.keys() - seen))
    with target.open('xb') as file:
        deck.save(file)
else:
    sys.exit('python3 edit.py draft.pptx')
