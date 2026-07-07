import sys; sys.stdout.reconfigure(encoding='utf-8')
from pypdf import PdfReader
r = PdfReader(r'C:\Users\Aryan\OneDrive\Desktop\ClearMedi_AI_Voice_Agent_Action_Plan.pdf')
print('Pages:', len(r.pages))
full = ' '.join(p.extract_text() for p in r.pages)
for word in ['PDCM', 'CPMH', 'Prepared for', 'Prepared by', 'aryan.srivastava']:
    print(f'  "{word}": {full.count(word)} occurrences')
# Show page 1 start
lines = [l.strip() for l in r.pages[0].extract_text().split('\n') if l.strip()]
print('\n-- Page 1 top --')
for l in lines[:12]: print(' ', l)
