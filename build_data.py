# Cách dùng: python tools/build_data.py ngan_hang.xlsx  (chạy ở thư mục gốc, tạo data.js)
import sys, json, collections, openpyxl
SHARED = ['LAW','ATM','MET','NAV','ACFT','HUM','EQPS','PEN']
RATINGS = ['ADC','APP','APS','APRC','ACP','ACS']
wb = openpyxl.load_workbook(sys.argv[1], read_only=True, data_only=True)
bank = []
for s in SHARED + RATINGS:
    head = None
    for r in wb[s].iter_rows(values_only=True):
        r = r[1:]  # cột A để trống trong file Excel
        if r and r[0] == 'Item ID': head = r; continue
        if not head or not r or not str(r[0] or '').startswith(s + '-'): continue
        d = dict(zip(head, r))
        group = str(d['Syllabus group'])
        g = group[:6] if s == 'LAW' else group.split()[0] if s in RATINGS else s
        bank.append(dict(id=d['Item ID'], s=s, g=g, f=int(d['Form']), p=int(d['Position']),
            q=str(d['Question']), o=[str(d['Option ' + x]) for x in 'ABCD'], k='ABCD'.index(d['Key']),
            e=str(d['Explanation'] or ''), ref=str(d['Reference'] or ''), t=str(d['Topic'] or '')))
for r in RATINGS:
    forms = [collections.Counter(x['g'] for x in bank if x['f'] == f and x['s'] in SHARED + [r]) for f in range(1, 11)]
    print(r, 'số câu mỗi đề:', [sum(c.values()) for c in forms], '| matrix 10 đề giống nhau:', all(c == forms[0] for c in forms))
print('Tổng:', len(bank), '| trùng ID:', len(bank) - len({x['id'] for x in bank}))
open('data.js', 'w', encoding='utf-8').write('window.BANK=' + json.dumps(bank, ensure_ascii=False, separators=(',', ':')) + ';')
