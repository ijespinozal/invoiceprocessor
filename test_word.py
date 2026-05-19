import sys, os
sys.path.insert(0, '.')
from core.word_invoice_parser import WordInvoiceParser

word_dir = r'C:\Users\Israel\Documents\Python\test\DOCUMENTOS'
files = sorted(f for f in os.listdir(word_dir) if f.lower().endswith(('.docx', '.doc')))

parser = WordInvoiceParser()
for fname in files:
    fpath = os.path.join(word_dir, fname)
    print('=== ' + fname + ' ===')
    try:
        result = parser.parse(fpath)
        print('  seller: ' + repr(result.seller_name))
        print('  items : ' + str(len(result.items)))
        for i, item in enumerate(result.items):
            desc_str = str(item.description_short)[:55]
            line = ('  ' + str(i).rjust(2) + ': qty=' + str(item.quantity)
                    + ' unit=' + str(item.unit_price)
                    + ' total=' + str(item.total_price)
                    + ' | brand=' + repr(item.brand)
                    + ' model=' + repr(item.model)
                    + ' | desc=' + repr(desc_str))
            print(line)
    except Exception as e:
        import traceback
        print('  ERROR: ' + str(e))
        traceback.print_exc()
    print()
