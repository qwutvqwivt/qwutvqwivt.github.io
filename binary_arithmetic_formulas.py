#!/usr/bin/env python3
"""Binary long arithmetic in the sk_pvz.xls style. Python 3; no packages.
Run: python binary_arithmetic.py 1101110 10100 -o binary_arithmetic.xlsx
Or run without arguments for interactive input. Accepts . or , as binary point.
"""
import argparse
import re
from collections import defaultdict
from dataclasses import dataclass
from fractions import Fraction
from xml.sax.saxutils import escape
from zipfile import ZipFile, ZIP_DEFLATED


@dataclass(frozen=True)
class Formula:
    expression: str
    cached: object


def parse_binary(text):
    text = text.strip().replace(',', '.')
    if not re.fullmatch(r'[01]+(?:\.[01]+)?', text):
        raise ValueError('Enter unsigned binary digits, optionally with a point (e.g. 101.01).')
    whole, _, frac = text.partition('.')
    whole = whole.lstrip('0') or '0'
    return whole + frac, len(frac)


def with_point(bits, places):
    bits = bits.zfill(places + 1)
    return bits[:-places] + ',' + bits[-places:] if places else bits


def decimal_text(value):
    # Exact terminating decimal for dyadic fractions, without float rounding.
    if value < 0:
        return "-" + decimal_text(-value)
    numerator, denominator = value.numerator, value.denominator
    n = denominator.bit_length() - 1
    digits = str(numerator * 5**n).zfill(n + 1)
    return (digits[:-n] + '.' + digits[-n:]).rstrip('0').rstrip('.') if n else digits


def multiply(a, b):
    """Return each shifted partial product, incoming carries and final bits.
    Arrays indexed from the right (least significant bit first).
    """
    width = len(a) + len(b)
    partials = [[0] * shift + [int(x) * int(bit) for x in reversed(a)]
                for shift, bit in enumerate(reversed(b))]
    result, carries = [], [0] * width
    for k in range(width):
        total = carries[k] + sum(row[k] for row in partials if k < len(row))
        result.append(total % 2)
        if k + 1 < width:
            carries[k + 1] = total // 2
        else:
            assert total < 2
    bits = ''.join(str(bit) for bit in reversed(result)).lstrip('0') or '0'
    if int(bits, 2) != int(a, 2) * int(b, 2):
        raise ArithmeticError("Multiplication check failed")
    return partials, carries, bits


def col_name(n):
    name = ''
    while n:
        n, rem = divmod(n - 1, 26)
        name = chr(65 + rem) + name
    return name


# Minimal standard XLSX styles. The original workbook uses Arial, narrow
# columns, gray/blue-gray partial products, yellow fractional-example result.
STYLES = '''<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="2"><font><sz val="10"/><name val="Arial"/></font><font><b/><sz val="10"/><name val="Arial"/></font></fonts>
<fills count="5"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFCCCCCC"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFB3CAC7"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/><bgColor indexed="64"/></patternFill></fill></fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="6">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="0" fillId="2" borderId="0" xfId="0" applyFill="1"/>
<xf numFmtId="0" fontId="0" fillId="3" borderId="0" xfId="0" applyFill="1"/>
<xf numFmtId="0" fontId="0" fillId="4" borderId="0" xfId="0" applyFill="1"/>
<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="center"/></xf>
</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'''


def add(a, b):
    """Right-to-left addition; carries[k] is the carry INTO column k."""
    width = max(len(a), len(b)) + 1
    a, b = a.zfill(width)[::-1], b.zfill(width)[::-1]
    result, carries = [], [0] * width
    for k in range(width):
        total = int(a[k]) + int(b[k]) + carries[k]
        result.append(total % 2)
        if k + 1 < width:
            carries[k+1] = total // 2
        elif total >= 2:
            raise ArithmeticError('Unexpected addition overflow')
    return carries, ''.join(map(str, result[::-1])).lstrip('0') or '0'


def subtract(a, b):
    """Magnitude subtraction, a >= b. borrows[k]=1 if k borrows from k+1.
    The next column must repay that borrow, even across a chain of zeros.
    """
    if int(a, 2) < int(b, 2):
        raise ValueError('Magnitude subtraction requires a >= b')
    width = max(len(a), len(b))
    a, b = a.zfill(width)[::-1], b.zfill(width)[::-1]
    borrows, result, debt = [0]*width, [], 0
    for k in range(width):
        digit = int(a[k]) - int(b[k]) - debt
        borrows[k] = int(digit < 0)
        result.append(digit + 2*borrows[k])
        debt = borrows[k]
    if debt:
        raise ArithmeticError('Unexpected subtraction underflow')
    return borrows, ''.join(map(str, result[::-1])).lstrip('0') or '0'


def expand(bits, places, sign=1):
    """Independent exact positional expansion, not a binary string conversion."""
    return sign * sum((int(bit)*Fraction(2)**(len(bits)-places-i-1)
                       for i, bit in enumerate(bits)), Fraction(0))


def calculations(first, second):
    a, fa = parse_binary(first)
    b, fb = parse_binary(second)
    if len(a)+len(b)>250:
        raise ValueError('Use at most 250 binary digits combined.')
    av, bv = Fraction(int(a,2),2**fa), Fraction(int(b,2),2**fb)
    places = max(fa,fb)
    aa, bb = a+'0'*(places-fa), b+'0'*(places-fb)
    ac, ab = add(aa,bb)
    negative = av < bv
    sa,sb = (bb,aa) if negative else (aa,bb)
    sc, ss = subtract(sa,sb)
    mp,mc,mb = multiply(a,b)
    items = [
        dict(name='Sudėtis', op='+', bits=ab, places=places, sign=1,
             expected=av+bv, marks=ac, operands=(aa,bb)),
        dict(name='Daugyba', op='*', bits=mb, places=fa+fb, sign=1,
             expected=av*bv, marks=mc, partials=mp, operands=(a,b)),
        dict(name='Atimtis', op='-', bits=ss, places=places, sign=-1 if negative else 1,
             expected=av-bv, marks=sc, operands=(sa,sb)),
    ]
    for item in items:
        item['bits']=item['bits'].zfill(item['places']+1)
        value=expand(item['bits'],item['places'],item['sign'])
        item['value']=value
        item['binary']=('-' if item['sign']<0 else '')+with_point(item['bits'],item['places'])
        # Independently check the result against exact rational arithmetic.
        if value != item['expected']:
            raise ArithmeticError(f"{item['name']}: decimal arithmetic check failed")
        # Check each column equation, including the final carry / borrow.
        x,y=item['operands']; marks=item['marks']; op=item['op']
        bit=lambda t,k:int(t[-1-k]) if k<len(t) else 0
        for k,m in enumerate(marks):
            out=marks[k+1] if k+1<len(marks) else 0
            result=bit(item['bits'],k)
            if op=='+':
                lhs=bit(x,k)+bit(y,k)+m; rhs=result+2*out
            elif op=='*':
                lhs=sum(row[k] for row in item['partials'] if k<len(row))+m; rhs=result+2*out
            else:
                lhs=bit(x,k)+2*m-bit(y,k)-(marks[k-1] if k else 0); rhs=result
            if lhs!=rhs:
                raise ArithmeticError(f"{item['name']}: column {k} check failed")
        item['checked']=True
    return a,fa,b,fb,av,bv,items


def make_sheet(a,fa,b,fb,av,bv,item):
    cells=defaultdict(dict)
    def put(r,c,value=None,style=0):
        cells[r][c]=(value,style)
    op, bits, places, marks=item['op'],item['bits'],item['places'],item['marks']
    x,y=item['operands']
    # Summary is kept separate from the narrow digit columns.
    put(1,1,'Veiksmai dvejetainėje skaičiavimo sistemoje: '+item['name'])
    for c,label,binary,value in [(1,'A',with_point(a,fa),av),(2,'B',with_point(b,fb),bv),(3,'A '+op+' B',item['binary'],item['value'])]:
        put(2,c,label,4);put(3,c,decimal_text(value)+'(10)');put(4,c,binary+'(2)')
    width=max(len(x),len(y),len(bits),len(marks),places+1)
    left=6; right=left+width-1
    def digits(row, operand, frac=places, end=right, fill=0):
        for k,bit in enumerate(reversed(operand)):
            put(row,end-k,int(bit),1 if k<frac else fill)
    def result(row):
        for c in range(left,right+1):put(row,c,None,1)
        digits(row,bits,places,fill=3 if places else 1)
    def carry_rows(row):
        put(row,4,'Perkėlimai →')
        for k,n in enumerate(marks):
            for i in range(n):put(row+i,right-k,1)
        return row+max(1,max(marks))
    if op=='*':
        operand_rows=(3,4)
        operand_ends=(right+fa,right+fb)
        # Match the original: align the input integer parts, then multiply
        # the raw digit strings in the shaded long-multiplication block.
        digits(3,a,fa,right+fa);digits(4,b,fb,right+fb)
        put(4,right+fb-len(b),'*',5)
        partial_style=1 if places else 2
        for shift,row in enumerate(item['partials']):
            r=5+shift
            for c in range(left,right+1):put(r,c,None,partial_style)
            for k in range(shift,len(row)):put(r,right-k,row[k],partial_style)
            if shift==1:put(r,right-len(a)-shift,'+',5)
        r=5+len(item['partials']);result(r)
        result_row=r; carry_start=r+1
        note=carry_rows(carry_start)+1
        put(note,4,'Each 1 = one carry into the column above; stacked 1s are added.')
        if places:put(note+1,4,f'Fractional digits: {fa} + {fb} = {places}. Gray digits are fractional; multiply without the point.')
    elif op=='+':
        operand_rows=(3,4);operand_ends=(right,right)
        result_row=5;carry_start=6
        digits(3,x);digits(4,y);put(4,right-len(y),'+',5)
        result(result_row);note=carry_rows(carry_start)+1
        put(note,4,'Each 1 is a carry into the column above, including the final carry.')
        if places:put(note+1,4,'Gray digits are fractional. Shorter fractions are padded with zeros.')
    else:
        # Original subtraction uses two stacked 1s over a receiving column:
        # a borrow from its left is worth 10₂ (two units) in this column.
        put(3,4,'Skolinimasis →')
        for k,n in enumerate(marks):
            if n:
                put(3,right-k,1);put(4,right-k,1)
        operand_rows=(5,6);operand_ends=(right,right)
        result_row=7
        digits(5,x);digits(6,y);put(6,right-len(y),'-',5)
        result(result_row)
        note=9
        put(note,4,'Two stacked 1s = 10₂ borrowed from the column to the left.')
        put(note+1,4,'Every lending column gives up one unit; all chained borrows are shown.')
        if item['sign']<0:
            put(8,4,'A < B: B - A shown; negate the magnitude.',4)
            put(12,4,'Signed result: '+item['binary'],4)
        if places:put(note+2,4,'Gray digits are fractional. Shorter fractions are padded with zeros.')
    # Live checks refer to the displayed digits, not Python's stored answers.
    table_col=left+width+max(fa,fb,places)+2
    verify=note+5
    def ref(row,col):return f'{col_name(col)}{row}'
    def formula(row,col,expression,cached,style=0):
        put(row,col,Formula(expression,cached),style)
    def operand_ref(which,k):
        operand=(x,y)[which]
        if k>=len(operand) or k<0:return '0'
        return ref(operand_rows[which],operand_ends[which]-k)
    def bit_ref(k):return ref(result_row,right-k) if 0<=k<width else '0'
    def weighted_operand(which,frac):
        operand=(x,y)[which]
        return '+'.join(f'{operand_ref(which,k)}*2^({k-frac})' for k in range(len(operand)))
    def carry(k):
        if not 0<=k<width:return '0'
        return f'SUM({ref(carry_start,right-k)}:{ref(carry_start+max(1,max(marks))-1,right-k)})'
    def borrow(k):
        if not 0<=k<width:return '0'
        return f'SUM({ref(3,right-k)}:{ref(4,right-k)})'
    put(verify-1,table_col,'Patikrinimas (2 → 10)',4)
    for j,label in enumerate(['Bit','Base','Power','Value']):put(verify,table_col+j,label,4)
    r=verify+1; first_contribution=r
    for k in range(width-1,-1,-1):
        power=k-places
        if power==-1:put(r,table_col,',');r+=1
        digit=int(bits[-1-k]) if k<len(bits) else 0
        contribution=digit*Fraction(2)**power
        formula(r,table_col,bit_ref(k),digit)
        put(r,table_col+1,2);put(r,table_col+2,power)
        formula(r,table_col+3,f'{ref(r,table_col)}*{ref(r,table_col+1)}^{ref(r,table_col+2)}',float(contribution))
        r+=1
    put(r,table_col+2,'=',4)
    formula(r,table_col+3,f'SUM({ref(first_contribution,table_col+3)}:{ref(r-1,table_col+3)})',float(abs(item['value'])),4)
    total=ref(r,table_col+3)
    # Use actual operand cells, with the original order restored for A < B.
    f1,f2=(fa,fb) if op=='*' else (places,places)
    first_expr,second_expr=weighted_operand(0,f1),weighted_operand(1,f2)
    if item['sign']<0:first_expr,second_expr=second_expr,first_expr
    check_row=r+2
    labels=['A (decimal, from digits):','B (decimal, from digits):','Binary result converted to decimal:','Independent decimal calculation:','Arithmetic check:','Column carry / borrow check:']
    for j,label in enumerate(labels):put(check_row+j,4,label,4 if j>=4 else 0)
    value_col=table_col+3
    formula(check_row,value_col,first_expr,float(av))
    formula(check_row+1,value_col,second_expr,float(bv))
    formula(check_row+2,value_col,('-' if item['sign']<0 else '')+total,float(item['value']))
    formula(check_row+3,value_col,f'{ref(check_row,value_col)}{op}{ref(check_row+1,value_col)}',float(item['expected']))
    # Decimal Excel arithmetic is not arbitrary precision; use exact local
    # column identities below even when the decimal comparison is too large.
    exact_excel=(len(a)+len(b)<=49 if op=='*' else width<=49)
    if exact_excel:
        expr=f'IFERROR(IF({ref(check_row+2,value_col)}={ref(check_row+3,value_col)},"PASS","FAIL"),"FAIL")'
        formula(check_row+4,value_col,expr,'PASS',4)
    else:
        formula(check_row+4,value_col,'IF(1=1,"PRECISION LIMIT","FAIL")','PRECISION LIMIT',4)
        put(check_row+7,4,'Decimal comparison may round; exact column checks and Python checks still apply.')
    # Each row verifies one binary column, from least significant to most.
    # Multiplication also verifies every displayed partial product against
    # the corresponding two operand digits. All tests are small integers.
    detail=check_row+9
    for j,label in enumerate(['Power','Column check','Partial products','Status']):put(detail,table_col+j,label,4)
    def valid_digit(address):return f'OR({address}=0,{address}=1)'
    def valid_mark_range(start,end,col):
        area=f'{ref(start,col)}:{ref(end,col)}'
        return f'COUNTIF({area},1)=COUNTA({area})'
    for k in range(width):
        rr=detail+1+k;c=right-k
        out=bit_ref(k)
        tests=[valid_digit(out),valid_digit(operand_ref(0,k)),valid_digit(operand_ref(1,k))]
        if op=='+':
            tests += [f'{operand_ref(0,k)}+{operand_ref(1,k)}+{carry(k)}={out}+2*{carry(k+1)}',f'{carry(k)}<=1',valid_mark_range(carry_start,carry_start+max(1,max(marks))-1,c)]
            if k==0:tests.append(f'{carry(k)}=0')
        elif op=='*':
            tests += [f'SUM({ref(5,c)}:{ref(result_row-1,c)})+{carry(k)}={out}+2*{carry(k+1)}',valid_mark_range(carry_start,carry_start+max(1,max(marks))-1,c)]
            if k==0:tests.append(f'{carry(k)}=0')
        else:
            tests += [f'{operand_ref(0,k)}+{borrow(k)}-{operand_ref(1,k)}-{borrow(k-1)}/2={out}',f'OR({borrow(k)}=0,{borrow(k)}=2)',valid_mark_range(3,4,c)]
            if k==width-1:tests.append(f'{borrow(k)}=0')
        put(rr,table_col,k-places)
        formula(rr,table_col+1,'IFERROR(IF(AND('+','.join(tests)+'),"PASS","FAIL"),"FAIL")','PASS')
        if op=='*':
            # Sum includes every partial row; a cell outside the shifted
            # product must remain empty/zero (the printed + is text).
            partial_tests=[]
            for shift,partial in enumerate(item['partials']):
                address=ref(5+shift,c)
                if shift<=k<len(partial):
                    partial_tests.append(f'{address}={operand_ref(0,k-shift)}*{operand_ref(1,shift)}')
                elif shift==1 and k==len(a)+shift:
                    partial_tests.append(f'{address}="+"')
                else:
                    partial_tests.append(f'{address}=0')
            # AND has a 255-argument limit; the script accepts <=250 bits.
            formula(rr,table_col+2,'IFERROR(IF(AND('+','.join(partial_tests)+'),"PASS","FAIL"),"FAIL")','PASS')
            expr=f'IF(AND({ref(rr,table_col+1)}="PASS",{ref(rr,table_col+2)}="PASS"),"PASS","FAIL")'
        else:expr=f'{ref(rr,table_col+1)}'
        formula(rr,table_col+3,expr,'PASS')
    status_range=f'{ref(detail+1,table_col+3)}:{ref(detail+width,table_col+3)}'
    formula(check_row+5,value_col,f'IF(COUNTIF({status_range},"PASS")={width},"PASS","FAIL")','PASS',4)
    put(check_row+6,4,'Checks recalculate when digits or carry/borrow marks change; steps themselves are static.')
    def cell_xml(r,c,value,style):
        ref=f'{col_name(c)}{r}'
        if value is None:return f'<c r="{ref}" s="{style}"/>'
        if isinstance(value,Formula):
            kind=' t="str"' if isinstance(value.cached,str) else ''
            return f'<c r="{ref}" s="{style}"{kind}><f>{escape(value.expression)}</f><v>{escape(str(value.cached))}</v></c>'
        if isinstance(value,int):return f'<c r="{ref}" s="{style}"><v>{value}</v></c>'
        return f'<c r="{ref}" s="{style}" t="inlineStr"><is><t xml:space="preserve">{escape(str(value))}</t></is></c>'
    rows=''.join(f'<row r="{r}">'+''.join(cell_xml(r,c,*v) for c,v in sorted(row.items()))+'</row>' for r,row in sorted(cells.items()))
    widths=[max(14,len(with_point(a,fa))+4,len(decimal_text(av))+4),max(14,len(with_point(b,fb))+4,len(decimal_text(bv))+4),max(14,len(item['binary'])+4,len(decimal_text(item['value']))+4)]
    cols=''.join(f'<col min="{i}" max="{i}" width="{min(w,255)}" customWidth="1"/>' for i,w in enumerate(widths,1))
    cols+=f'<col min="4" max="4" width="19" customWidth="1"/><col min="5" max="{table_col-1}" width="2.5" customWidth="1"/><col min="{table_col}" max="{table_col+2}" width="17" customWidth="1"/><col min="{table_col+3}" max="{table_col+3}" width="{min(255,max(22,len(decimal_text(item["value"]))+3))}" customWidth="1"/>'
    return f'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="12.75"/><cols>{cols}</cols><sheetData>{rows}</sheetData></worksheet>'


def make_excel(first, second, output='binary_arithmetic.xlsx', operation='all'):
    a,fa,b,fb,av,bv,items=calculations(first,second)
    if operation!='all':items=[i for i in items if i['op']=={'add':'+','multiply':'*','subtract':'-'}[operation]]
    ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    pkg='http://schemas.openxmlformats.org/package/2006/relationships'
    sheets=''.join(f'<sheet name="{i["name"]}" sheetId="{n}" r:id="rId{n}"/>' for n,i in enumerate(items,1))
    overrides=''.join(f'<Override PartName="/xl/worksheets/sheet{n}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' for n in range(1,len(items)+1))
    relationships=''.join(f'<Relationship Id="rId{n}" Type="{rel}/worksheet" Target="worksheets/sheet{n}.xml"/>' for n in range(1,len(items)+1))
    content={
      '[Content_Types].xml':f'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>{overrides}<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>',
      '_rels/.rels':f'<Relationships xmlns="{pkg}"><Relationship Id="rId1" Type="{rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>',
      'xl/workbook.xml':f'<workbook xmlns="{ns}" xmlns:r="{rel}"><sheets>{sheets}</sheets><calcPr calcMode="auto" fullCalcOnLoad="1" forceFullCalc="1"/></workbook>',
      'xl/_rels/workbook.xml.rels':f'<Relationships xmlns="{pkg}">{relationships}<Relationship Id="rId{len(items)+1}" Type="{rel}/styles" Target="styles.xml"/></Relationships>',
      'xl/styles.xml':STYLES}
    for n,item in enumerate(items,1):content[f'xl/worksheets/sheet{n}.xml']=make_sheet(a,fa,b,fb,av,bv,item)
    with ZipFile(output,'w',ZIP_DEFLATED) as z:
        for name,xml in content.items():z.writestr(name,'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'+xml)
    return items


def self_test():
    import random
    rng=random.Random(42)
    cases=[('1101110','10100'),('1010110.001','100001'),('1000','1'),('1','1000'),('0','0'),('0.001','0.111'),('11111','11111'),('1.01','1.01'),('0.0','0.000'),('0.001','1'),('111.111','0.001')]
    for _ in range(1000):
        a,b=[with_point(format(rng.randrange(1<<rng.randint(1,28)),'b'),rng.randrange(12)) for _ in range(2)]
        cases.append((a,b))
    for a,b in cases:calculations(a,b)
    print(f'PASS: {len(cases)} input pairs; {3*len(cases)} operation checks and all column checks.')


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('a',nargs='?');parser.add_argument('b',nargs='?')
    parser.add_argument('-o','--output',default='binary_arithmetic.xlsx')
    parser.add_argument('--operation',choices=['all','add','multiply','subtract'],default='all')
    parser.add_argument('--self-test',action='store_true')
    args=parser.parse_args()
    if args.self_test:self_test();return
    try:
        a=args.a if args.a is not None else input('First binary: ')
        b=args.b if args.b is not None else input('Second binary: ')
        items=make_excel(a,b,args.output,args.operation)
    except (ValueError,OSError,ArithmeticError) as exc:parser.exit(1,f'Error: {exc}\n')
    for i in items:print(f'{a} {i["op"]} {b} = {i["binary"]} (2) = {decimal_text(i["value"])} (10) | PASS')
    print(f'Saved: {args.output}')


if __name__=='__main__':main()
