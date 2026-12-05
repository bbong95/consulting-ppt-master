"""Conservative read-only arithmetic audit of explicit OOXML numeric cells.

This is NOT an Excel evaluator. Only arithmetic whose inputs, intermediate values
and result are exactly representable binary numbers, with at most 15 significant
base-ten digits and bounded magnitudes, is examined. Missing cells, nonnumeric
values, formula variants, other functions and approximate arithmetic are review
items, never inferred. No formulas, macros, external links or programs execute.
"""
from __future__ import annotations
import collections,re,math
from decimal import Decimal,InvalidOperation
from fractions import Fraction
from openpyxl.formula.tokenizer import Tokenizer,TokenizerError
from openpyxl.utils.cell import range_boundaries,get_column_letter

MAX_RANGE=4096
MAX_DEPTH=32
MAX_TOKENS=512
MAX_STEPS=200000
NUMERIC=re.compile(r'[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d{1,3})?')
ADDRESS=r'\$?[A-Z]{1,3}\$?[1-9][0-9]{0,6}'
RANGE=re.compile(rf'{ADDRESS}(?::{ADDRESS})?',re.I)
class Review(ValueError):pass

def checked(value):
    if abs(value)>10**15 or value.denominator>2**40 or value.denominator & (value.denominator-1):raise Review('outside exact numeric audit domain')
    if Fraction.from_float(float(value))!=value:raise Review('inexact binary arithmetic')
    # Exact finite decimal representation, never round to assert equivalence.
    n=value.numerator*(5**(value.denominator.bit_length()-1))
    if len(str(abs(n)).rstrip('0'))>15:raise Review('outside 15-significant-digit audit domain')
    return value

def number(s):
    if not isinstance(s,str) or len(s)>64 or not NUMERIC.fullmatch(s):raise Review('unsupported numeric literal')
    try:d=Decimal(s)
    except InvalidOperation as e:raise Review('invalid numeric literal') from e
    if not d.is_finite() or (d and not -40<=d.adjusted()<=15):raise Review('outside numeric magnitude domain')
    return checked(Fraction(d))

def decimal_string(value):
    k=value.denominator.bit_length()-1
    n=str(abs(value.numerator)*5**k).zfill(k+1)
    return ('-' if value<0 else '')+(n if not k else (n[:-k]+'.'+n[-k:]).rstrip('0').rstrip('.'))

class Audit:
    def __init__(self,cells):
        self.cells={};self.sheets={};self.memo={};self.active=set();self.steps=0
        for c in cells:
            sheet=c['sheet'];fold=sheet.casefold();prior=self.sheets.setdefault(fold,sheet)
            if prior!=sheet:raise Review('ambiguous case-insensitive sheet names')
            key=(sheet,c['address'].upper())
            if key in self.cells:raise Review('duplicate cell identity')
            self.cells[key]=c
    def step(self,n=1):
        self.steps+=n
        if self.steps>MAX_STEPS:raise Review('workbook arithmetic audit budget exceeded')
    def refs(self,sheet,value):
        if '!' in value:
            name,value=value.rsplit('!',1)
            if name.startswith("'") and name.endswith("'"):name=name[1:-1].replace("''", "'")
            if not name or any(x in name for x in ('[',']',':','\\','/')):raise Review('external or 3D sheet reference unsupported')
            sheet=self.sheets.get(name.casefold())
            if sheet is None:raise Review('sheet reference not resolved')
        if not RANGE.fullmatch(value):raise Review('named, structured or unsupported reference')
        a,b,c,d=range_boundaries(value.upper())
        if a>c or b>d or c>16384 or d>1048576 or (c-a+1)*(d-b+1)>MAX_RANGE:raise Review('reference outside bounded cell range')
        self.step((c-a+1)*(d-b+1))
        return [(sheet,get_column_letter(col)+str(row)) for row in range(b,d+1) for col in range(a,c+1)]
    def value(self,key):
        self.step()
        if key in self.active:raise Review('circular dependency')
        if key in self.memo:
            value,deps=self.memo[key]
            if isinstance(value,str):raise Review(value)
            return value,deps
        cell=self.cells.get(key)
        if not cell or cell['cell_type']!='n':raise Review('missing or nonnumeric cell dependency')
        if not cell['formula_present']:return number(cell['literal_value']),set()
        if len(self.active)>=MAX_DEPTH:raise Review('formula dependency depth exceeded')
        self.active.add(key)
        try:
            if cell.get('formula_audit_policy_reason'):raise Review(cell['formula_audit_policy_reason'])
            f=cell['formula']
            if not isinstance(f,str) or not f or len(f)>4096 or cell.get('formula_attributes'):raise Review('shared, array, opaque or oversized formula')
            p=Parser(self,key[0],f)
            value=p.expression()
            if p.peek():raise Review('unsupported trailing token')
            deps=p.deps
            self.memo[key]=(value,deps)
            return value,deps
        except (Review,TokenizerError,RecursionError,ZeroDivisionError) as e:
            reason=str(e) or type(e).__name__
            self.memo[key]=(reason,set());raise Review(reason) from e
        finally:self.active.remove(key)
    def run(self):
        result=[]
        for key,cell in self.cells.items():
            if not cell['formula_present']:continue
            row={'sheet':key[0],'address':key[1],'formula':cell['formula'],'stored_cache':cell['raw_value'],'status':'REVIEW_REQUIRED','calculated':None,'dependencies':[]}
            try:
                v,deps=self.value(key);row['calculated']=decimal_string(v);row['dependencies']=[{'sheet':s,'address':a} for s,a in sorted(deps)]
                raw=cell['raw_value']
                if raw is None or raw=='':row['status']='NO_STORED_CACHE_REVIEW'
                else:
                    try:cache=number(raw)
                    except Review:row['reason']='stored cache outside exact domain'
                    else:row['status']='MATCH_EXACT_SUBSET' if cache==v else 'DIFFERENCE_REVIEW'
            except Review as e:row['reason']=str(e)
            result.append(row)
        return result

class Parser:
    def __init__(self,a,sheet,f):
        self.a=a;self.sheet=sheet;self.deps=set();self.i=0
        self.tokens=[t for t in Tokenizer('='+f).items if t.type!='WHITE-SPACE']
        if not self.tokens or len(self.tokens)>MAX_TOKENS:raise Review('formula token budget exceeded')
    def peek(self):return self.tokens[self.i] if self.i<len(self.tokens) else None
    def pop(self):
        self.a.step();t=self.peek()
        if t is None:raise Review('incomplete formula')
        self.i+=1;return t
    def match(self,typ,sub=None,value=None):
        t=self.peek();return t is not None and t.type==typ and (sub is None or t.subtype==sub) and (value is None or t.value==value)
    def require(self,typ,sub):
        if not self.match(typ,sub):raise Review('unsupported formula syntax')
        self.pop()
    def expression(self):
        v=self.term()
        while self.match('OPERATOR-INFIX') and self.peek().value in ('+','-'):
            op=self.pop().value;r=self.term();v=checked(v+r if op=='+' else v-r)
        return v
    def term(self):
        v=self.atom()
        while self.match('OPERATOR-INFIX') and self.peek().value in ('*','/'):
            op=self.pop().value;r=self.atom();v=checked(v*r if op=='*' else v/r)
        return v
    def ref(self,t,allow_range=False):
        refs=self.a.refs(self.sheet,t.value)
        if not allow_range and len(refs)!=1:raise Review('range outside supported aggregate')
        values=[]
        for key in refs:
            v,deps=self.a.value(key);self.deps.add(key);self.deps.update(deps)
            if len(self.deps)>MAX_RANGE:raise Review('transitive dependency budget exceeded')
            values.append(v)
        return values
    def atom(self):
        t=self.pop()
        if t.type=='OPERATOR-PREFIX' and t.value in ('+','-'):
            v=self.atom();return checked(v if t.value=='+' else -v)
        if t.type=='OPERAND' and t.subtype=='NUMBER':return number(t.value)
        if t.type=='OPERAND' and t.subtype=='RANGE':return self.ref(t)[0]
        if t.type=='PAREN' and t.subtype=='OPEN':
            v=self.expression();self.require('PAREN','CLOSE');return v
        if t.type=='FUNC' and t.subtype=='OPEN':
            name=t.value[:-1].upper()
            if name not in ('SUM','AVERAGE','MIN','MAX','COUNT'):raise Review('unsupported function: '+name)
            vals=[]
            while True:
                # A range is allowed only as a complete aggregate argument.
                if self.match('OPERAND','RANGE') and ':' in self.peek().value and self.i+1<len(self.tokens) and (self.tokens[self.i+1].type,self.tokens[self.i+1].subtype) in (('SEP','ARG'),('FUNC','CLOSE')):vals.extend(self.ref(self.pop(),True))
                else:vals.append(self.expression())
                if len(vals)>MAX_RANGE:raise Review('aggregate value budget exceeded')
                if self.match('SEP','ARG'):self.pop();continue
                self.require('FUNC','CLOSE');break
            if name=='MIN':return min(vals)
            if name=='MAX':return max(vals)
            if name=='COUNT':return checked(Fraction(len(vals)))
            v=Fraction(0)
            for x in vals:v=checked(v+x)
            return checked(v/len(vals)) if name=='AVERAGE' else v
        raise Review('unsupported formula token')

def formula_units(cells):
    """Cells from one workbook only. Preserve the original formula source units."""
    by_key={(c['details']['sheet'],c['details']['address']):c for c in cells}
    if not by_key:return []
    try:rows=Audit([u['details'] for u in cells]).run()
    except Review as e:
        rows=[{'sheet':s,'address':a,'formula':u['details']['formula'],'stored_cache':u['details']['raw_value'],'calculated':None,'dependencies':[],'status':'REVIEW_REQUIRED','reason':str(e)} for (s,a),u in by_key.items() if u['details']['formula_present']]
    return [{'locator':by_key[(r['sheet'],r['address'])]['locator']+':arithmetic-audit','kind':'office_formula_arithmetic_review','details':{'package_path':by_key[(r['sheet'],r['address'])]['details']['package_path'],**r},'text':'','review_required':True} for r in rows]
