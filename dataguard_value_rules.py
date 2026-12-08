"""Read explicit scalar rules from inspection sheets. No fuzzy target inference."""
import csv
import re
import openpyxl


def read_string_rules(report):
    result={}; duplicates=set()
    wb=openpyxl.load_workbook(report,read_only=True,data_only=True)
    try:
        for ws in wb:
            group=re.fullmatch(r'(\d+)\. 검사 구문규칙',ws.title)
            if not group: continue
            stack=[]
            for r in ws.iter_rows(min_row=3,values_only=True):
                if len(r)<12: continue
                names=[(i,str(x).strip()) for i,x in enumerate(r[:4]) if x is not None]
                if len(names)!=1: continue
                i,name=names[0]
                if i>len(stack): continue
                stack=stack[:i]+[name]
                if r[4]!='string' or not r[6]: continue
                key=(group[1],tuple(stack))
                try:
                    allowed=tuple(v.strip() for v in next(csv.reader([str(r[6])],skipinitialspace=True,strict=True)))
                    if not allowed or any(not v for v in allowed) or len(set(allowed))!=len(allowed): continue
                    if r[10] not in (None,''): continue
                    mapping={}
                    notes=str(r[13] or '') if len(r)>13 else ''
                    # Only accept a complete, one-to-one numeric mapping explicitly printed in the rules.
                    pairs=[re.fullmatch(r'\s*(\d+)\s*=\s*(.*?)\s*',p) for p in notes.split('/')]
                    if pairs and all(pairs):
                        mapping={int(p[1]):p[2] for p in pairs}
                        if len(mapping)!=len(pairs) or set(mapping.values())!=set(allowed) or len(mapping)!=len(allowed): continue
                    elif re.search(r'(?:^|/)\s*\d+\s*=',notes):
                        continue  # Malformed explicit mapping: never downgrade to free-choice enumeration.
                    spec=(allowed,r[7],r[8],r[9],mapping)
                except (ValueError,csv.Error,TypeError): continue
                if key in result: duplicates.add(key)
                result[key]=spec
    finally: wb.close()
    for key in duplicates: result.pop(key,None)
    return result


def string_spec(rules,sheet,prop):
    m=re.match(r'(\d+)\.',sheet)
    if not m or not re.fullmatch(r'[A-Za-z_][\w-]*(?:\[\d+\]|\.[A-Za-z_][\w-]*)*',prop): return None
    path=tuple(re.sub(r'\[\d+\]', '.{}',prop).split('.'))
    return rules.get((m[1],path))


def valid_string(value,spec,parent=None,key=None):
    if not spec or not isinstance(value,str): return False
    allowed,low,high,pattern,mapping=spec
    try:
        if value not in allowed or (low is not None and len(value)<float(low)) or (high is not None and len(value)>float(high)): return False
        if pattern and not re.fullmatch(str(pattern),value): return False
        if mapping:
            # category_name -> category_id (or other explicit *_name/*_id sibling pair).
            if not isinstance(key,str) or not key.endswith('_name') or not isinstance(parent,dict): return False
            sibling=parent.get(key[:-5]+'_id')
            if type(sibling) is not int or mapping.get(sibling)!=value: return False
        return True
    except (ValueError,TypeError,re.error): return False


def select_target(spec,parent,key,proposed=None):
    if not spec: return None
    allowed,_,_,_,mapping=spec
    if mapping:
        sibling=parent.get(key[:-5]+'_id') if isinstance(parent,dict) and isinstance(key,str) and key.endswith('_name') else None
        target=mapping.get(sibling) if type(sibling) is int else None
    elif len(allowed)==1: target=allowed[0]
    else: target=proposed
    return target if valid_string(target,spec,parent,key) else None
