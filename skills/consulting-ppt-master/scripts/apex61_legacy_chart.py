"""Shared numeric contract for the editable legacy column/bar chart renderers."""
import math

def chart_contract(e):
 cats=e.get('categories'); vals=e.get('values')
 if not isinstance(cats,list) or not isinstance(vals,list) or not 1<=len(cats)==len(vals)<=100:raise ValueError('invalid chart dimensions')
 if any(not isinstance(x,str) or not x.strip() for x in cats) or len(set(cats))!=len(cats):raise ValueError('invalid or duplicate category')
 if any(type(x) not in (int,float) or not math.isfinite(x) or x<0 for x in vals):raise ValueError('legacy bar supports finite nonnegative values only')
 maximum=e.get('max',max(vals)*1.15 or 1)
 if type(maximum) not in (int,float) or not math.isfinite(maximum) or maximum<=0 or maximum<max(vals):raise ValueError('chart maximum clips values')
 major=e.get('major_unit',maximum/4)
 if type(major) not in (int,float) or not math.isfinite(major) or not 0<major<=maximum or maximum/major>40:raise ValueError('invalid major unit')
 name=e.get('series_name','측정값'); unit=e.get('unit','')
 if not isinstance(name,str) or not name.strip() or not isinstance(unit,str):raise ValueError('invalid chart name/unit')
 if any(c in unit for c in '\\"\n\r'):raise ValueError('invalid chart unit')
 return {'max':maximum,'major_unit':major,'series_name':name,'unit':unit,'number_format':'#,##0.##########'+('"'+unit+'"' if unit else '')}
