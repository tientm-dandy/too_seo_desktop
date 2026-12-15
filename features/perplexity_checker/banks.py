"""Extendable seed dictionary. Not a claim to recognize every bank."""
import json,re,unicodedata
from pathlib import Path
DEFAULT_BANKS={
 'Vietcombank':['Vietcombank','VCB'], 'VietinBank':['VietinBank','CTG'],
 'BIDV':['BIDV'], 'Agribank':['Agribank'], 'MB':['MB','MBBank','MB Bank','Ngân hàng Quân đội'],
 'Techcombank':['Techcombank','TCB'], 'VPBank':['VPBank'], 'ACB':['ACB'],
 'Sacombank':['Sacombank'], 'HDBank':['HDBank'], 'SHB':['SHB'], 'VIB':['VIB'],
 'TPBank':['TPBank'], 'OCB':['OCB'], 'SeABank':['SeABank'], 'MSB':['MSB'],
 'Eximbank':['Eximbank'], 'LPBank':['LPBank','LienVietPostBank'],
 'Nam A Bank':['Nam A Bank','NamABank'], 'Bac A Bank':['Bac A Bank','BacABank'],
 'BaoViet Bank':['BaoViet Bank'], 'ABBank':['ABBank'], 'NCB':['NCB'],
 'KienlongBank':['KienlongBank'], 'VietABank':['VietABank'],
 'VietBank':['VietBank'], 'PGBank':['PGBank'], 'Saigonbank':['Saigonbank'],
 'HSBC':['HSBC'], 'Standard Chartered':['Standard Chartered'],
 'Shinhan Bank':['Shinhan Bank','Shinhan'], 'UOB':['UOB'], 'Woori Bank':['Woori Bank'],
 'CIMB':['CIMB'], 'Public Bank':['Public Bank'], 'Citibank':['Citibank'],
}
def keywords(values):
    result=[];seen=set()
    for value in values:
        word=unicodedata.normalize('NFC',' '.join(value.split()))
        if word and word.casefold() not in seen:result.append(word);seen.add(word.casefold())
    return result

def bank_dictionary(path=None):
    banks={k:list(v) for k,v in DEFAULT_BANKS.items()}
    if path:
        extra=json.loads(Path(path).read_text(encoding='utf-8-sig'))
        if not isinstance(extra,dict) or any(not isinstance(v,list) or not all(isinstance(a,str) for a in v) for v in extra.values()):
            raise ValueError('Bank dictionary must map bank names to lists of aliases')
        banks.update(extra)
    return banks

def detected_banks(counts,banks):
    folded={unicodedata.normalize('NFC',k).casefold():v for k,v in counts.items()}
    return [name for name,aliases in banks.items() if any(folded.get(unicodedata.normalize('NFC',a).casefold(),0)>0 for a in aliases)]

def contextual_candidates(answer):
    # Candidates only, excluded from confirmed counts/KPI until reviewed.
    return list(dict.fromkeys(re.findall(r'\b[Nn]gân hàng\s+(?:[A-ZĐÀ-Ỹ][\wÀ-ỹ-]*\s*){1,6}',answer)))[:30]
