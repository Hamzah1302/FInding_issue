"""Read cached Excel values and update only approved findings in a copy."""
from collections import Counter, defaultdict
from decimal import Decimal, InvalidOperation
from io import BytesIO
from posixpath import normpath, join
from zipfile import ZipFile
from lxml import etree as ET
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string

SA = "Salesman Analysis"
HEAD = {1:"Source",2:"Key",3:"Salesman Type",4:"Period",13:"Only in DMS",
        14:"Only in ASTRON",15:"Product Gap",16:"Qty Gap",19:"Qty only ASTRON"}
CALC = {4:"PERIOD",14:"ON_A",16:"PFLAG",17:"QFLAG",23:"QTY_D",24:"QTY_A",
        29:"SKU_D",30:"SKU_A",31:"SKUQ_D",32:"SKUQ_A",34:"KEY2",35:"OSTAT"}

def clean(x):
    return "" if x is None else " ".join(str(x).split())

def key(x):
    return clean(x).upper().replace(" |","|").replace("| ","|")

def period(x):
    return x.strftime("%Y%m%d") if hasattr(x, "strftime") else clean(x)

def check(condition, message):
    if not condition:
        raise ValueError(message)

def number(value):
    try:
        n = Decimal(clean(value).replace(",","."))
        check(n.is_finite() and abs(n) < 10**15 and n.as_tuple().exponent >= -20,
              "Angka di luar rentang.")
        return n
    except InvalidOperation:
        raise ValueError("Angka kosong atau tidak valid. Hitung ulang di Excel.")

def fmt(n):
    return format(Decimal(n).normalize(),"f").replace(".",",")

def products(codes, quantities, total):
    codes = [i.strip() for i in clean(codes).split(";")]
    quantities = clean(quantities).split(";")
    check(len(codes)==len(quantities) and all(codes), "Pasangan SKU dan SKUQ tidak lengkap.")
    result = defaultdict(Decimal)
    for code,q in zip(codes,quantities):
        n = number(q)
        result[code] += n
    check(sum(result.values())==total,"Jumlah SKUQ berbeda dari QTY.")
    return result

def finding(r, rows, sample=False):
    source, identity, role = map(key,r[1:4])
    check((source,role) in {("SO","PRESELLER"),("DO","CANVASSER"),("DO","DELIVERYREP")},
          "Source atau persona belum didukung.")
    check(identity.startswith(role+"|") and identity.split("|",1)[1],"Key dan persona tidak sesuai.")
    name = identity.split("|",1)[1]
    check(rows,"Key tidak ditemukan di CALC.")
    if not sample:
        rows = [x for x in rows if period(x[4])==period(r[4]) and period(r[4])]
        check(rows,"Periode tidak cocok.")
    d,a,p,q = map(number,r[13:17])
    check(not d,"Outlet hanya di DMS3 belum didukung.")
    only, both = [],[]
    for x in rows:
        status = key(x[35])
        check(status in ("EXIST IN BOTH","ONLY IN ASTRON"),"Status outlet belum didukung.")
        if status=="ONLY IN ASTRON":
            only.append(x)
            continue
        pf,qf = map(key,x[16:18])
        check({pf,qf} <= {"GAP","NO GAP"},"PFLAG atau QFLAG tidak valid.")
        check((number(x[23])!=number(x[24]))==(qf=="GAP"),"QFLAG berbeda dari QTY.")
        if "GAP" in (pf,qf):
            both.append(x)
    actual=(len(only),sum(key(x[16])=="GAP" for x in both),sum(key(x[17])=="GAP" for x in both))
    check(actual==(a,p,q), f"Jumlah hanya ASTRON / produk / qty berbeda. Ringkasan {a}/{p}/{q}, CALC {actual[0]}/{actual[1]}/{actual[2]}.")
    check(sum(number(x[24]) for x in only)==number(r[19]),"Qty only ASTRON tidak sesuai.")
    if not (only or both):
        return "Tidak ada GAP"
    unit = "galon" if role=="CANVASSER" else "karton"
    seen=set()
    def outlet_name(x):
        outlet=clean(x[14])
        oid=key(x[12]) or key(outlet)
        check(outlet and oid not in seen,"Nama outlet kosong atau outlet berulang.")
        seen.add(oid)
        return outlet

    sections=[]
    if only:
        names, codes=[],{}
        for x in only:
            names.append(outlet_name(x))
            check(not clean(x[23]) or number(x[23])==0,"Outlet khusus ASTRON memiliki QTY DMS3.")
            codes.update(products(x[30],x[32],number(x[24])))
        places="; ".join(names)
        sections.append(f"{len(names)} outlet hanya tercatat di ASTRON, yaitu {places}. Total {fmt(number(r[19]))} {unit} untuk SKU {', '.join(codes)}.")
        if name=="COUNTER DELIVERY MAN":
            sections.append("Periksa apakah transaksi Counter Delivery Man ini merupakan order manual.")
    if both:
        details, codes, negative, zero_only = [],{},[],[]
        total=Decimal(0)
        for x in both:
            outlet=outlet_name(x)
            z,y=number(x[23]),number(x[24])
            dms=products(x[29],x[31],z)
            astron=products(x[30],x[32],y)
            diff=[s for s in (dms | astron) if dms.get(s)!=astron.get(s)]
            check(diff,"Selisih SKU tidak ditemukan.")
            codes.update(dict.fromkeys(diff))
            total+=abs(y-z)
            details.append((outlet,z,y,diff))
            for label,idx in [('DMS3',29),('ASTRON',30)]:
                for code,val in zip(clean(x[idx]).split(';'),clean(x[idx+2]).split(';')):
                    if number(val)<0:
                        negative.append(f"{outlet} ({label}, SKU {code.strip()}, {fmt(number(val))} {unit})")
            for code in diff:
                if dms.get(code,0)==astron.get(code,0)==0:
                    side="DMS3" if code in dms else "ASTRON"
                    zero_only.append(f"{outlet} (SKU {code} hanya di {side}, qty 0)")
        intro="Pada outlet yang tercatat di kedua sistem, " if only else ""
        if total:
            summary=f"total selisih {fmt(total)} {unit} di {len(both)} outlet"
        else:
            summary=f"komposisi SKU berbeda di {len(both)} outlet meski total quantity tiap outlet sama"
        headline=intro+summary
        headline=headline[0].upper()+headline[1:]
        common=all(set(diff)==set(codes) for _,_,_,diff in details)
        if role=="DELIVERYREP" and not zero_only:
            sections.append(headline+", yaitu "+"; ".join(t[0] for t in details)+".")
        else:
            sections.append(headline+".")
            for outlet,z,y,diff in details:
                suffix="" if common else f" (SKU {', '.join(diff)})"
                sections.append(f"• {outlet} — DMS3 {fmt(z)} {unit}, ASTRON {fmt(y)} {unit}{suffix}.")
        if common or (role=="DELIVERYREP" and not zero_only):
            sections.append(f"SKU yang berbeda adalah {', '.join(codes)}.")
        if zero_only:
            sections.append("Produk dengan quantity nol — "+"; ".join(zero_only)+".")
        if negative:
            sections.append("Periksa quantity negatif pada "+"; ".join(negative)+".")
    return f"{source} {name} — " + "\n".join(sections)

def validate(header, expected, title):
    for i,label in expected.items():
        check(i<len(header) and key(header[i])==key(label),f"{title} — periksa kolom {label}.")

def process(data, sample=False, overwrite=False):
    with ZipFile(BytesIO(data)) as z:
        check(sum(i.file_size for i in z.infolist())<250_000_000,"Workbook terlalu besar setelah diekstrak.")
    wb = load_workbook(BytesIO(data),read_only=True,data_only=True,keep_links=False)
    try:
        check(SA in wb.sheetnames,"Sheet Salesman Analysis tidak ditemukan.")
        sheet = wb[SA]
        header = next(sheet.iter_rows(min_row=4,max_row=4,max_col=23,values_only=True),())
        validate(header,HEAD,SA)
        check(len(header)>22 and "FINDING" in key(header[22]),"Header W4 harus memuat kata Finding.")
        records = [(i,r) for i,r in enumerate(sheet.iter_rows(min_row=5,max_col=23,values_only=True),5)
                   if any(clean(x) for x in r[1:5])]
        check(records,"Data Salesman Analysis kosong. Coba hitung ulang dan simpan di Excel.")
        counts = Counter((key(r[1]),key(r[2]),"" if sample else period(r[4])) for _,r in records)
        index = defaultdict(list)
        issues = {}
        for src in {"SO","DO"} & {key(r[1]) for _,r in records}:
            tabs = [s for s in wb if key(s.title).replace(" ","_")=="CALC_"+src]
            try:
                check(len(tabs)==1,f"Periksa nama sheet CALC_{src}.")
                it = tabs[0].iter_rows(max_col=36,values_only=True)
                validate(next(it,()),CALC,tabs[0].title)
                for x in it:
                    if clean(x[34]):
                        index[src,key(x[34])].append(x)
            except ValueError as e:
                issues[src]=str(e)
        report, updates = [], {}
        for i,r in records:
            src,k = key(r[1]),key(r[2])
            old = clean(r[22])
            result,reason = "", ""
            try:
                check(src not in issues,issues.get(src))
                check(counts[src,k,"" if sample else period(r[4])]==1,"Key berulang di Salesman Analysis.")
                result = finding(r,index[src,k],sample)
                check(len(result)<=32767,"Narasi terlalu panjang untuk satu sel.")
                if old and not overwrite:
                    status="Dipertahankan"
                else:
                    status="Diisi"
                    updates[i]=result
            except ValueError as error:
                status,reason="Perlu dicek",str(error)
            if status!="Perlu dicek" and "Periksa " in result:
                reason="Konfirmasi quantity negatif." if "quantity negatif" in result else "Konfirmasi order manual."
            report.append({"Baris":i,"Source":src,"Key":k,"Status":status,"Catatan":reason,
                           "Hasil kolom W":updates.get(i,old),"Usulan otomatis":result,"Finding awal":old})
    finally:
        wb.close()
    return report, patch(data,updates) if updates else data

def patch(data,updates):
    # Preserve unrelated XML parts including cached formulas, charts and formatting.
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    rel = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
    def read(path):
        return ET.fromstring(src.read(path),ET.XMLParser(resolve_entities=False,no_network=True))
    out=BytesIO()
    with ZipFile(BytesIO(data)) as src, ZipFile(out,"w") as dst:
        rid=next(s.get(rel) for s in read("xl/workbook.xml").iter(ns+"sheet") if s.get("name")==SA)
        target=next(s.get("Target") for s in read("xl/_rels/workbook.xml.rels") if s.get("Id")==rid)
        path=normpath(join("xl",target)).lstrip("/")
        root=read(path)
        changed=set()
        for row in root.iter(ns+"row"):
            i=int(row.get("r"))
            if i not in updates:
                continue
            ref=f"W{i}"
            cell=row.find(f"{ns}c[@r='{ref}']")
            if cell is None:
                cell=ET.Element(ns+"c",r=ref)
                pos=sum(column_index_from_string(c.get("r").rstrip("0123456789"))<23 for c in row.findall(ns+"c"))
                row.insert(pos,cell)
            check(cell.find(ns+"f") is None,f"{ref} berisi rumus. Simpan salinan dengan kolom finding berupa nilai.")
            for child in list(cell):
                if child.tag in (ns+"v",ns+"is"):
                    cell.remove(child)
            import textwrap
            lines=sum(max(1,len(textwrap.wrap(t,55))) for t in updates[i].splitlines())
            if lines>1 and float(row.get("ht","0"))<min(405,lines*18+8):
                row.set("ht",str(min(405,lines*18+8)))
                row.set("customHeight","1")
            cell.set("t","inlineStr")
            cell.insert(0,ET.Element(ns+"is"))
            ET.SubElement(cell[0],ns+"t").text=updates[i]
            changed.add(i)
        check(changed==set(updates),"Sebagian baris tidak dapat ditulis.")
        for entry in src.infolist():
            dst.writestr(entry,ET.tostring(root,encoding="UTF-8",xml_declaration=True) if entry.filename==path else src.read(entry))
    return out.getvalue()
