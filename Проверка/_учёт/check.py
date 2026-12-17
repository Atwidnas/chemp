"""Daily report writer. Run with YYYY-MM-DD to see the balance or with a review JSON to apply it."""
import os, json, sys, tempfile, hashlib
from pathlib import Path
from datetime import date, timedelta
from decimal import Decimal as D, ROUND_CEILING
from zipfile import ZipFile
from lxml import etree as ET

ROOT=Path(__file__).resolve().parent
START=date(2026,12,16)
GOAL=date(2027,1,15)
W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
def read(path):
    return json.loads(path.read_text(encoding='utf-8-sig'))
def fmt(n):
    return f'{n:.2f}'.replace('.',',')
def up(n):
    return fmt(n.quantize(D('0.01'),rounding=ROUND_CEILING))
def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()
def update_word(path,lines):
    # Keep unrelated package parts, including hyperlinks and media, byte for byte.
    prior=digest(path)
    tag='FactoryProgressReview1'
    with tempfile.NamedTemporaryFile(dir=path.parent,delete=False,suffix='.tmp') as tmp:
        tmp_path=Path(tmp.name)
    try:
        with ZipFile(path) as old,ZipFile(tmp_path,'w') as new:
            for info in old.infolist():
                data=old.read(info)
                if info.filename=='word/document.xml':
                    doc=ET.fromstring(data,ET.XMLParser(resolve_entities=False,no_network=True))
                    body=doc.find(W+'body')
                    for node in list(body.findall(W+'sdt')):
                        k=node.find(W+'sdtPr/'+W+'tag')
                        if k is not None and k.get(W+'val')==tag:body.remove(node)
                    block=ET.Element(W+'sdt')
                    prop=ET.SubElement(block,W+'sdtPr')
                    ET.SubElement(prop,W+'tag').set(W+'val',tag)
                    cnt=ET.SubElement(block,W+'sdtContent')
                    for i,(text,color) in enumerate(lines):
                        p=ET.SubElement(cnt,W+'p')
                        pp=ET.SubElement(p,W+'pPr')
                        if i==0 or color: ET.SubElement(pp,W+'keepNext')
                        sp=ET.SubElement(pp,W+'spacing')
                        sp.set(W+'before','260' if i==0 else '50')
                        sp.set(W+'after','90')
                        r=ET.SubElement(p,W+'r')
                        rp=ET.SubElement(r,W+'rPr')
                        if i<2 or color:ET.SubElement(rp,W+'b')
                        ET.SubElement(rp,W+'color').set(W+'val',color or ('173D55' if i<2 else '191919'))
                        ET.SubElement(rp,W+'sz').set(W+'val','28' if i==0 else '26' if color else '24')
                        for j,s in enumerate(text.splitlines()):
                            if j:ET.SubElement(r,W+'br')
                            ET.SubElement(r,W+'t').text=s
                    end=body.find(W+'sectPr')
                    if end is None:body.append(block)
                    else:end.addprevious(block)
                    data=ET.tostring(doc,encoding='UTF-8',xml_declaration=True,standalone=True)
                new.writestr(info,data)
        with ZipFile(tmp_path) as check:
            if check.testzip() or tag.encode() not in check.read('word/document.xml'):raise ValueError('Неверный DOCX')
        if digest(path)!=prior:raise ValueError('Документ изменился во время проверки')
        os.replace(tmp_path,path)
    finally:
        if tmp_path.exists():tmp_path.unlink()

def run(arg):
    rules=read(ROOT/'criteria.json')
    apply=arg.lower().endswith('.json')
    item=read(Path(arg)) if apply else {}
    day=date.fromisoformat(item['day'] if apply else arg)
    if day<START:raise ValueError('Дата раньше начала проверок')
    state=read(ROOT/'baseline.json')['changes']
    for path in sorted(ROOT.glob('????-??-??.json')):
        if path.stem>=day.isoformat():break
        state.update(read(path)['changes'])
    def totals():
        score=sum((D(str(v[0])) for v in state.values()),D(0))
        live=sum((D(str(v[0])) for k,v in state.items() if rules[k]['mentor']),D(0))
        return score,live
    before,live=totals()
    days=(GOAL-day).days+1
    target=(100-before)/days if days>0 else None
    if not apply:
        print('На начало дня',day,fmt(before),'из них очно',fmt(live))
        if days>0:print('Норма',up(target),'по файлам',up((D('88.40')-before+live)/days))
        print('Если нет отчёта, на завтра:',up((100-before)/(days-1)) if days>1 else 'срок истёк')
        print('Зачтено по строкам', {k:v[0] for k,v in state.items() if v[0]})
        return
    path=(ROOT.parent/item['file']).resolve(strict=True)
    if (path.parent.parent!=ROOT.parent or path.suffix.lower()!='.docx' or path.name.startswith('~$')
        or path.parent.name not in {day.isoformat(),day.strftime('%d.%m.%Y'),day.strftime('%d-%m-%Y'),day.strftime('%d_%m_%Y'),day.strftime('%Y.%m.%d'),day.strftime('%d.%m')}):
        raise ValueError('Проверьте путь и дату отчёта')
    if not item['review'].strip() or not item['next'].strip():raise ValueError('Нет результатов проверки')
    details=[]
    for k,(points,reason) in item['changes'].items():
        rule=rules[k]
        amount=D(str(points))
        if not (0<=amount<=D(str(rule['maximum']))) or not reason.strip():raise ValueError(k)
        if rule['mentor'] and not item.get('mentor','').strip():raise ValueError('Нужна оценка наставника')
        prev=D(str(state.get(k,[0])[0]))
        if prev!=amount:details.append(f"{rule['group']}, строка {k}. {fmt(prev)} → {fmt(amount)}. {reason}")
        state[k]=[points,reason]
    after,live=totals()
    delta=after-before
    lines=[('ПРОВЕРКА CODEX за '+day.strftime('%d.%m.%Y'),None),
           (f'Готовность {fmt(after)} % из 100 %. За день {("+" if delta>0 else "")}{fmt(delta)} п. п.',None),
           (f'По файлам {fmt(after-live)} из 88,40. По оценке наставника {fmt(live)} из 11,60.',None)]
    if days>0:
        if delta>target:
            lines.append(('Гвозди радуется','137044'))
            lines.append((f'Дневная норма {up(target)} п. п. перевыполнена.',None))
        elif delta==target:
            lines.append(('Гвозди довольна','2155A3'))
            lines.append((f'Дневная норма {up(target)} п. п. выполнена точно.',None))
        else:
            lines.append(('Гвозди злится','C00000'))
            lines.append((f'Ниже нормы на {up(target-delta)} п. п. Требовалось {up(target)} п. п. за день.','FF0000'))
        if days>1:lines.append((f'На завтра нужно {up((100-after)/(days-1))} п. п. По файлам ориентир {up((D("88.40")-after+live)/(days-1))} п. п.',None))
    else:lines.append((f'Срок 15.01.2027 прошёл. До 100 % осталось {fmt(100-after)} п. п.',None))
    lines.append((item['review'],None))
    lines.extend((s,None) for s in details)
    lines.append(('Следующий шаг. '+item['next'],None))
    update_word(path,lines)
    item['sha256']=digest(path)
    item['total']=str(after)
    dest=ROOT/(day.isoformat()+'.json')
    tmp=dest.with_suffix('.tmp')
    tmp.write_text(json.dumps(item,ensure_ascii=False,indent=2),encoding='utf8')
    os.replace(tmp,dest)
    print(*[s for s,_ in lines],sep='\n')
if __name__=='__main__':run(sys.argv[1])
