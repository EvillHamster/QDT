import ExcelJS from 'exceljs';

import {
  getTemplateSheet,
  inspectTemplate,
  resolveMappings,
  copyColStyle
} from "../../shared/excel/templateMapping.js";

import {
  findLastUsedDataColumn
} from "../../shared/excel/sampleIdentity.js";

import {
  rpaDay,
  rpaDate
} from './rpaDate.js';

const labels = [
  'MH, dNm','ML, dNm',
  'Ts1, min.sec','Ts2, min.sec',
  'T10, min.sec','T25, min.sec',
  'T30, min.sec','T50, min.sec',
  'T60, min.sec','T90, min.sec',
  "G' 10%, kPa",'Tan delta 10%'
];

const defs = section =>
  labels.map((label,i)=>[section,label,i]);

const time = i => i>=2 && i<=9;

const text = v =>
  String(v?.result??v??'').trim();

const key = v =>
  text(v).normalize('NFKC')
    .toUpperCase()
    .replace(/\s+/g,'');

const partyKey = v =>
  key(v).replace(/[-–—]/g,'');

const partiesOf = v =>
  (
    text(v).match(
      /[\p{L}]+\s*[-–—]?\s*\d+(?:\/\d+)*/gu
    )||[]
  ).map(partyKey);

const sampleNumber = v =>
  /^\d+$/.test(text(v)) && Number(text(v))>1
    ? Number(text(v))
    : null;

const blank = v =>
  v==null || text(v)==='' || text(v)==='-';

export function rpaFormats(layout) {
  return new Map(
    ['rpa170','rpa60'].flatMap(section=>
      resolveMappings(
        layout,defs(section),[],()=>false
      ).map(([r,i])=>[
        r,time(i)?'[m]:ss':'0.000'
      ])
    )
  );
}

export function numericCell(
  cell,isTime=false,date1904=false
) {
  const v=cell.value?.result??cell.value;

  if(typeof v==='number' && Number.isFinite(v)) {
    return v;
  }

  if(
    isTime &&
    v instanceof Date &&
    Number.isFinite(v.getTime())
  ) {
    return v.getTime()/86400000+
      25569-(date1904?1462:0);
  }

  return null;
}

const excelValue = (v,i) =>
  v==null||!Number.isFinite(v)
    ? null
    : time(i)?v/86400:v;

function chooseRecord(rows,ws,mapping,date1904) {
  const limits=mapping.map(([r,i])=>[
    i,
    numericCell(ws.getCell(r,3),time(i),date1904),
    numericCell(ws.getCell(r,4),time(i),date1904)
  ]).filter(
    ([,lo,hi])=>lo!=null||hi!=null
  );

  function score(row) {
    let missing=0;
    let distance=0;

    for(const [i,lo,hi] of limits) {
      const n=excelValue(row.values[i],i);

      if(n==null) {
        missing++;
        continue;
      }

      const scale=Math.max(
        Math.abs((hi??0)-(lo??0)),
        1e-12
      );

      distance+=Math.max(
        0,
        lo==null?0:lo-n,
        hi==null?0:n-hi
      )/scale;
    }

    return [missing,distance];
  }

  return rows.reduce((best,row)=>{
    const a=score(row);
    const b=score(best);

    return a[0]<b[0]||
      (
        a[0]===b[0]&&
        (
          a[1]<b[1]||
          (
            a[1]===b[1]&&
            (rpaDate(row.date)??-Infinity)>=
            (rpaDate(best.date)??-Infinity)
          )
        )
      )?row:best;
  });
}

function existingSamples(ws,date1904) {
  const map=new Map();

  let name='';

  const last=findLastUsedDataColumn(ws);

  for(let c=10;c<=last;c++) {
    const header=ws.getCell(5,c).value;

    if(/^AVE$/i.test(text(header))) {
      name='';
      continue;
    }

    const n=sampleNumber(header);

    if(n==null) continue;

    name=text(ws.getCell(2,c).value)||name;

    if(!map.has(n)) map.set(n,[]);

    map.get(n).push({
      c,n,name,
      day:rpaDay(ws.getCell(4,c).value,date1904)
    });
  }

  return map;
}

export async function fillExcelFromRpa(
  buffer,result,warnings=[],options={}
) {
  if(result.matched>result.rows.length) {
    throw new Error(
      'Уточните поиск RPA: слишком много записей.'
    );
  }

  const wb=new ExcelJS.Workbook();

  await wb.xlsx.load(buffer);

  const ws=getTemplateSheet(wb);
  const layout=inspectTemplate(ws);
  const date1904=Boolean(wb.properties.date1904);

  const autoAdd=options.standalone&&
    !existingSamples(ws,date1904).size;

  const report={
    updated:0,
    added:0,
    missing:0,
    skipped:0
  };

  const pending=[];

  const sections=result.sections||[
    {
      ...result,
      section:'rpa170',
      label:'RPA170°C'
    }
  ];

  for(const s of sections) {
    if(!s.rows.length) continue;

    const mapping=resolveMappings(
      layout,defs(s.section),warnings
    );

    if(!mapping.length) continue;

    const mix=key(s.query.compound);

    const matchesName=name=>{
      const n=key(name);

      return n===mix||
        n.startsWith(mix+'-')||
        n.startsWith(mix+'ML')||
        new RegExp(
          '^'+mix.replace(
            /[.*+?^${}()|[\]\\]/g,'\\$&'
          )+'(?=$|[^A-Z0-9])',
          'i'
        ).test(text(name));
    };

    const headerParties=name=>
      partiesOf(
        text(name).slice(
          text(s.query.compound).length
        )
      );

    const namedParties=rows=>
      new Set(
        rows.flatMap(r=>partiesOf(r.remark))
      );

    const compatible=(row,name)=>{
      const codes=headerParties(name);
      const found=partiesOf(row.remark);

      return !codes.length||
        !found.length||
        found.some(p => codes.some(c => p === c || (!c.includes('/') && p.startsWith(c + '/')) || (!p.includes('/') && c.startsWith(p + '/')))) /* QDT: party suffix */;
    };

    const write=(c,row)=>{
      for(const [r,i] of mapping) {
        const cell=ws.getCell(r,c);
        const n=excelValue(row.values[i],i);

        if(n!=null) {
          cell.value=n;

          cell.style={
            ...cell.style,
            numFmt:time(i)?'[m]:ss':'0.000'
          };

        } else if(blank(cell.value)) {
          cell.value='-';
        }
      }
    };

    const existing=existingSamples(ws,date1904);
    const groups=new Map();
    const unknown=[];
    const used=new Set();
    const extras=[];

    for(const row of s.rows) {
      if(row.sample==null||row.sample<=1) {
        unknown.push(row);
        continue;
      }

      if(!groups.has(row.sample)) {
        groups.set(row.sample,[]);
      }

      groups.get(row.sample).push(row);
    }

    const warn=message=>{
      warnings.push(s.label+': '+message);
      report.skipped++;
    };

    for(const [sample,rows] of groups) {
      const targets=existing.get(sample);

      if(!targets) {
        extras.push([sample,rows]);
        continue;
      }

      if(
        targets.length!==1||
        !matchesName(targets[0].name)
      ) {
        warn(
          'образец '+sample+
          ' — неоднозначный номер или другая смесь.'
        );
        continue;
      }

      const target=targets[0];

      const candidates=rows.filter(
        r=>compatible(r,target.name)
      );

      if(
        !candidates.length||
        namedParties(candidates).size>1
      ) {
        warn(
          'образец '+sample+
          ' — неоднозначная партия.'
        );
        continue;
      }

      write(
        target.c,
        chooseRecord(candidates,ws,mapping,date1904)
      );

      used.add(target.c);
      report.updated++;
    }

    const confirmed=extras.length&&(
      autoAdd||
      await options.confirmAdd?.(
        extras.map(([n])=>n)
      )
    );

    if(confirmed) {
      let next=findLastUsedDataColumn(ws)+1;

      for(const [sample,rows] of extras.sort(
        ([a],[b])=>a-b
      )) {
        if(namedParties(rows).size>1) {
          warn(
            'образец '+sample+
            ' — несколько партий.'
          );
          continue;
        }

        const row=chooseRecord(
          rows,ws,mapping,date1904
        );

        copyColStyle(ws,10,next);

        ws.getCell(2,next).value=
          text(s.query.compound).toUpperCase()+
          (row.remark?' - '+row.remark:'');

        ws.getCell(5,next).value=sample;

        const day=rpaDay(row.date);

        if(day) {
          ws.getCell(4,next).value=
            day.split('-').reverse().join('.');
        }

        write(next,row);
        used.add(next++);
        report.added++;
      }
    } else {
      report.skipped+=extras.length;
    }

    pending.push({
      unknown,
      used,
      matchesName,
      compatible,
      write,
      warn
    });
  }

  // Записи без действительного номера.
  for(const {
    unknown,used,matchesName,
    compatible,write,warn
  } of pending) {
    const all=[
      ...existingSamples(ws,date1904).values()
    ].flat();

    const byDay=new Map();

    for(const row of unknown) {
      const day=rpaDay(row.date);

      if(!byDay.has(day)) {
        byDay.set(day,[]);
      }

      byDay.get(day).push(row);
    }

    for(const [day,rows] of byDay) {
      const candidates=all.filter(t=>
        day&&
        t.day===day&&
        matchesName(t.name)&&
        compatible(rows[0],t.name)
      );

      if(
        rows.length!==1||
        candidates.length!==1||
        used.has(candidates[0].c)
      ) {
        warn(
          'запись без номера за '+
          (day||'неизвестную дату')+
          ' — нет однозначного совпадения.'
        );
        continue;
      }

      write(candidates[0].c,rows[0]);
      used.add(candidates[0].c);
      report.updated++;
    }
  }

  if(
    options.standalone&&
    !report.added&&
    !report.updated&&
    !existingSamples(ws,date1904).size
  ) {
    throw new Error(
      'Нет образцов с действительным номером. '+
      'Записи без номера нельзя добавить в пустой отчёт.'
    );
  }

  return {
    buffer:await wb.xlsx.writeBuffer(),
    report
  };
}
