/* Template Pair. Read-only, browser-local comparison of conventional XLSX pairs. */
'use strict';
const Pair = (() => {
  const MB = 1024*1024;
  const decoder = new TextDecoder('utf-8', {fatal:true});
  const bad = 'Use an unencrypted .xlsx workbook saved by Excel or a compatible editor.';
  const limit = 'This workbook exceeds the local check limits. Try a smaller pair.';
  function ensure(ok, message=bad) { if (!ok) throw Error(message); }
  const lookup = Uint32Array.from({length:256},(_,i)=>{
    for(let b=0;b<8;b++) i=(i>>>1)^((i&1)?0xedb88320:0);
    return i;
  });
  function checksum(bytes){
    let c=0xffffffff;
    for(const x of bytes) c=(c>>>8)^lookup[(c^x)&255];
    return (c^0xffffffff)>>>0;
  }
  async function archive(file) {
    ensure(file && /\.xlsx$/i.test(file.name));
    ensure(file.size<=8*MB,limit);
    const bytes=new Uint8Array(await file.arrayBuffer()), dv=new DataView(bytes.buffer);
    const word=n=>dv.getUint16(n,true), dword=n=>dv.getUint32(n,true);
    let end=bytes.length-22;
    while(end>=0 && end>=bytes.length-65557 &&
      !(dword(end)===0x06054b50 && end+22+word(end+20)===bytes.length)) end--;
    ensure(end>=0 && dword(end)===0x06054b50 && !word(end+4) && !word(end+6));
    let offset=dword(end+16), total=0;
    const entries=new Map(), count=word(end+10);
    ensure(count<=1200,limit);
    ensure(word(end+8)===count && offset+dword(end+12)===end);
    for(let i=0;i<count;i++){
      ensure(offset+46<=end && dword(offset)===0x02014b50 && !(word(offset+8)&1));
      const len=word(offset+28), name=decoder.decode(bytes.subarray(offset+46,offset+46+len));
      const size=dword(offset+24);
      total+=size;
      ensure(total<=32*MB,limit);
      ensure(!entries.has(name) && !name.includes('\\') && !name.split('/').includes('..'));
      ensure(!/vbaProject\.bin$/i.test(name),'Macro-enabled workbooks are outside this check.');
      entries.set(name,{size,method:word(offset+10),crc:dword(offset+16),packed:dword(offset+20),start:dword(offset+42)});
      offset+=46+len+word(offset+30)+word(offset+32);
    }
    ensure(offset===end);
    return async path=>{
      const e=entries.get(path);
      ensure(e && (e.method===0 || e.method===8));
      ensure(e.size<=8*MB,limit);
      const n=e.start;
      ensure(n+30<=end && dword(n)===0x04034b50 && word(n+8)===e.method);
      const start=n+30+word(n+26)+word(n+28);
      ensure(start+e.packed<=dword(end+16) && decoder.decode(bytes.subarray(n+30,n+30+word(n+26)))===path);
      let content=bytes.subarray(start,start+e.packed);
      if(e.method===8){
        const stream=new Blob([content]).stream().pipeThrough(new DecompressionStream('deflate-raw')).getReader();
        let pos=0;
        content=new Uint8Array(e.size);
        for(;;){
          const {value,done}=await stream.read();
          if(done) break;
          if(pos+value.length>e.size){await stream.cancel();throw Error(bad);}
          content.set(value,pos); pos+=value.length;
        }
        ensure(pos===e.size);
      }
      ensure(content.length===e.size && checksum(content)===e.crc);
      return decoder.decode(content);
    };
  }
  const elements=(n,name)=>Array.from(n.getElementsByTagNameNS('*',name));
  const child=(n,name)=>Array.from(n.children).find(c=>c.localName===name);
  function xml(s,type){
    ensure(!/<!DOCTYPE|<!ENTITY/i.test(s));
    const root=new DOMParser().parseFromString(s,'application/xml').documentElement;
    ensure(root.localName===type && !elements(root,'parsererror').length);
    return root;
  }
  function sheet(s){
    const root=xml(s,'worksheet'), f=new Map(), values=new Set(), rules=new Map();
    const data=child(root,'sheetData');
    ensure(data);
    const cells=elements(data,'c');
    ensure(cells.length<=100000,limit);
    for(const cell of cells){
      const ref=cell.getAttribute('r');
      ensure(/^[A-Z]{1,3}[1-9]\d{0,6}$/.test(ref) && !f.has(ref) && !values.has(ref));
      const formula=child(cell,'f');
      if(formula) {
        const mode=formula.getAttribute('t')||'normal';
        f.set(ref,mode==='normal' && formula.textContent ? formula.textContent : null);
      } else if(child(cell,'v')?.textContent || child(cell,'is')?.textContent) values.add(ref);
    }
    let unsupported=0;
    for(const r of elements(root,'dataValidation')){
      const addr=r.getAttribute('sqref')?.trim().split(/\s+/).sort().join(' ');
      if(!addr || r.parentNode.parentNode!==root){unsupported++;continue;}
      const signature=JSON.stringify([r.getAttribute('type')||'none', r.getAttribute('operator')||'between',
        ...['allowBlank','showDropDown','showErrorMessage'].map(k=>/^(true|1)$/.test(r.getAttribute(k))),
        ...['formula1','formula2'].map(k=>child(r,k)?.textContent||'')]);
      if(!rules.has(addr)) rules.set(addr,[]);
      rules.get(addr).push(signature);
    }
    return {f,values,rules,unsupported};
  }
  async function read(file){
    const get=await archive(file);
    const book=xml(await get('xl/workbook.xml'),'workbook');
    const rels=xml(await get('xl/_rels/workbook.xml.rels'),'Relationships');
    const targets=new Map(elements(rels,'Relationship').filter(r=>r.getAttribute('Type')?.endsWith('/worksheet') &&
      r.getAttribute('TargetMode')!=='External').map(r=>[r.getAttribute('Id'),r.getAttribute('Target')]));
    const out=new Map(), seen=new Set(), tabs=elements(book,'sheet');
    ensure(tabs.length>0 && tabs.length<=40,limit);
    for(const tab of tabs){
      const name=tab.getAttribute('name');
      const target=targets.get(Array.from(tab.attributes).find(a=>a.localName==='id')?.value);
      ensure(name && !out.has(name) && /^((\/xl\/)?worksheets\/)[^/]+\.xml$/.test(target),
        'Unsupported sheet layout. Use a standard .xlsx file with worksheet tabs only.');
      const path=target.startsWith('/')?target.slice(1):'xl/'+target;
      ensure(!seen.has(path));seen.add(path);
      out.set(name,sheet(await get(path)));
    }
    return out;
  }
  function check(a,b){
    const rows=[], stats={tabs:0,formulas:0,cleared:0,skipped:0,unsupported:0};
    const add=(name,where,kind)=>rows.push({name,where,kind});
    for(const [name,old] of a){
      const now=b.get(name);
      if(!now){add(name,'Whole tab','Sheet missing');continue;}
      stats.tabs++;
      stats.formulas+=old.f.size;
      stats.unsupported+=old.unsupported+now.unsupported;
      for(const ref of old.values) if(!now.values.has(ref)&&!now.f.has(ref)) stats.cleared++;
      for(const [ref,val] of old.f){
        if(!now.f.has(ref)) add(name,ref,now.values.has(ref)?'Formula replaced by value':'Formula missing');
        else if(val===null || now.f.get(ref)===null) stats.skipped++;
        else if(val!==now.f.get(ref)) add(name,ref,'Formula edited');
      }
      for(const ref of now.f.keys()) if(!old.f.has(ref)) add(name,ref,'Formula added');
      for(const [addr,rules] of old.rules){
        if(!now.rules.has(addr)) add(name,addr,'Validation range missing');
        else if(JSON.stringify(rules.slice().sort())!==JSON.stringify(now.rules.get(addr).slice().sort()))
          add(name,addr,'Validation changed');
      }
      for(const addr of now.rules.keys()) if(!old.rules.has(addr)) add(name,addr,'Validation range added');
    }
    for(const name of b.keys()) if(!a.has(name)) add(name,'Whole tab','Sheet added');
    ensure(stats.tabs,'No sheet names match. Choose the filled and blank copies of the same version.');
    return {rows,stats};
  }
  function sample(){
    const table=(d)=>sheet('<worksheet><sheetData><row r="2"><c r="A2">'+(d?'<v>42</v>':'')+
      '</c><c r="C2">'+(d?'<f>A2*B2</f>':'')+'</c><c r="D2"><f>SUM(C2:C'+(d?'20':'19')+
      ')</f></c></row></sheetData>'+(d?'<dataValidations><dataValidation type="list" sqref="B2:B20"/></dataValidations>':'')+'</worksheet>');
    return check(new Map([['Orders',table(true)]]),new Map([['Orders',table(false)]]));
  }
  return {read,check,sample};
})();
