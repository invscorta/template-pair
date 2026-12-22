// Verification only. Test the original browser script in an isolated offline page.
const assert = require('node:assert/strict');
const path = require('node:path');
const fs = require('node:fs');
const { chromium } = require('playwright');
const JSZip = require('jszip');

async function smallBook(name, body, extra = '', compressed = true, macro = false) {
  // Synthetic ZIPs exercise only the XML subset used by the reader.
  const z = new JSZip();
  z.file('xl/workbook.xml', '<workbook xmlns:r="urn:fixture"><sheets><sheet name="' +
    name + '" r:id="rId1"/></sheets></workbook>');
  z.file('xl/_rels/workbook.xml.rels', '<Relationships><Relationship Id="rId1" Type="urn:fixture/worksheet" Target="worksheets/sheet1.xml"/></Relationships>');
  z.file('xl/worksheets/sheet1.xml', '<worksheet><sheetData><row r="2">' +
    body + '</row></sheetData>' + extra + '</worksheet>');
  if (macro) z.file('xl/vbaProject.bin', 'fixture only');
  return z.generateAsync({type:'nodebuffer',compression:compressed?'DEFLATE':'STORE'});
}

async function run(){
  const browser = await chromium.launch(process.env.PAIR_BROWSER ?
    {channel:process.env.PAIR_BROWSER} : {});
  try {
    const context = await browser.newContext({offline:true});
    const requests = [];
    context.on('request', r => requests.push([new URL(r.url()).protocol,r.resourceType()]));
    const page = await context.newPage();
    await page.addScriptTag({path:path.join(__dirname,'public','check.js')});
    const compare = async (a,b) => page.evaluate(async ([left,right]) => {
      const file = s => new File([Uint8Array.from(atob(s),x=>x.charCodeAt(0))], 'fixture.xlsx');
      const result = Pair.check(await Pair.read(file(left)),await Pair.read(file(right)));
      const kinds = {};
      for (const {kind} of result.rows) kinds[kind]=(kinds[kind]||0)+1;
      return {kinds,...result.stats};
    },[a.toString('base64'),b.toString('base64')]);
    const data = '<c r="A2"><v>123</v></c><c r="B2"><f>A2*2</f><v>246</v></c>';
    const rule = '<dataValidations><dataValidation type="list" sqref="C2:C120"/></dataValidations>';
    const left = await smallBook('Example',data,rule);
    const right = await smallBook('Example','<c r="B2"><v>246</v></c>','',false);
    assert.deepEqual(await compare(left,left),{kinds:{},tabs:1,formulas:1,cleared:0,skipped:0,unsupported:0});
    assert.deepEqual(await compare(left,right),{kinds:{'Formula replaced by value':1,'Validation range missing':1},tabs:1,formulas:1,cleared:1,skipped:0,unsupported:0});
    const cleared = await smallBook('Example','<c r="B2"><f>A2*2</f></c>',rule);
    assert.deepEqual(await compare(left,cleared),{kinds:{},tabs:1,formulas:1,cleared:1,skipped:0,unsupported:0});
    const missing = await smallBook('Example','',rule);
    assert.deepEqual((await compare(left,missing)).kinds,{'Formula missing':1});
    assert.deepEqual((await compare(missing,left)).kinds,{'Formula added':1});
    const changed = await smallBook('Example',data.replace('*2','*3'),rule.replace('list','whole'));
    assert.deepEqual((await compare(left,changed)).kinds,{'Formula edited':1,'Validation changed':1});
    assert.equal((await compare(left,await smallBook('Example',data.replace('<f>','<f t="array">'),rule))).skipped,1);
    await assert.rejects(compare(left,await smallBook('Other',data)),/No sheet names match/);
    await assert.rejects(compare(left,Buffer.from('bad file')),/unencrypted/);
    await assert.rejects(compare(left,await smallBook('Example',data,'',true,true)),/Macro-enabled/);
    await assert.rejects(compare(left,await smallBook('Example',data+data)),/unencrypted/);
    await assert.rejects(compare(left,await smallBook('Example',data,'<!DOCTYPE test>')),/unencrypted/);
    assert.equal((await page.evaluate(()=>Pair.sample())).rows.length,3);
    console.log('13 synthetic checks passed');
    const example = fs.readFileSync(path.join(__dirname,'README.md'),'utf8').replace(/\r\n/g,'\n').split('```html\n')[1].split('```')[0];
    const examplePath = path.join(__dirname,'public','example.html');
    assert.equal(fs.readFileSync(examplePath,'utf8').replace(/\r\n/g,'\n').trim(),example.trim());
    assert.ok(example.includes('<script src="check.js"></script>'));
    const trial = await context.newPage();
    await trial.goto(require('node:url').pathToFileURL(examplePath).href);
    async function demo(a,b){
      for (const [i,buffer] of [a,b].entries())
        await trial.locator('input').nth(i).setInputFiles({name:i+'.xlsx',mimeType:'application/octet-stream',buffer});
      await trial.locator('pre').evaluate(el=>{el.textContent='';});
      await trial.getByRole('button',{name:'Compare'}).click();
      await trial.waitForFunction(()=>document.querySelector('pre').textContent.length > 0,null,{timeout:5000});
      return trial.locator('pre').textContent();
    }
    assert.match(await demo(left,right),/Example \| B2 \| Formula replaced by value/);
    assert.match(await demo(left,Buffer.from('bad file')),/unencrypted/);
    assert.doesNotMatch(await demo(left,cleared),/Formula missing|Formula replaced/);
    console.log('README example passed positive, invalid and cleared-only checks');
    if(process.argv[2]) {
      // Aggregates only. Pre-downloaded, trusted pairs documented in README.
      for (const [prefix,tabs,formulas,cleared,missing] of [
        ['bakery',8,354,2501,0],['field',6,0,1913,0],['qa',5,351,300,4],['score',12,11531,13141,0]
      ]){
        const fixture = n=>fs.readFileSync(path.join(process.argv[2],prefix+n+'.xlsx'));
        const r = await compare(fixture(3),fixture(4));
        console.log(prefix,JSON.stringify(r));
        if (prefix==='qa') {
          const output = await demo(fixture(3),fixture(4));
          assert.deepEqual(output.split('\n').filter(l=>l.endsWith(' | Formula missing')).map(l=>l.split(' | ')[1]).sort(),['K7','K8','P7','P8']);
        }
        assert.deepEqual([r.tabs,r.formulas,r.cleared,(r.kinds['Formula missing']||0) +
          (r.kinds['Formula replaced by value']||0)],[tabs,formulas,cleared,missing]);
      }
    }
    assert.equal(requests.length,2);
    assert.deepEqual(requests,[['file:','document'],['file:','script']]);
    console.log('No network requests observed during checks');
  } finally {await browser.close();}
}
run().catch(e=>{console.error(e);process.exitCode=1;});
