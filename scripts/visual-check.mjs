import { chromium } from 'playwright';
import { readdir, readFile, mkdir, writeFile } from 'node:fs/promises';
import path from 'node:path';
const root=process.cwd(); const generated=path.join(root,'dist/svg'); const report=path.join(root,'dist/reports/visual-bounds.json');
async function files(dir){const out=[];for(const e of await readdir(dir,{withFileTypes:true})){if(e.isDirectory())out.push(...await files(path.join(dir,e.name)));else if(e.name.endsWith('.svg'))out.push(path.join(dir,e.name));}return out.sort();}
const browser=await chromium.launch({headless:true}); const page=await browser.newPage({viewport:{width:1600,height:1000}}); const results=[];
for(const file of await files(generated)){
 let svg=await readFile(file,'utf8'); svg=svg.replace(/<\?xml[^>]*>/,'').replace(/<svg /,'<svg style="display:block" width="1500" ');
 await page.setContent(`<html><body style="margin:0;padding:0">${svg}</body></html>`);
 const result=await page.evaluate(()=>{const svg=document.querySelector('svg');const vb=svg.viewBox.baseVal;const elements=[...svg.querySelectorAll('path,circle,line,rect,image')].filter(e=>e.getAttribute('width')!=='100%'&&e.id!=='bg-white');const boxes=elements.map(e=>{const r=e.getBoundingClientRect();return {title:e.querySelector('title')?.textContent??'',left:r.left,top:r.top,right:r.right,bottom:r.bottom}});return {viewBox:svg.getAttribute('viewBox'),overflow:boxes.filter(b=>b.left<-.5||b.right>vb.width+.5||b.top<-.5||b.bottom>vb.height+.5)};});
 results.push({file:path.relative(generated,file),...result});
}
await browser.close(); await mkdir(path.dirname(report),{recursive:true}); await writeFile(report,JSON.stringify(results,null,2)+'\n');
const failed=results.filter(r=>r.overflow.length); console.log(`Visually checked ${results.length} SVGs; clipping failures: ${failed.length}`); if(failed.length){console.error(JSON.stringify(failed,null,2));process.exitCode=1;}
