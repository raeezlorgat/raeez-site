const fs=require('fs');
const path=require('path');
const {chromium}=require('/Users/raeez/.npm/_npx/e41f203b7505f1fb/node_modules/playwright');
const root=path.resolve(__dirname,'../..');
const out=path.join(__dirname,'after');fs.mkdirSync(out,{recursive:true});
(async()=>{const browser=await chromium.launch({headless:true,executablePath:'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome'});const results=[];
 for(const file of process.argv.slice(2))for(const [label,width,height] of [['desktop',1440,1000],['narrow',390,844]]){
  const page=await browser.newPage({viewport:{width,height},deviceScaleFactor:1});
  await page.route('**/*',r=>/googletagmanager|google-analytics/.test(r.request().url())?r.abort():r.continue());
  await page.goto('file://'+path.join(root,file),{waitUntil:'load',timeout:60000});await page.evaluate(()=>document.fonts.ready);await page.waitForTimeout(2000);
  const heights=[];for(let i=0;i<3;i++){heights.push(await page.evaluate(()=>document.documentElement.scrollHeight));await page.waitForTimeout(300);}
  const info=await page.evaluate(()=>({width:document.documentElement.clientWidth,scrollWidth:document.documentElement.scrollWidth,textLength:document.body.innerText.length,fontStatus:document.fonts.status,images:[...document.images].filter(x=>!x.complete||x.naturalWidth===0).map(x=>x.src),titles:document.querySelectorAll('h1').length,annotation:document.body.innerText.includes('this is actually huge'),firstCellSize:document.querySelector('td')?getComputedStyle(document.querySelector('td')).fontSize:null}));
  if(new Set(heights).size!==1||info.textLength<200||info.fontStatus!=='loaded')throw new Error('Unstable/empty '+file);
  if(file==='competitive-topologies.html'&&info.titles!==1)throw new Error('Duplicated title');
  if(file==='moxie.html'&&info.annotation)throw new Error('Annotation remains');
  if(file==='programmable-institutions-portfolio.html'&&label==='narrow'&&parseFloat(info.firstCellSize)<16)throw new Error('Tiny text remains');
  const stem=file.replace('.html','')+'-'+label;
  for(const [pos,y] of [['top',0],['middle',heights[0]/2],['end',heights[0]]]){await page.evaluate(y=>window.scrollTo(0,y),y);await page.waitForTimeout(100);await page.screenshot({path:path.join(out,stem+'-'+pos+'.png')});}
  results.push({file,viewport:label,heights,...info});console.log(JSON.stringify(results.at(-1)));await page.close();
 }
 await browser.close();fs.writeFileSync(path.join(out,'checks-'+process.argv.slice(2).join('_')+'.json'),JSON.stringify(results,null,2));
})().catch(e=>{console.error(e);process.exit(1)});
