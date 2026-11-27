const fs=require('fs'),path=require('path');
const{chromium}=require('/Users/raeez/.npm/_npx/e41f203b7505f1fb/node_modules/playwright');
const root=path.resolve(__dirname,'../../..');
const target='checkpoint: SHA256(JCS(checkpoint_without_proof)).';
(async()=>{
 const browser=await chromium.launch({headless:true,executablePath:'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome'});
 const results=[];
 for(const [stage,file]of[['before',path.join(__dirname,'sez-stack.before.html')],['after',path.join(root,'sez-stack.html')]]){
  const page=await browser.newPage({viewport:{width:320,height:844},deviceScaleFactor:1});
  await page.route('**/*',r=>/googletagmanager|google-analytics/.test(r.request().url())?r.abort():r.continue());
  await page.goto('file://'+file,{waitUntil:'load',timeout:60000});await page.evaluate(()=>document.fonts.ready);await page.waitForTimeout(2000);
  for(const width of[320,375,390,1440]){
   await page.setViewportSize({width,height:844});await page.waitForTimeout(300);
   const info=await page.evaluate(target=>{
    const el=[...document.querySelectorAll('.article-body li')].find(x=>x.textContent.trim()===target);if(!el)throw new Error('Missing target');
    window.scrollTo({top:el.getBoundingClientRect().top+window.scrollY-180,behavior:'instant'});
    const b=el.getBoundingClientRect();return{width:document.documentElement.clientWidth,scrollWidth:document.documentElement.scrollWidth,documentHeight:document.documentElement.scrollHeight,text:el.textContent,tokenBox:{x:b.x,y:b.y,width:b.width,height:b.height,right:b.right},overflowWrap:getComputedStyle(el).overflowWrap,fontStatus:document.fonts.status};
   },target);
   await page.screenshot({path:path.join(__dirname,`${stage}-${width}.png`)});results.push({stage,...info});console.log(JSON.stringify(results.at(-1)));
  }
  await page.close();
 }
 await browser.close();fs.writeFileSync(path.join(__dirname,'measurements.json'),JSON.stringify(results,null,2));
})().catch(e=>{console.error(e);process.exit(1)});
