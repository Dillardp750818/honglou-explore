const {chromium}=require('playwright');
const {spawn,spawnSync}=require('node:child_process');
const fs=require('node:fs/promises');
const assert=require('node:assert/strict');
(async()=>{
 const server=spawn('python3',['-m','http.server','8765','--bind','127.0.0.1'],{stdio:'ignore'});
 let browser;
 try{
  for(let i=0;i<40;i++){try{if((await fetch('http://127.0.0.1:8765/')).ok)break;}catch{}await new Promise(r=>setTimeout(r,200));}
  const executable=['google-chrome','google-chrome-stable','chromium','chromium-browser'].map(c=>spawnSync('which',[c],{encoding:'utf8'}).stdout.trim()).find(Boolean);
  assert(executable,'Chrome executable unavailable');
  browser=await chromium.launch({executablePath:executable,headless:true,args:['--no-sandbox','--disable-dev-shm-usage']});
  const context=await browser.newContext({viewport:{width:1360,height:1100},acceptDownloads:true});
  const page=await context.newPage();const errors=[];page.on('pageerror',e=>errors.push(e.message));
  async function goto(hash){await page.goto('http://127.0.0.1:8765/#'+hash);await page.locator('#app>*').first().waitFor();await page.evaluate(async()=>{for(const img of document.querySelectorAll('#app img')){img.loading='eager';try{await img.decode();}catch{}}});assert.equal(await page.locator('#app img').evaluateAll(imgs=>imgs.filter(i=>!i.naturalWidth).length),0,'Broken images on '+hash);}
  for(const hash of ['home','explore','explore/building','explore/meeting','explore/map','explore/desk','timeline','archives','notebook','challenge','ask','record'])await goto(hash);
  await goto('timeline');await page.locator('.event-selector [data-year="5"]').click();assert.match(await page.locator('#event-detail').innerText(),/清帝宣布退位/);
  await goto('archives');assert.equal(await page.locator('.archive-card').count(),6);await page.locator('[data-archive-filter="照片"]').click();assert.equal(await page.locator('.archive-card').count(),2);await page.locator('#archive-search').fill('公报');assert.equal(await page.locator('.archive-card').count(),0);await page.locator('[data-archive-filter="全部"]').click();assert.equal(await page.locator('.archive-card').count(),1);await page.locator('[data-archive="4241"]').first().click();await page.locator('#modal [data-bookmark="archive:4241"]').click();assert.equal(await page.locator('#modal [data-bookmark]').getAttribute('aria-pressed'),'true');await page.locator('.close').click();
  await goto('notebook');assert.match(await page.locator('.saved-list').innerText(),/中华民国公报/);
  await goto('explore/building');await page.locator('[data-point="building:0"]').click();assert.equal(await page.locator('#modal [data-bookmark]').count(),1,'Duplicate bookmark buttons');await page.locator('#modal [data-bookmark="building:0"]').click();assert.equal(await page.locator('#modal [data-bookmark]').getAttribute('aria-pressed'),'true');await page.locator('.close').click();await page.locator('[data-note="building"]').fill('观察：红砖与拱门。资料：建筑身份。理解：空间承载历史。');
  await goto('notebook');assert.match(await page.locator('[data-note="building"]').inputValue(),/红砖与拱门/);await page.reload();await page.locator('[data-note="building"]').waitFor();assert.match(await page.locator('[data-note="building"]').inputValue(),/红砖与拱门/);assert.equal(await page.locator('.saved-list li').count(),2);
  const downloaded=page.waitForEvent('download');await page.locator('#export-notebook').click();const download=await downloaded;assert.match(await fs.readFile(await download.path(),'utf8'),/红砖与拱门/);
  await page.locator('.remove-saved[data-bookmark="building:0"]').click();assert.equal(await page.locator('.saved-list li').count(),1);
  await goto('challenge');const answers=[1,1,0,1,2,0];for(const answer of answers){await page.locator('[data-answer="'+answer+'"]').click();await page.locator('#next-question').click();}assert.match(await page.locator('.result-score').innerText(),/5/);
  await goto('home');console.log('SCREEN_HOME='+Buffer.from(await page.screenshot()).toString('base64'));
  await goto('archives');await page.locator('#archive-search').fill('');console.log('SCREEN_ARCHIVES='+Buffer.from(await page.screenshot()).toString('base64'));
  for(const width of[390,768]){await page.setViewportSize({width,height:844});for(const hash of['home','explore','explore/meeting','timeline','archives','notebook','record']){await goto(hash);const overflow=await page.evaluate(()=>document.documentElement.scrollWidth>innerWidth+1);assert.equal(overflow,false,'Horizontal overflow at '+width+' on '+hash);}}
  await page.setViewportSize({width:390,height:844});await goto('home');console.log('SCREEN_MOBILE='+Buffer.from(await page.screenshot()).toString('base64'));
  assert.deepEqual(errors,[],'Browser JavaScript errors');console.log('PASS: routes, all images, timeline, filters, bookmarks, note persistence, export, quiz and mobile widths.');
 }finally{if(browser)await browser.close();server.kill();}
})().catch(e=>{console.error(e);process.exitCode=1;});