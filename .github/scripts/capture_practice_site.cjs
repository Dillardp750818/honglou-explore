const {chromium}=require('playwright');
const fs=require('fs'),path=require('path'),cp=require('child_process');
const BASE='https://dillardp750818.github.io/honglou-explore/?v=2';
(async()=>{
 const out=path.resolve('presentation-review');fs.mkdirSync(out,{recursive:true});fs.mkdirSync(path.join(out,'screens'),{recursive:true});
 const browser=await chromium.launch({executablePath:process.env.CHROME_PATH||'/usr/bin/google-chrome',headless:true,args:['--no-sandbox','--disable-dev-shm-usage']});
 const context=await browser.newContext({viewport:{width:1600,height:1000},deviceScaleFactor:1});
 const page=await context.newPage();const errors=[];page.on('pageerror',e=>errors.push(e.message));
 async function route(r){await page.goto(BASE+'#'+r,{waitUntil:'networkidle',timeout:60000});await page.evaluate(()=>document.fonts.ready);await page.waitForTimeout(500);}
 async function snap(n){await page.screenshot({path:path.join(out,'screens',n+'.png'),fullPage:false});}
 for(const [r,n] of [['home','home'],['explore','explore'],['explore/building','scene'],['timeline','timeline'],['archives','archives'],['ask','ask']]){await route(r);await snap(n);console.log('CAPTURED',r);}
 await route('challenge');await page.locator('[data-quiz-start="mixed"]').first().click();await page.waitForTimeout(250);await snap('quiz');
 for(let i=0;i<6;i++){
  const ans=await page.evaluate(()=>questions[quizRound.ids[quizRound.cursor]].ok);
  await page.locator('[data-answer="'+ans+'"]').click();await page.waitForTimeout(150);await page.locator('#next-question').click();await page.waitForTimeout(150);
 }
 await snap('results');
 await route('record');await page.locator('#learner-name').fill('演示学习者');await page.locator('#learner-note').fill('把现场观察与史料对照，再通过作答和回看巩固理解。');await page.locator('#save-card').click();await page.waitForTimeout(200);await snap('record');
 const downloadPromise=page.waitForEvent('download',{timeout:15000});
 await page.locator('#download-card').click();const dl=await downloadPromise;await dl.saveAs(path.join(out,'screens','learning-card.png'));
 await context.close();
 const demo=await browser.newContext({viewport:{width:1280,height:720},recordVideo:{dir:path.join(out,'video-temp'),size:{width:1280,height:720}}});
 const p=await demo.newPage(),video=p.video();
 const pause=async(ms=1700)=>p.waitForTimeout(ms);
 async function visit(r){await p.goto(BASE+'#'+r,{waitUntil:'networkidle',timeout:60000});await p.evaluate(()=>document.fonts.ready);await pause();}
 await visit('home');await visit('explore');await visit('explore/building');
 await p.locator('[data-point]').first().click();await pause(2300);await p.locator('dialog .close').click();
 await visit('timeline');await p.locator('[data-year="3"]').first().click();await pause();
 await visit('archives');const archive=p.locator('[data-archive]').first();if(await archive.count()){await archive.click();await pause();await p.locator('dialog .close').click();}
 await visit('challenge');await p.locator('[data-quiz-start="mixed"]').first().click();await pause();await p.locator('[data-answer="0"]').click();await pause(2300);
 await visit('record');await p.locator('#learner-name').fill('演示学习者');await p.locator('#learner-note').fill('观察、核对、作答、记录，让学习在离馆后继续。');await p.locator('#save-card').click();await pause(2500);
 await demo.close();const raw=await video.path();
 cp.execFileSync('ffmpeg',['-y','-loglevel','error','-i',raw,'-c:v','libx264','-preset','fast','-crf','25','-pix_fmt','yuv420p','-movflags','+faststart',path.join(out,'honglou-demo.mp4')],{stdio:'inherit'});
 await browser.close();
 if(errors.length)throw Error('Browser errors: '+JSON.stringify(errors));
 fs.writeFileSync(path.join(out,'browser-check.json'),JSON.stringify({url:BASE,routes:['home','explore','explore/building','timeline','archives','ask','challenge','record'],questionCount:20,quizPerRound:6,cardExport:true,errors,demo:'honglou-demo.mp4'},null,2));
 console.log('BROWSER_CHECK_OK');
})().catch(e=>{console.error(e);process.exit(1)});
