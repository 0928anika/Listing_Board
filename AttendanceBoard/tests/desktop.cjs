'use strict';
// Run with Playwright and a local Chromium browser. No network or Workspace connection is required.
const {chromium}=require('playwright'),assert=require('node:assert/strict'),path=require('node:path'),{pathToFileURL}=require('node:url');
const root=path.resolve(__dirname,'..');
(async()=>{
 const browser=await chromium.launch({executablePath:process.env.ATTENDANCE_BROWSER||undefined,headless:true});
 try{
  const page=await browser.newPage({viewport:{width:1440,height:900},locale:'ko-KR'});
  const errors=[];page.on('pageerror',e=>errors.push(String(e)));
  const url=pathToFileURL(path.join(root,'Preview','관리자-프리뷰.html')).href;
  await page.goto(url);
  const issues=page.locator('#daily > .tablebox tbody tr');
  const date=d=>page.locator('[data-date="'+d+'"]');
  await date('2026-12-14').waitFor();
  assert.equal(await issues.count(),6);
  assert.equal(await issues.filter({hasText:'출근 정정'}).count(),1);
  assert.match(await date('2026-12-11').getAttribute('aria-label'),/조기퇴근 1명/);
  assert.equal(await date('2026-12-11').locator('.late-dot').count(),1);
  assert.equal(await date('2026-12-10').locator('.missing-dot').count(),1);
  assert.equal(await date('2026-12-14').locator('.missing-dot').count(),1);
  assert.equal(await date('2026-12-14').locator('.correction-triangle').count(),1);
  assert.equal(await date('2026-12-03').locator('.correction-triangle').count(),0);
  assert.match(await page.locator('.counts').innerText(),/지각 3명/);
  assert.match(await page.locator('.counts').innerText(),/출근 미기록 2명/);
  assert.equal(await page.locator('main > section').count(),3);
  assert.equal(await page.locator('#fullDay table').count(),0);
  if(process.env.ATTENDANCE_SHOT)await page.screenshot({path:process.env.ATTENDANCE_SHOT});
  await page.locator('#fullDay summary').click();await page.waitForSelector('#fullDay table');
  assert.equal(await page.locator('#fullDay tbody tr').count(),40);
  await page.locator('#fullDay summary').click();
  await page.locator('[data-person="W1"]').click();
  assert(await page.locator('#drawer').isVisible());
  assert((await page.locator('#panel tbody tr').count())>1);
  assert((await page.locator('#drawer').boundingBox()).x>880);
  await page.locator('#panel [data-day="2026-12-14"]').click();
  await page.locator('#panel').getByText('출근 정정',{exact:true}).click();
  await page.locator('input[name=at]').first().fill('2026-12-14T09:30');
  await page.locator('input[name=reason]').first().fill('시각 확인');
  await page.getByRole('button',{name:'정정 저장'}).first().click();
  await page.waitForFunction(()=>document.getElementById('feedback').textContent.includes('반영'));
  assert((await page.locator('#panel').innerText()).includes('09:47'));
  await page.locator('#close').click();assert.equal(await issues.count(),6);
  const fixed=issues.filter({has:page.locator('[data-member="W1"]')});
  assert.match(await fixed.innerText(),/출근 정정/);assert.equal(await fixed.locator('.issue.late').count(),0);
  await date('2026-12-03').click();
  await issues.getByRole('button',{name:'김서연'}).click();
  await page.locator('#panel').getByText('출근 정정',{exact:true}).click();
  await page.locator('input[name=at]').first().fill('2026-12-03T09:30');
  await page.locator('input[name=reason]').first().fill('원본 대조');
  await page.getByRole('button',{name:'정정 저장'}).first().click();
  await page.waitForFunction(()=>document.getElementById('feedback').textContent.includes('반영'));
  await page.locator('#close').click();
  assert.equal(await issues.count(),1);assert.match(await issues.innerText(),/출근 정정/);
  assert.deepEqual(await date('2026-12-03').locator('.markers i').evaluateAll(nodes=>nodes.map(n=>n.className)),['correction-triangle']);
  await date('2026-12-29').click();
  await page.getByText('예정된 근무일입니다.').waitFor();assert.equal(await issues.count(),0);
  await date('2026-12-10').click();
  await page.locator('#fullDay summary').click();await page.waitForSelector('#fullDay table');
  const all=page.locator('#fullDay tbody tr');
  const short=all.filter({hasText:'단축 근무'});
  assert.deepEqual(await short.locator('td').allTextContents(),['09:27','16:01','단축 근무','정상']);
  assert.deepEqual(await all.filter({hasText:'연차'}).locator('td').allTextContents(),['—','—','연차','—']);
  for(const [key,col] of [['arrive',0],['leave',1]]){
    const sort=page.locator('[data-sort="'+key+'"]');
    for(const direction of ['ascending','descending']){
      await sort.click();assert.equal(await sort.locator('..').getAttribute('aria-sort'),direction);
      const values=await all.locator('td:nth-of-type('+(col+1)+')').allTextContents();
      const times=values.filter(t=>t!=='—');
      assert.deepEqual(times,direction==='ascending'?times.slice().sort():times.slice().sort().reverse());
      if(key==='leave'){
        const position=direction==='ascending'?0:times.length;
        assert.equal(values[position],'—');
        assert.match(await all.nth(position).innerText(),/퇴근 미기록/);
      }
      assert.match(await all.last().innerText(),/연차|휴무/);
    }
  }
  await page.locator('#fullDay summary').click();
  await page.locator('#daily tr').filter({hasText:'퇴근 미기록'}).getByRole('button').first().click();
  assert((await page.locator('#panel').innerText()).includes('자동 마감'));
  await page.keyboard.press('Escape');
  await page.locator('#prevDate').click();await date('2026-11-01').waitFor();
  await page.locator('#prevDate').click();await date('2026-10-01').waitFor();
  assert.match(await page.locator('#daily').innerText(),/당시 일정/);
  await page.locator('#today').click();await date('2026-12-14').waitFor();
  for(const width of [1024,859,390,320]){
    await page.setViewportSize({width,height:768});
    assert(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth));
    assert(await page.locator('#monthlyTitle').isVisible());
  }
  await page.goto(pathToFileURL(path.join(root,'Preview','작업자-프리뷰.html')).href);
  await page.getByRole('button',{name:'출근하기'}).waitFor();await page.locator('#noticeList .notice-card').first().waitFor();
  assert.equal(await page.locator('#punchCard').getAttribute('data-phase'),'ready');
  assert.equal(await page.locator('h1').innerText(),'김서연님, 안녕하세요');
  assert.doesNotMatch(await page.locator('#punchCard').innerText(),/출퇴근 기록|현재 시각|서울 기준/);
  assert.match(await page.locator('#clockHM').innerText(),/^\d\d:\d\d$/);
  for(const [width,height] of [[1280,800],[390,844],[320,640]]){
    await page.setViewportSize({width,height});
    const badge=await page.locator('#state').boundingBox(), times=await page.locator('.times').boundingBox();
    assert(Math.abs(badge.x+badge.width-times.x-times.width)<2);
    assert(times.y-badge.y-badge.height<=8);
    const btn=await page.locator('#punch').boundingBox();
    assert(btn.height>=44&&btn.y+btn.height<=height);assert(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth));
    const shot=width===1280?process.env.ATTENDANCE_WORKER_SHOT:width===390?process.env.ATTENDANCE_MOBILE_SHOT:null;
    if(shot)await page.screenshot({path:shot});
  }
  await page.setViewportSize({width:1024,height:768});
  await page.evaluate(()=>{
    const orig=window.rpc;window.scheduleCalls=[];window.closedDates=[];window.failDismiss=true;
    window.rpc=(name,...args)=>{
      window.scheduleCalls.push(name);
      if(name==='dismissMyScheduleNotices'){
        window.closedDates.push(args[0]);
        if(window.failDismiss){window.failDismiss=false;return Promise.reject(Error('test timeout'));}
      }
      return orig(name,...args);
    };
  });
  const notice=day=>page.locator('[data-notice-day="2026-12-'+day+'"]');
  const cell=day=>page.locator('button[data-day="2026-12-'+day+'"]');
  const missingCard=day=>page.waitForFunction(d=>!document.querySelector('[data-notice-day="2026-12-'+d+'"]'),day);
  await notice('11').getByRole('button',{name:'근무 일정 수정'}).click();
  await notice('11').locator('.notice-editor #myDay').getByText('2026-12-11',{exact:true}).waitFor();
  await page.locator('#planType').selectOption('반차');
  await page.locator('#planStart').fill('14:30');
  await notice('14').getByRole('button',{name:'닫기'}).click();
  await notice('14').getByText(/다시 시도/).waitFor();assert.equal(await notice('09').count(),1);
  await notice('14').getByRole('button',{name:'닫기'}).click();await missingCard('14');
  assert(await notice('09').isVisible());assert(await notice('10').isVisible());
  assert.equal(await page.locator('#planStart').inputValue(),'14:30');
  assert(await page.evaluate(()=>window.closedDates.every(keys=>keys.length===1&&keys[0].startsWith('2026-12-14/'))));
  assert.equal(await page.locator('#scheduleDialog').isVisible(),false);
  assert.equal(await page.evaluate(()=>window.scheduleCalls.includes('myScheduleMonth')),false);
  assert.equal(await page.locator('#recordedIn').innerText(),'14:28\n지각');
  assert.deepEqual(await page.locator('#actualTime thead th').allTextContents(),['구분','출근','퇴근']);
  assert.deepEqual(await page.locator('#actualTime tbody th').allTextContents(),['예정','실제']);
  assert.deepEqual(await page.locator('#planType option').allTextContents(),['기본 일정','단축 근무','주말공휴일지원근무','반차','연차','휴무','기타 근무시간 변경']);
  assert.equal(await page.locator('#expectedIn').innerText(),'09:30');
  await page.locator('#planType').selectOption('반차');
  await page.locator('#planStart').fill('14:30');await page.locator('#planEnd').fill('18:30');
  await page.locator('#planForm button.save').click();await page.locator('#planForm').waitFor({state:'hidden'});assert.equal(await page.getByText(/일정을 저장했습니다/).count(),0);
  assert.equal(await page.locator('#scheduleDialog').isVisible(),false);
  await missingCard('11');await page.locator('#openSchedule').click();
  await cell('11').click();
  assert.match(await cell('11').innerText(),/반차/);assert.match(await cell('11').innerText(),/정상출근/);assert.match(await cell('11').innerText(),/정상퇴근/);
  assert.match(await cell('08').innerText(),/연차/);assert.match(await cell('09').innerText(),/출근 미기록/);assert.match(await cell('10').innerText(),/조기퇴근/);
  assert.equal(await cell('15').innerText(),'15');assert.match(await cell('15').getAttribute('aria-label'),/근무 예정/);
  assert.equal(await page.locator('#myDays').getByText('근무 예정',{exact:true}).count(),0);
  assert.notEqual(await cell('15').evaluate(e=>getComputedStyle(e).backgroundColor),await cell('25').evaluate(e=>getComputedStyle(e).backgroundColor));
  assert.match(await cell('06').innerText(),/휴무/);assert.match(await cell('25').innerText(),/휴무/);
  assert(!(await page.locator('#actualTime').innerText()).includes('지각'));
  assert((await page.locator('#actualTime').innerText()).includes('14:28'));
  assert.equal(await page.locator('#expectedIn').innerText(),'14:30');assert.equal(await page.locator('#recordedIn').innerText(),'14:28');
  if(process.env.ATTENDANCE_SCHEDULE_SHOT)await page.screenshot({path:process.env.ATTENDANCE_SCHEDULE_SHOT});
  await page.locator('#deletePlan').click();await page.waitForFunction(()=>!document.getElementById('planFields').disabled&&document.getElementById('planType').value==='');
  assert((await page.locator('#actualTime').innerText()).includes('지각'));
  await notice('11').waitFor({state:'attached'});assert.equal(await notice('14').count(),0);
  await cell('10').click();await page.locator('#planType').selectOption('기타 근무시간 변경');
  await page.locator('#planEnd').fill('18:00');await page.locator('#applyPlan').click();await page.waitForFunction(()=>!document.getElementById('planFields').disabled&&!document.getElementById('planForm').hidden);
  assert.equal(await notice('10').count(),1);assert.match(await cell('10').innerText(),/조기퇴근/);
  await page.locator('#planEnd').fill('17:45');await page.locator('#applyPlan').click();
  await missingCard('10');await page.waitForFunction(()=>!document.getElementById('planFields').disabled&&!document.getElementById('planForm').hidden);assert.equal(await notice('09').count(),1);
  await page.locator('#bulkMode').click();assert(await page.locator('#applyPlan').isDisabled());assert(await page.locator('#actualTime').isHidden());
  assert.equal(await page.getByRole('button',{name:'월 전체 선택'}).count(),0);
  await cell('09').click();await cell('22').click();await page.locator('#planType').selectOption('연차');await page.locator('#applyPlan').click();
  await page.waitForFunction(()=>!document.getElementById('planFields').disabled&&!document.getElementById('planForm').hidden);await missingCard('09');
  assert.equal(await notice('11').count(),1);
  await page.locator('#bulkMode').click();await page.locator('#pickWork').click();
  await page.locator('#pickNone').click();assert(await page.locator('#applyPlan').isDisabled());await cell('16').click();await cell('18').click();await cell('16').click();
  assert.equal(await page.locator('button[data-day][aria-pressed=true]').count(),1);
  await page.locator('#pickWork').click();
  for(const day of ['08','09','10','17','21','22','25','26'])assert.equal(await cell(day).getAttribute('aria-pressed'),'false');
  const picked=await page.locator('button[data-day][aria-pressed=true]').count();
  assert(picked>10);await page.locator('#planStart').fill('10:00');await page.locator('#planEnd').fill('16:00');
  await page.locator('#applyPlan').click();await page.waitForFunction(()=>!document.getElementById('planFields').disabled&&!document.getElementById('planForm').hidden);
  assert.equal(await page.evaluate(()=>window.scheduleCalls.filter(n=>n==='saveMySchedules').length),2);
  assert.match(await cell('15').innerText(),/단축 근무/);assert.match(await cell('08').innerText(),/연차/);
  await page.setViewportSize({width:390,height:844});
  assert(await page.locator('#scheduleDialog').evaluate(e=>e.scrollWidth<=e.clientWidth));
  await cell('15').click();assert.equal(await page.locator('#planEnd').inputValue(),'16:00');
  await page.locator('#bulkMode').click();await page.locator('#pickWork').click();
  await page.evaluate(()=>{
    previewPlans.set('2027-01-02',{type:'정상근무',start:'',end:''});
    previewPlans.set('2027-01-03',{type:'주말·공휴일 지원 근무',start:'21:00',end:'02:30'});
  });
  await page.locator('#nextMonth').click();await page.locator('button[data-day="2027-01-01"]').click();
  assert.equal(await page.locator('#dayKind').innerText(),'공휴일');assert.equal(await page.locator('#bulkMode').getAttribute('aria-pressed'),'false');
  assert.deepEqual(await page.locator('#actualTime td').allTextContents(),['—','—','—','—']);
  await page.locator('button[data-day="2027-01-02"]').click();assert.equal(await page.locator('#dayKind').innerText(),'정상근무');
  assert(await page.locator('#selectPrompt').isVisible());assert(await page.locator('#applyPlan').isDisabled());assert.equal(await page.locator('#expectedIn').innerText(),'09:30');
  await page.locator('#planType').selectOption({label:'기본 일정'});assert(await page.locator('#applyPlan').isEnabled());
  await page.locator('#applyPlan').click();await page.waitForFunction(()=>!document.getElementById('planFields').disabled&&!document.getElementById('planForm').hidden);
  assert.equal(await page.locator('#expectedIn').innerText(),'—');assert.equal(await page.locator('#dayKind').innerText(),'휴무');
  await page.locator('button[data-day="2027-01-03"]').click();
  assert.equal(await page.locator('#expectedOut').innerText(),'02:30\n다음 날');assert.equal(await page.locator('#recordedOut').innerText(),'—');
  assert(await page.locator('#actualTime').evaluate(t=>t.scrollWidth<=t.clientWidth));
  await page.locator('#closeSchedule').click();await notice('11').getByRole('button',{name:'닫기'}).click();
  await page.locator('#noticeBox').waitFor({state:'hidden'});
  await page.getByRole('button',{name:'출근하기'}).click();
  await page.getByRole('button',{name:'퇴근하기'}).waitFor();assert.equal(await page.locator('#punchCard').getAttribute('data-phase'),'working');
  await page.getByRole('button',{name:'퇴근하기'}).click();
  await page.getByText('퇴근 완료',{exact:true}).waitFor();
  assert.equal(await page.locator('#punchCard').getAttribute('data-phase'),'done');assert(await page.locator('#punch').isDisabled());
  assert.deepEqual(errors,[]);console.log('PASS Chromium desktop 1440×900 and 1024×768, single dashboard, exceptions, late dates and totals, 40-person disclosure, audited correction, month changes and responsive calendar and worker punches, inline notice editing, per-day dismissal and automatic notice reconciliation after single and bulk edits, color-coded planned days, smartphone layout and monthly batch selections');
 }finally{await browser.close();}
})().catch(e=>{console.error(e);process.exitCode=1;});
