'use strict';
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const root=__dirname,app=path.join(root,'AppsScript'),out=path.join(root,'Preview');
const read=name=>fs.readFileSync(path.join(app,name),'utf8');
const pure={};vm.createContext(pure);
for(const name of ['Setup.gs','Members.gs','Report.gs','PersonalSchedule.gs'])vm.runInContext(read(name),pure);
const functions=['numberOrNull_','minutes_','dayEnd_','tracksAttendance_','reportDay_'].map(k=>pure[k].toString()).join('\n');
const demo=fs.readFileSync(path.join(root,'tests','preview-data.js'),'utf8');
const holidayLists=Object.fromEntries([...read('PersonalSchedule.gs').matchAll(/\['(HOLIDAYS_\d{4})','([^']+)'/g)].map(m=>[m[1],m[2]]));
const previewBasis=functions+'\nconst previewHolidayLists='+JSON.stringify(holidayLists)+';\n';
let html=read('Admin.html').replace(/<\?!= part_\('(\w+)'\) \?>/g,(_,name)=>read(name+'.html'));
html=html.replace('<span class="preview-label"></span>','<span class="preview-label">40명 미리보기</span>')
 .replace('</head>',()=>'<title>Attendance Board · 40명 프리뷰</title><script>'+previewBasis+demo+'</script></head>');
fs.mkdirSync(out,{recursive:true});
fs.writeFileSync(path.join(out,'관리자-프리뷰.html'),html);
const workerData=fs.readFileSync(path.join(root,'tests','preview-worker.js'),'utf8');
const worker=read('Worker.html').replace(/<\?!= part_\('(\w+)'\) \?>/g,(_,name)=>read(name+'.html'))
 .replace('</head>',()=>'<title>Attendance Board · 작업자 프리뷰</title><script>'+previewBasis+pure.personalNotice_.toString()+'\n'+workerData+'</script></head>');
fs.writeFileSync(path.join(out,'작업자-프리뷰.html'),worker);
