// Maintainer utility. The Workspace editor installer has no Node runtime dependency.
const fs=require('node:fs'),path=require('node:path');
const source=path.join(__dirname,'AppsScript'),out=path.join(__dirname,'QuickInstall');
fs.mkdirSync(out,{recursive:true});
const files=fs.readdirSync(source),read=f=>fs.readFileSync(path.join(source,f),'utf8');
const html=Object.fromEntries(files.filter(f=>f.endsWith('.html')).map(f=>[f.slice(0,-5),read(f)]));
// Keep the editor's installation entry point at the top of the single-file download.
const scriptFiles=['Setup.gs',...files.filter(f=>f.endsWith('.gs')&&f!=='Setup.gs')];
const scripts=scriptFiles.map(f=>read(f)
 .replace("HtmlService.createTemplateFromFile(page)","HtmlService.createTemplate(AB_PAGES_[page])")
 .replace("HtmlService.createHtmlOutputFromFile(name).getContent()","AB_PAGES_[name]"));
fs.writeFileSync(path.join(out,'Code.gs'),scripts.join('\n\n')+'\nconst AB_PAGES_ = '+JSON.stringify(html,null,2)+';\n');
fs.copyFileSync(path.join(source,'appsscript.json'),path.join(out,'appsscript.json'));
