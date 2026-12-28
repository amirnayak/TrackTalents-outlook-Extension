const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');

test('Submit Resume To Contact bypasses attachment import when no Resume is present',()=>{
 const source=fs.readFileSync('public/taskpane.js','utf8');
 const start=source.indexOf('function handleActionRequest(actionId) {');
 const end=source.indexOf('\nfunction ',start+1);
 const handler=source.slice(start,end);
 for(const [attachments,action,expected] of [
  [[], 'submit-resume-contact','direct'],
  [[{name:'signature.png'}], 'submit-resume-contact','direct'],
  [[{name:'candidate.pdf'}], 'submit-resume-contact','import'],
  [[], 'add-candidate','import'],
 ]){
  const calls=[];
  const context={readCurrentItem:()=>calls.push('read'),isAttachEmailAction:()=>false,openAttachEmailPanel:()=>{},
   getImportableAttachments:()=>attachments,isResumeFile:name=>/\.(pdf|docx?|rtf|txt)$/i.test(name),
   isResumeImportAction:id=>['submit-resume-contact','add-candidate'].includes(id),
   openImportModal:()=>calls.push('import'),handleDirectActionLaunch:()=>calls.push('direct'),
   state:{auth:{accessToken:'test'}},isTokenExpired:()=>false,reserveActionWindow:()=>({})};
  vm.runInNewContext(handler+'\nhandleActionRequest('+JSON.stringify(action)+');',context);
  assert.equal(calls[0],'read');assert.equal(calls.at(-1),expected);
 }
});
