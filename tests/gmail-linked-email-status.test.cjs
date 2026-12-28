const {test}=require('node:test');
const assert=require('node:assert/strict');
const express=require('express');
const register=require('../scripts/gmail-linked-email-status');

test('Gmail linked status uses authoritative ATS activities, isolates accounts and records, and fails safely',async()=>{
 const app=express();app.use(express.json());
 const original=global.fetch;let notes=[];let apiStatus=200;let reads=0;
 global.fetch=async(url,options)=>{
  if(new URL(url).hostname!=='api.example.test')return original(url,options);
  reads++;assert.equal(options.headers.Authorization,'Bearer test');
  return Response.json(notes,{status:apiStatus});
 };
 register(app,{API_HOST:'https://api.example.test/api/',API_REQUEST_TIMEOUT_MS:1000,readAccessToken:req=>(req.headers.authorization||'').replace(/^Bearer /,''),readApiResponse:r=>r.json()});
 const server=app.listen(0,'127.0.0.1');await new Promise(r=>server.once('listening',r));
 const endpoint=`http://127.0.0.1:${server.address().port}/api/gmail/linked-email-status`;
 const body={account:'Reviewer@Example.com',messageId:'message-1',recordId:'old-record',records:[{type:'contacts',id:'contact-1'},{type:'candidates',id:'candidate-1'}]};
 const request=(payload=body,auth=true)=>original(endpoint,{method:'POST',headers:{'Content-Type':'application/json',...(auth?{Authorization:'Bearer test'}:{})},body:JSON.stringify(payload)});
 try{
  assert.equal((await request(body,false)).status,401);assert.equal(reads,0);
  assert.equal((await request({...body,records:[{type:'jobs',id:'x'}]})).status,400);assert.equal(reads,0);
  notes=[{NoteDescription:'Gmail Email Context: '+JSON.stringify({account:'reviewer@example.com',messageId:'message-1'})}];
  assert.deepEqual((await(await request()).json()).linked,['contacts:contact-1','candidates:candidate-1']);
  assert.deepEqual((await(await request({...body,account:'other@example.com'})).json()).linked,[]);
  assert.deepEqual((await(await request({...body,messageId:'message-2'})).json()).linked,[]);
  notes=[];assert.deepEqual((await(await request()).json()).linked,[],'deleted activities must allow relinking');
  notes=[{NoteDescription:'Email Add-in Record ID: old-record\nSubject: Test'}];
  assert.equal((await(await request()).json()).linked.length,2,'legacy prepared record IDs are supported');
  notes={unexpected:true};assert.equal((await request()).status,502);
  notes={};apiStatus=401;assert.equal((await request()).status,401);
 }finally{global.fetch=original;await new Promise(r=>server.close(r));}
});
