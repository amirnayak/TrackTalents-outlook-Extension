const {test}=require('node:test');
const assert=require('node:assert/strict');
const enabled=require('../scripts/gmail-route-policy');
const production={productionHosting:true,apiHost:'https://api.tracktalents.com/api/',appHost:'https://www.tracktalents.com',publicUrl:'https://tracktalents-outlook-production-production.up.railway.app'};
test('Production Gmail stays off by default and requires explicit opt-in with matching endpoints',()=>{
 assert.equal(enabled(production),false);
 assert.equal(enabled({...production,enableProduction:'false'}),false);
 assert.equal(enabled({...production,enableProduction:'true'}),true);
 assert.throws(()=>enabled({...production,enableProduction:'true',apiHost:'https://testapi.tracktalents.com/api/'}));
 assert.throws(()=>enabled({...production,enableProduction:'true',publicUrl:''}));
 assert.equal(enabled({developmentHosting:true,apiHost:'https://testapi.tracktalents.com/api/',appHost:'https://newtest.tracktalents.com'}),true);
 assert.equal(enabled({}),false);
});
