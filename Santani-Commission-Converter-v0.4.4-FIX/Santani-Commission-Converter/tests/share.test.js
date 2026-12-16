import test from 'node:test';
import assert from 'node:assert/strict';
import {share,recipients} from '../src/engines/share.js';

test('Monthly split conserves whole rupiah for one to five recipients',()=>{
  for(let month=0;month<12;month++) for(let n=1;n<=5;n++) for(let total=0;total<500;total++){
    const {ar,values}=share(total,n,month);
    assert.equal(ar+values.reduce((a,b)=>a+b),total);
    assert.equal(ar,Math.round(total*0.6));
    assert.ok(Math.max(...values)-Math.min(...values)<=1);
  }
});
test('Rotate the remainder by name and group across different monthly lineups',()=>{
  const parts=[['A','B','C'],['B','C','A'],['A','B','D']].map((names,m)=>share(10000000,3,m,names));
  assert.deepEqual(recipients(parts,[0,1,2]).map(r=>r.vals),[
    [1333334,1333333,1333333],[1333333,1333334,1333333],[1333333,1333333,0],[0,0,1333334]
  ]);
});
