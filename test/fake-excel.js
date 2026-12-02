// テスト用のExcelもどき。セル値は本物のように保持、それ以外の操作は記録だけ。
(function(){
  const log = window.__excelLog = [];
  const grids = {}; // sheet -> {"r,c": v}
  const colNum = s => s.split('').reduce((n,ch)=>n*26+ch.charCodeAt(0)-64,0);
  const colStr = n => { let s=''; while(n>0){const m=(n-1)%26; s=String.fromCharCode(65+m)+s; n=Math.floor((n-1)/26);} return s; };
  function parse(a){ const [p,q] = a.split('!').pop().split(':'); const f=x=>{const m=x.match(/([A-Z]+)(\d+)/); return [ +m[2]-1, colNum(m[1])-1 ];}; const s=f(p), e=q?f(q):s; return {r:s[0],c:s[1],rows:e[0]-s[0]+1,cols:e[1]-s[1]+1}; }
  const addr = (sh,r,c,rows,cols)=> `${sh}!${colStr(c+1)}${r+1}` + (rows>1||cols>1?`:${colStr(c+cols)}${r+rows}`:'');
  const noop = (name) => new Proxy(function(){}, { get:(t,k)=> k==='then'?undefined: noop(name+'.'+String(k)), set:(t,k,v)=>{log.push(['set',name+'.'+String(k),v]);return true;}, apply:(t,th,args)=>{log.push(['call',name,args]); return noop(name+'()');} });
  function Range(sh,r,c,rows,cols){
    const g = grids[sh] || (grids[sh]={});
    const self = {
      get address(){return addr(sh,r,c,rows,cols)}, rowCount:rows, columnCount:cols,
      get values(){ return Array.from({length:rows},(_,i)=>Array.from({length:cols},(_,j)=>{const v=g[(r+i)+','+(c+j)]; return v===undefined?'':(typeof v==='string'&&v.startsWith('=')?0:v);})); },
      get formulas(){ return Array.from({length:rows},(_,i)=>Array.from({length:cols},(_,j)=>g[(r+i)+','+(c+j)] ?? '')); },
      set formulas(vals){ vals.forEach((row,i)=>row.forEach((v,j)=>g[(r+i)+','+(c+j)]=v)); log.push(['write',self.address]); },
      set numberFormat(v){ log.push(['numberFormat',self.address,v[0][0]]); },
      load(){}, getResizedRange:(dr,dc)=>Range(sh,r,c,rows+dr,cols+dc),
      getRow:(i)=>Range(sh,r+i,c,1,cols), getLastCell:()=>Range(sh,r+rows-1,c+cols-1,1,1),
      getOffsetRange:(dr,dc)=>Range(sh,r+dr,c+dc,rows,cols),
      format: noop(`format(${addr(sh,r,c,rows,cols)})`), sort: noop('sort'),
      removeDuplicates:(cols2,h)=>{log.push(['removeDuplicates',cols2,h]); return {removed:1,uniqueRemaining:3,load(){}};},
    };
    return self;
  }
  function used(sh){ const g=grids[sh]||{}; const ks=Object.keys(g); if(!ks.length) return null; let R=0,C=0; ks.forEach(k=>{const [a,b]=k.split(',').map(Number); R=Math.max(R,a); C=Math.max(C,b);}); return Range(sh,0,0,R+1,C+1); }
  const sheets = ['Sheet1']; let active='Sheet1';
  function Sheet(name){ return { name, isNullObject:false, load(){}, activate(){active=name;},
    getRange:(a)=>{const p=parse(a); return Range(name,p.r,p.c,p.rows,p.cols)},
    getUsedRange:()=>used(name)||Range(name,0,0,1,1),
    getUsedRangeOrNullObject:()=>{const u=used(name); return u?Object.assign(u,{isNullObject:false}):{isNullObject:true,load(){}}},
    tables:{add:(a,h)=>{log.push(['table',name,a,h]); return {name:'Table1',load(){},getRange:()=>({format:noop('tfmt')})};}},
    charts:{add:(t,rg,s)=>{log.push(['chart',name,t,rg.address,s]); return {title:{},setPosition:(p)=>log.push(['chartPos',p])};}},
    autoFilter: noop('autoFilter'),
  };}
  const ctx = { workbook: {
    worksheets: { get items(){return sheets.map(Sheet)}, load(){}, getActiveWorksheet:()=>Sheet(active),
      getItemOrNullObject:(n)=> sheets.includes(n)?Sheet(n):{isNullObject:true},
      add:(n)=>{sheets.push(n); log.push(['addSheet',n]); return Sheet(n);} },
    getSelectedRange:()=>{ const u=used(active)||Range(active,0,0,1,1); return u; },
  }, sync: async()=>{} };
  window.Excel = { run: async (fn)=> fn(ctx) };
  window.__grids = grids;
})();
