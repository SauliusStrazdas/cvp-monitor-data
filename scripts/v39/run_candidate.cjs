const fs=require('fs'),vm=require('vm'),{stripTypeScriptTypes}=require('node:module'),assert=require('node:assert/strict');
const path=require('node:path'),dir=__dirname,fixture=JSON.parse(fs.readFileSync(process.argv[2]));
function noOp(){return new Proxy(function(){},{get:(_,p)=>p==='then'?undefined:noOp(),apply:()=>noOp()})}
class Range{
 constructor(t,r=0,c=0,n=t.rows.length-r,m=t.headers.length-c,head=false){Object.assign(this,{t,r,c,n,m,head})}
 getValues(){return this.head?[this.t.headers.slice()]:this.t.rows.slice(this.r,this.r+this.n).map(r=>r.slice(this.c,this.c+this.m))}
 setValues(a){for(let i=0;i<a.length;i++){assert(a[i].length===this.m); for(let j=0;j<a[i].length;j++)this.t.rows[this.r+i][this.c+j]=a[i][j]}}
 getAbsoluteResizedRange(n,m){return new Range(this.t,this.r,this.c,n,m)}
 getColumn(i){return new Range(this.t,this.r,this.c+i,this.n,1)}
 getRow(i){return new Range(this.t,this.r+i,this.c,1,this.m)}
 clear(){for(let i=this.r;i<this.r+this.n;i++)for(let j=this.c;j<this.c+this.m;j++)this.t.rows[i][j]=''}
 getFormat(){return noOp()} getDataValidation(){return noOp()}
}
class Table{
 constructor(x){Object.assign(this,structuredClone(x))}
 getRowCount(){return this.rows.length} getHeaderRowRange(){return new Range(this,0,0,1,this.headers.length,true)}
 getRangeBetweenHeaderAndTotal(){return new Range(this)} 
 addRows(i,a){a.forEach(r=>assert.equal(r.length,this.headers.length));this.rows.splice(i===-1?this.rows.length:i,0,...structuredClone(a))}
 deleteRowsAt(i,n){this.rows.splice(i,n)} getWorksheet(){return noOp()}
}
class Book{
 constructor(){this.tables=Object.fromEntries(Object.entries(fixture).map(([k,v])=>[k,new Table(v)]));this.signature='';this.control=[]}
 getTable(n){return this.tables[n]} getWorksheets(){return []}
 getWorksheet(n){let b=this;return {getRange(k){return {getValue(){return b.signature},setValue(x){b.signature=x},clear(){},setColumnHidden(){}}},getRangeByIndexes(r,c,n,m){return {setValues(a){if(r===0&&c===0)b.control=structuredClone(a)},setNumberFormat(){},getFormat(){return noOp()}}}}}
}
function load(n){let source=fs.readFileSync(path.join(dir,n),'utf8');let context=vm.createContext({console,ExcelScript:noOp(),Date,Map,Set});new vm.Script(stripTypeScriptTypes(source)).runInContext(context);return context.main}

const b=new Book();
try {
 const result=JSON.parse(load('main.candidate.ts')(b,fs.readFileSync(process.argv[3],'utf8'),process.argv[4],process.argv[5]));
 fs.writeFileSync(process.argv[6],JSON.stringify({result,tables:b.tables,control:b.control},null,2));
} catch(e) {console.error(String(e));process.exitCode=1;}
