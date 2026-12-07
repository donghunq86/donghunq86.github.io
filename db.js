const DB=(()=>{let db;
const open=()=>new Promise((ok,no)=>{const r=indexedDB.open('ledger',2);
r.onupgradeneeded=()=>{const d=r.result,mk=(n,o)=>{if(!d.objectStoreNames.contains(n))d.createObjectStore(n,o)};mk('companies',{keyPath:'id',autoIncrement:true});mk('entries',{keyPath:'k'});mk('prices',{keyPath:'date'});mk('settings',{keyPath:'key'});mk('payments',{keyPath:'id',autoIncrement:true})};
r.onsuccess=()=>{db=r.result;ok()};r.onerror=()=>no(r.error)});
const tx=(s,m,f)=>new Promise((ok,no)=>{const t=db.transaction(s,m);const q=f(t.objectStore(s));
t.oncomplete=()=>ok(q&&q.result);t.onerror=t.onabort=()=>no(t.error)});
return{open,all:s=>tx(s,'readonly',o=>o.getAll()),put:(s,v)=>tx(s,'readwrite',o=>o.put(v)),
del:(s,k)=>tx(s,'readwrite',o=>o.delete(k)),clear:s=>tx(s,'readwrite',o=>o.clear())}})();
