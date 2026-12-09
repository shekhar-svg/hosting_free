'use strict';
const $=id=>document.getElementById(id);
const KEY='officeLaptopStock_v2';
const STATUSES=['In Stock','Dispatched','Issued','Sold','Repair','Replacement','Dent'];
const FIELDS=['serial','brand','generation','model','specs','enquiry','purchaseDate','purchasePrice','supplier','invoice','warranty','status','holder','sellingPrice','movementDate','notes'];
const HEADERS=['Serial Number','Brand','Processor Generation','Model','Specifications','Customer Enquiry','Purchase Date','Purchase Cost','Supplier','Purchase Invoice','Warranty Expiry','Status','Customer / Staff','Selling Price','Issue / Status Date','Notes'];
// Supabase project settings: paste your Project URL and Publishable key below. Never use a secret/service-role key here.
const SUPABASE_URL='https://vxukuuyglinpsrnlfvor.supabase.co';
const SUPABASE_PUBLISHABLE_KEY='sb_publishable_egqYq3Sx4QzqsTVPu2sgiA_hc-evDm6';
const supabaseClient=(window.supabase&&SUPABASE_URL.startsWith('https://')&&SUPABASE_PUBLISHABLE_KEY.startsWith('sb_publishable_'))?window.supabase.createClient(SUPABASE_URL,SUPABASE_PUBLISHABLE_KEY):null;
let remoteSyncEnabled=false,remoteSyncQueues={},storageSyncInstalled=false;
let currentRole=null,editingId=null,laptops=loadData();
const EMP_KEY='dosElectronicsEmployees_v1',COURIER_KEY='dosElectronicsCouriers_v1',PAYROLL_KEY='dosElectronicsPayroll_v1',CUSTOMER_KEY='dosElectronicsCustomers_v1';
// Employee Laptop Management
const EMP_LAPTOP_KEY = 'dosElectronicsEmployeeLaptops_v1';

// Names correspond to the worksheet tabs in the supplied Excel workbook.
const EMPLOYEE_LAPTOP_BRANCHES = [
  'Core Blore',
  'core Hyd',
  'core chennai',
  'NON IT Mashreq bank',
  'Mashreq Bank- 1',
  'Morgan stanley',
  'core exit',
  'credit suisse',
  'DEPUTED exit',
  'monitor',
  'Quad eye',
  'Tcs'
];

let employeeLaptops = readStore(EMP_LAPTOP_KEY, []);
let employees=readStore(EMP_KEY,[]),couriers=readStore(COURIER_KEY,[]),payrolls=readStore(PAYROLL_KEY,[]),customers=loadCustomers();
function readStore(key,fallback){try{const v=JSON.parse(localStorage.getItem(key)||'null');return Array.isArray(v)?v:fallback}catch{return fallback}}
function writeStore(key,value){try{localStorage.setItem(key,JSON.stringify(value));return true}catch(e){alert('Could not save. Browser storage may be full. Download a backup.');return false}}
function loadCustomers(){
  // Prefer a populated store over an empty newer-version key, so legacy customer
  // records are not hidden by an empty migration key.
  let emptyFallback=null;
  for(const key of [CUSTOMER_KEY,'dosElectronicsCustomers_v1','officeCustomers_v1','customers']){
    try{
      const raw=localStorage.getItem(key);if(!raw)continue;
      const data=JSON.parse(raw);const list=Array.isArray(data)?data:(Array.isArray(data.customers)?data.customers:null);if(!list)continue;
      const cleaned=list.filter(x=>x&&String(x.name||x.customerName||'').trim()).map(x=>({...x,id:x.id||makeId('CUS'),name:String(x.name||x.customerName||'').trim(),address:String(x.address||x.customerAddress||'').trim(),phone:String(x.phone||'').trim(),email:String(x.email||'').trim(),gstin:String(x.gstin||x.gst||'').trim()}));
      if(cleaned.length){if(key!==CUSTOMER_KEY){try{localStorage.setItem(CUSTOMER_KEY,JSON.stringify(cleaned))}catch(e){console.warn('Could not migrate customer records',e)}}return cleaned;}
      if(emptyFallback===null)emptyFallback=cleaned;
    }catch(e){console.warn('Could not load customer records from',key,e)}
  }
  return emptyFallback||[];
}
function resetCustomerForm(){if(!$('customerForm'))return;$('customerForm').reset();$('customerEditId').value='';$('customerFormTitle').textContent='Add Customer'}
function renderCustomers(){if(!$('customerTable'))return;const q=($('customerTableSearch')?.value||'').toLowerCase();const rows=customers.filter(x=>[x.name,x.phone,x.email,x.address,x.gstin].join(' ').toLowerCase().includes(q));$('customerTable').innerHTML=rows.length?'<div class="tablewrap"><table><thead><tr><th>Customer Name</th><th>Phone</th><th>Email</th><th>GSTIN</th><th>Address</th><th>Actions</th></tr></thead><tbody>'+rows.map(x=>`<tr><td>${esc(x.name)}</td><td>${esc(x.phone||'—')}</td><td>${esc(x.email||'—')}</td><td>${esc(x.gstin||'—')}</td><td style="white-space:normal;min-width:220px">${esc(x.address||'—')}</td><td><div class="actions"><button class="light" onclick="editCustomer('${escAttr(x.id)}')">Edit</button><button class="danger" onclick="deleteCustomer('${escAttr(x.id)}')">Delete</button></div></td></tr>`).join('')+'</tbody></table></div>':'<div class="empty">No customers yet. Add a customer above.</div>';refreshCustomerDropdown()}
function refreshCustomerDropdown(){const el=$('dcCustomer');if(!el)return;const old=el.value;el.innerHTML='<option value="">Select customer from Customer Management</option>'+customers.slice().sort((a,b)=>a.name.localeCompare(b.name)).map(x=>`<option value="${escAttr(x.id)}">${esc(x.name)}</option>`).join('');if(customers.some(x=>x.id===old))el.value=old;fillChallanCustomer()}
function fillChallanCustomer(){const x=customers.find(c=>c.id===$('dcCustomer')?.value);if($('dcAddress'))$('dcAddress').value=x?x.address||'':''}
function editCustomer(id){const x=customers.find(y=>y.id===id);if(!x)return;$('customerEditId').value=x.id;$('customerNameInput').value=x.name||'';$('customerPhoneInput').value=x.phone||'';$('customerEmailInput').value=x.email||'';$('customerGSTInput').value=x.gstin||'';$('customerAddressInput').value=x.address||'';$('customerFormTitle').textContent='Edit Customer';$('customerForm').scrollIntoView({behavior:'smooth'})}
function deleteCustomer(id){const x=customers.find(y=>y.id===id);if(!x)return;if(!confirm('Delete customer '+x.name+'?'))return;customers=customers.filter(y=>y.id!==id);if(writeStore(CUSTOMER_KEY,customers)){renderCustomers();refreshCustomerDropdown()}}
function customerHeaderKey(value){return String(value||'').toLowerCase().replace(/[^a-z0-9]/g,'')}
function importCustomersExcel(event){
  const file=event.target.files?.[0];if(!file)return;
  if(currentRole!=='admin'){alert('Only an admin can import customers.');event.target.value='';return;}
  if(!window.XLSX){alert('Excel reader could not load. Check your internet connection and reload the app.');event.target.value='';return;}
  const reader=new FileReader();
  reader.onload=()=>{try{
    const workbook=XLSX.read(reader.result,{type:'array'});let incoming=[];
    const aliases={name:['customername','name','companyname','partyname','clientname'],phone:['phone','phonenumber','mobile','mobilenumber','contact','contactnumber'],email:['email','emailaddress'],gstin:['gstin','gst','gstnumber','gstno'],address:['address','billingaddress','deliveryaddress','customeraddress','fulladdress']};
    for(const sheetName of workbook.SheetNames){
      if(/employee|laptop|branch|asset|rental/i.test(sheetName))continue;
      const sheet=workbook.Sheets[sheetName];const matrix=XLSX.utils.sheet_to_json(sheet,{header:1,defval:'',raw:false});
      let headerIndex=-1,map={};
      for(let i=0;i<Math.min(matrix.length,12);i++){
        const keys=matrix[i].map(customerHeaderKey);const candidate={};
        for(const [field,names] of Object.entries(aliases)){const idx=keys.findIndex(k=>names.includes(k));if(idx>=0)candidate[field]=idx;}
        if(candidate.name!==undefined&&(candidate.address!==undefined||candidate.phone!==undefined||candidate.email!==undefined||candidate.gstin!==undefined)){headerIndex=i;map=candidate;break;}
      }
      if(headerIndex<0)continue;
      const headerKeys=matrix[headerIndex].map(customerHeaderKey);
      const hasExplicitCustomerHeader=headerKeys.some(k=>['customername','companyname','partyname','clientname'].includes(k));
      const hasCustomerContext=map.address!==undefined&&(map.email!==undefined||map.gstin!==undefined||map.phone!==undefined);
      if(!hasExplicitCustomerHeader&&!hasCustomerContext)continue;
      for(const row of matrix.slice(headerIndex+1)){
        const item={name:String(row[map.name]??'').trim(),phone:map.phone===undefined?'':String(row[map.phone]??'').trim(),email:map.email===undefined?'':String(row[map.email]??'').trim(),gstin:map.gstin===undefined?'':String(row[map.gstin]??'').trim(),address:map.address===undefined?'':String(row[map.address]??'').trim()};
        if(item.name)incoming.push(item);
      }
    }
    if(!incoming.length){alert('No customer rows found. Add a header row such as Customer Name, Phone, Email, GSTIN and Address.');return;}
    const norm=v=>String(v||'').trim().toLowerCase().replace(/\s+/g,' ');
    const duplicate=(a,b)=>{
      if(a.gstin&&b.gstin&&norm(a.gstin)===norm(b.gstin))return true;
      if(a.phone&&b.phone&&norm(a.phone)===norm(b.phone))return true;
      if(a.email&&b.email&&norm(a.email)===norm(b.email))return true;
      return norm(a.name)===norm(b.name)&&norm(a.address)===norm(b.address);
    };
    let added=0,skipped=0;const merged=[...customers];
    for(const row of incoming){if(merged.some(old=>duplicate(old,row))){skipped++;continue;}merged.push({...row,id:makeId('CUS')});added++;}
    if(!added){alert(`Import complete. No new customers added. ${skipped} duplicate row(s) skipped.`);return;}
    if(!confirm(`Excel rows found: ${incoming.length}\nNew customers to add: ${added}\nDuplicates to skip: ${skipped}\n\nImport these customers? Existing records will not be overwritten.`))return;
    if(writeStore(CUSTOMER_KEY,merged)){customers=merged;renderCustomers();refreshCustomerDropdown();alert(`Customer import completed. Added: ${added}. Duplicates skipped: ${skipped}.`);}
  }catch(err){console.error('Customer Excel import failed',err);alert('Could not import this Excel file. Please check the file format and column headings.');}
  finally{event.target.value='';}};
  reader.onerror=()=>{alert('Could not read the selected file.');event.target.value='';};reader.readAsArrayBuffer(file);
}
function exportCustomersExcel(){
  if(currentRole!=='admin'){alert('Only an admin can export customers.');return;}
  if(!window.XLSX){alert('Excel export library could not load. Check your internet connection and reload the app.');return;}
  const rows=[['Customer Name','Phone','Email','GSTIN','Address'],...customers.map(x=>[x.name||'',x.phone||'',x.email||'',x.gstin||'',x.address||''])];
  const wb=XLSX.utils.book_new(),ws=XLSX.utils.aoa_to_sheet(rows);ws['!cols']=[{wch:30},{wch:18},{wch:30},{wch:20},{wch:55}];XLSX.utils.book_append_sheet(wb,ws,'Customers');XLSX.writeFile(wb,`Dos_Electronics_Customers_${todayISO()}.xlsx`);
}

$('customerForm')?.addEventListener('submit',e=>{e.preventDefault();if(currentRole!=='admin')return;const id=$('customerEditId').value,name=$('customerNameInput').value.trim(),address=$('customerAddressInput').value.trim();if(!name||!address){alert('Please enter customer name and address.');return}if(customers.some(x=>x.name.toLowerCase()===name.toLowerCase()&&x.id!==id)){if(!confirm('A customer with this name already exists. Save another record?'))return}const item={id:id||makeId('CUS'),name,phone:$('customerPhoneInput').value.trim(),email:$('customerEmailInput').value.trim(),gstin:$('customerGSTInput').value.trim(),address};customers=id?customers.map(x=>x.id===id?item:x):[item,...customers];if(writeStore(CUSTOMER_KEY,customers)){resetCustomerForm();renderCustomers();refreshCustomerDropdown();alert('Customer saved successfully.')}});
$('dcCustomer')?.addEventListener('change',fillChallanCustomer);
function makeId(prefix){return prefix+'-'+Date.now().toString(36)+'-'+Math.random().toString(36).slice(2,7)}
const INVOICE_DETAIL_FIELDS=['deliveryNote','paymentTerms','referenceDate','otherReferences','buyerOrderNo','buyerOrderDate','dispatchDocNo','deliveryNoteDate','dispatchedThrough','destination','termsDelivery','paymentDate','paymentMode','paymentReference'];
function invoiceDetailValues(){const out={};INVOICE_DETAIL_FIELDS.forEach(k=>{const el=$('invoice'+k[0].toUpperCase()+k.slice(1));out[k]=el?el.value.trim():''});return out;}
function setInvoiceDetailValues(x={}){INVOICE_DETAIL_FIELDS.forEach(k=>{const el=$('invoice'+k[0].toUpperCase()+k.slice(1));if(el)el.value=x[k]||'';});}
function safeMoney(v){return Number(v||0).toLocaleString('en-IN',{style:'currency',currency:'INR',maximumFractionDigits:2})}
function escAttr(v){return esc(v).replace(/'/g,'&#39;')}


function generationOrdinalLabel(n){
  const suffix=(n%100>=11&&n%100<=13)?'th':({1:'st',2:'nd',3:'rd'}[n%10]||'th');
  return `${n}${suffix} Gen`;
}
function extractGenerationLabel(value){
  const text=String(value??'').replace(/\s+/g,' ').trim();
  if(!text)return '';
  let m=text.match(/\b(\d{1,2})\s*(?:st|nd|rd|th)?\s*(?:gen(?:eration)?)\b/i);
  if(!m)m=text.match(/\b(?:gen(?:eration)?)\s*(\d{1,2})\b/i);
  if(m){const n=Number(m[1]);if(n>=1&&n<=20)return generationOrdinalLabel(n);}
  return '';
}
function getLaptopGeneration(record){
  if(!record||typeof record!=='object')return '';
  const explicitKeys=['generation','processorGeneration','processor_generation','processorgeneration','cpuGeneration','cpu_generation','generationName','gen','Generation','Processor Generation','Processor generation','processor_gen','cpuGen'];
  for(const key of explicitKeys){
    const value=record[key],label=extractGenerationLabel(value);
    if(label)return label;
    if(['generation','processorGeneration','processor_generation','cpuGeneration','cpu_generation','gen','Generation','Processor Generation','Processor generation'].includes(key)){
      const raw=String(value??'').trim();
      if(/^\d{1,2}$/.test(raw)&&Number(raw)>=1&&Number(raw)<=20)return generationOrdinalLabel(Number(raw));
    }
  }
  const detailKeys=['processor','processorName','processor_name','cpu','cpuModel','cpu_model','specs','specifications','configuration','description','Processor','Processor Name','CPU','CPU Model','Specifications'];
  for(const key of detailKeys){
    const value=String(record[key]??''),label=extractGenerationLabel(value);
    if(label)return label;
    const cpu=value.match(/\b(?:i[3579]|core\s*i[3579])[-\s]?((?:[2-9]\d{3}|1\d{3,4}))[A-Z]?\d?\b/i);
    if(cpu){const digits=cpu[1],n=digits.startsWith('1')?Number(digits.slice(0,2)):Number(digits.slice(0,1));if(n>=2&&n<=20)return generationOrdinalLabel(n);}
  }
  return '';
}
function generationKey(value){return String(value??'').replace(/\s+/g,' ').trim().toLocaleLowerCase();}
function getGenerationOptions(){
  const unique=new Map();
  laptops.forEach(record=>{const value=getLaptopGeneration(record),key=generationKey(value);if(key&&!unique.has(key))unique.set(key,value);});
  return [...unique.values()].sort((a,b)=>{const an=Number((a.match(/\d+/)||[])[0]||0),bn=Number((b.match(/\d+/)||[])[0]||0);return an-bn||a.localeCompare(b,undefined,{numeric:true,sensitivity:'base'});});
}
function loadData(){
  // Prefer the first populated compatible store. An empty v2 key must not mask
  // records that still exist under the previous version's key.
  const keysToTry=[KEY,'officeLaptopStock_v1','officeLaptopStock'];
  let emptyFallback=null;
  for(const key of keysToTry){
    try{
      const raw=localStorage.getItem(key);if(!raw)continue;
      const data=JSON.parse(raw);
      const records=Array.isArray(data)?data:(Array.isArray(data.laptops)?data.laptops:null);
      if(!records)continue;
      const cleaned=records.filter(x=>x&&String(x.serial||x.serialNumber||'').trim()).map(x=>({...x,id:x.id||uid(),serial:String(x.serial||x.serialNumber||'').trim().toUpperCase(),generation:getLaptopGeneration(x),status:STATUSES.includes(x.status)?x.status:'In Stock',purchasePrice:Number(x.purchasePrice)||0,sellingPrice:x.sellingPrice===''||x.sellingPrice==null?'':Number(x.sellingPrice)||0}));
      if(cleaned.length){
        if(key!==KEY){try{localStorage.setItem(KEY,JSON.stringify(cleaned))}catch(err){console.warn('Could not migrate inventory into current key',err)}}
        return cleaned;
      }
      if(emptyFallback===null)emptyFallback=cleaned;
    }catch(err){console.warn('Could not read saved inventory from',key,err)}
  }
  return emptyFallback||[];
}
function uid(){return 'L'+Date.now().toString(36)+Math.random().toString(36).slice(2,7)}
function todayISO(){const d=new Date();return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`}
function money(n){return new Intl.NumberFormat('en-IN',{style:'currency',currency:'INR',maximumFractionDigits:2}).format(Number(n)||0)}
function esc(v){return String(v??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]))}
function laptopHistoryAction(previous,current){
  if(!previous)return current.replacementReference?'Replacement Received':'Stock In';
  if(previous.status===current.status)return '';
  const map={
    'In Stock':'Returned to Stock',
    'Dispatched':'Dispatched',
    'Issued':'Issued',
    'Sold':'Sold',
    'Repair':'Sent for Repair',
    'Replacement':'Replacement Sent',
    'Dent':'Dent / Damage Recorded'
  };
  if(current.status==='In Stock'&&['Dispatched','Issued','Sold','Repair','Replacement','Dent'].includes(previous.status))return 'Returned to Stock';
  if(current.status==='Replacement')return 'Replacement Sent';
  return map[current.status]||'Other Status Change';
}
function makeLaptopHistoryEntry(previous,current){
  const action=laptopHistoryAction(previous,current);
  if(!action)return null;
  const dcNumber=$('dcNumber')?.value?.trim()||'';
  const replacementRef=String(current.replacementReference||current.notes||'').match(/REP-[A-Z0-9-]+/i)?.[0]||'';
  let reference=replacementRef||dcNumber||current.lastDeliveryChallanId||current.invoice||'';
  let party=String(current.holder||current.supplier||'').trim();
  if(action==='Stock In')party=String(current.supplier||'').trim();
  if(action==='Replacement Sent')party=String(current.holder||current.supplier||'').trim();
  if(action==='Replacement Sent'&&replacementRef)reference=replacementRef;
  if(action==='Dispatched'&&dcNumber)reference=dcNumber;
  const date=String(current.movementDate||current.purchaseDate||todayISO());
  const detail=action==='Stock In'
    ? `Received into stock${current.supplier?' from '+current.supplier:''}`
    : `${previous?.status||'New'} → ${current.status}${current.notes?' · '+current.notes:''}`;
  return {
    id:makeId('HIS'),date,createdAt:new Date().toISOString(),action,
    fromStatus:previous?.status||'',toStatus:current.status||'',
    party,reference,detail,
    source:action==='Stock In'?'Stock In':action==='Replacement Sent'?'Replacement Management':(dcNumber&&current.lastDeliveryChallanId?'Delivery Challan':'Stock Out')
  };
}
function saveData(){
  try{
    const stored=JSON.parse(localStorage.getItem(KEY)||'[]');
    const previousRows=Array.isArray(stored)?stored:(Array.isArray(stored.laptops)?stored.laptops:[]);
    const previousById=new Map(previousRows.map(x=>[String(x.id),x]));
    laptops=laptops.map(current=>{
      const previous=previousById.get(String(current.id));
      const oldHistory=Array.isArray(current.history)?current.history:(Array.isArray(previous?.history)?previous.history:[]);
      const entry=makeLaptopHistoryEntry(previous,current);
      return entry?{...current,history:[...oldHistory,entry]}:{...current,history:oldHistory};
    });
    localStorage.setItem(KEY,JSON.stringify(laptops));
    renderAll();
    if(typeof renderLaptopHistory==='function'&&!$('laptopHistory')?.classList.contains('hidden'))renderLaptopHistory();
    return true;
  }catch(err){
    alert('Could not save inventory in this browser. Storage may be disabled or full. Download a backup and try again.');
    console.error(err);
    return false;
  }
}
function optionList(id,values,placeholder,selected=''){const el=$(id);if(!el)return;el.replaceChildren();const first=document.createElement('option');first.value='';first.textContent=placeholder;el.append(first);values.forEach(v=>{const o=document.createElement('option');o.value=v;o.textContent=v;el.append(o)});if(values.includes(selected))el.value=selected}
function distinct(field){return [...new Set(laptops.map(x=>String(x[field]??'').trim()).filter(Boolean))].sort((a,b)=>a.localeCompare(b))}
function populateDatalist(id,values){const list=$(id);if(!list)return;list.replaceChildren();values.forEach(v=>{const o=document.createElement('option');o.value=v;list.append(o)})}
function refreshDynamicOptions(){populateDatalist('brandOptions',distinct('brand'));populateDatalist('generationOptions',getGenerationOptions());populateDatalist('specsOptions',distinct('specs'));populateDatalist('enquiryOptions',distinct('enquiry'));optionList('status',STATUSES,'Select status',$('status')?.value);optionList('statusFilter',STATUSES,'All statuses',$('statusFilter')?.value);optionList('generationFilter',getGenerationOptions(),'All generations',$('generationFilter')?.value||'');const oldBrand=$('customerBrand')?.value||'',oldSpecs=$('customerSpecs')?.value||'';const available=laptops.filter(x=>x.status==='In Stock');const valuesFor=field=>[...new Set(available.map(x=>String(x[field]??'').trim()).filter(Boolean))].sort((a,b)=>a.localeCompare(b));optionList('customerBrand',valuesFor('brand'),'All brands',oldBrand);optionList('customerSpecs',valuesFor('specs'),'All specifications',oldSpecs)}
function statusPill(s){const c=s==='In Stock'?'in':s==='Repair'?'repair':s==='Dent'?'dent':s==='Replacement'?'replacement':s==='Dispatched'?'dispatched':'out';return `<span class="pill ${c}">${esc(s||'Unknown')}</span>`}
const selectedRegisterLaptopIds=new Set();
function toggleRegisterLaptop(id,checked){const key=String(id);if(checked)selectedRegisterLaptopIds.add(key);else selectedRegisterLaptopIds.delete(key);updateRegisterSelectionCount()}
function updateRegisterSelectionCount(){const el=$('registerSelectionCount');if(el)el.textContent=selectedRegisterLaptopIds.size+' selected';const btn=$('exportSelectedRegisterBtn');if(btn)btn.disabled=selectedRegisterLaptopIds.size===0}
function exportSelectedRegisterCSV(){const selected=laptops.filter(x=>selectedRegisterLaptopIds.has(String(x.id)));if(!selected.length){alert('Please select at least one laptop in Laptop Register.');return}const csv=[HEADERS,...selected.map(x=>FIELDS.map(k=>x[k]??''))].map(r=>r.map(csvCell).join(',')).join('\r\n');download('selected-laptops-register.csv',csv,'text/csv;charset=utf-8')}
function tableHTML(items){if(!items.length)return '<div class="empty">No laptop records found.</div>';return `<div class="tablewrap"><table><thead><tr><th>Select</th><th>Serial Number</th><th>Model</th><th>Brand</th><th>Generation</th><th>Specifications</th><th>Enquiry</th><th>Purchase Date</th><th>Cost</th><th>Status</th><th>Customer / Staff</th><th>Selling Price</th><th>Actions</th></tr></thead><tbody>${items.map(x=>`<tr><td><input type="checkbox" aria-label="Select laptop ${escAttr(x.serial||x.model||'')}" ${selectedRegisterLaptopIds.has(String(x.id))?'checked':''} onchange="toggleRegisterLaptop('${escAttr(x.id)}',this.checked)"></td><td>${esc(x.serial)}</td><td>${esc(x.model)}</td><td>${esc(x.brand)}</td><td>${esc(getLaptopGeneration(x)||'—')}</td><td>${esc(x.specs||'—')}</td><td>${esc(x.enquiry||'—')}</td><td>${esc(x.purchaseDate||'—')}</td><td>${money(x.purchasePrice)}</td><td>${statusPill(x.status)}</td><td>${esc(x.holder||'—')}</td><td>${x.sellingPrice!==''&&x.sellingPrice!=null?money(x.sellingPrice):'—'}</td><td><div class="actions">${currentRole==='admin'?`<button class="light" onclick="openForm('${esc(x.id)}')">Edit</button><button class="danger" onclick="deleteLaptop('${esc(x.id)}')">Delete</button>`:'—'}</div></td></tr>`).join('')}</tbody></table></div>`}
function renderDashboard(){
  const inStock=laptops.filter(x=>x.status==='In Stock').length;
  const dispatched=laptops.filter(x=>x.status==='Dispatched').length;
  if($('total'))$('total').textContent=laptops.length;
  if($('instock'))$('instock').textContent=inStock;
  if($('outstock'))$('outstock').textContent=dispatched;
  const host=$('dashboardDispatchByDate');
  if(host){
    const grouped={};
    laptops.filter(x=>x.status==='Dispatched').forEach(x=>{
      const date=String(x.movementDate||x.dispatchDate||x.challanDate||'').trim()||'Date not recorded';
      (grouped[date]??=[]).push(x);
    });
    const dates=Object.keys(grouped).sort((a,b)=>{if(a==='Date not recorded')return 1;if(b==='Date not recorded')return -1;return b.localeCompare(a)});
    host.innerHTML=dates.length?`<div class="tablewrap"><table><thead><tr><th>Dispatch Date</th><th>Laptop Count</th><th>Serial Numbers</th><th>Brand / Model</th></tr></thead><tbody>${dates.map(date=>`<tr><td>${esc(date)}</td><td><strong>${grouped[date].length}</strong></td><td style="white-space:normal;min-width:160px">${grouped[date].map(x=>esc(x.serial||'—')).join(', ')}</td><td style="white-space:normal;min-width:200px">${grouped[date].map(x=>esc([x.brand,x.model].filter(Boolean).join(' '))).join('<br>')}</td></tr>`).join('')}</tbody></table></div>`:'<div class="empty">No dispatched laptops found.</div>';
  }
  renderDashboardBranchChart();
  if($('dashboardTable')&&!$('dashboardTable').dataset.filter)$('dashboardTable').dataset.filter='none';
}
function renderDashboardBranchTable(){
  const host=$('dashboardBranchTable');
  if(!host)return;
  const filter=$('dashboardBranchFilter')?.value||'';
  const branches=filter?[filter]:EMPLOYEE_LAPTOP_BRANCHES;
  const sections=branches.map(branch=>{
    const rows=employeeLaptops.filter(x=>(x.branch||'Unassigned')===branch)
      .sort((a,b)=>String(a.employee||'').localeCompare(String(b.employee||'')));
    if(!rows.length)return '';
    const table=`<div class="tablewrap"><table><thead><tr><th>Employee</th><th>Brand / Model</th><th>Serial Number</th><th>Shipping Date</th><th>Return Received</th><th>Phone</th><th>Address</th></tr></thead><tbody>${rows.map(x=>`<tr><td>${esc(x.employee||'—')}</td><td>${esc(x.brand||'—')}</td><td>${esc(x.serial||'—')}</td><td>${esc(x.shippingDate||'—')}</td><td>${esc(x.returnDate||'Not returned')}</td><td>${esc(x.phone||'—')}</td><td style="white-space:normal;min-width:220px">${esc(x.address||'—')}</td></tr>`).join('')}</tbody></table></div>`;
    return `<section class="branch-data-group"><div class="branch-data-title"><span>${esc(branch)}</span><span>${rows.length} record(s)</span></div>${table}</section>`;
  }).filter(Boolean);
  const total=filter?employeeLaptops.filter(x=>x.branch===filter).length:employeeLaptops.length;
  host.innerHTML=sections.length?`<div class="muted">${filter?'Selected branch':'All branches shown separately'} · ${total} total record(s)</div>${sections.join('')}`:'<div class="branch-data-empty">No records found for this branch. Import the Excel workbook in Employee Laptop Management first.</div>';
}
function renderDashboardBranchChart(){
  populateEmployeeLaptopBranches();
  const filter=$('dashboardBranchFilter')?.value||'';
  const host=$('branchChart');
  if(!host)return;
  let rows;
  const actualBranches=[...new Set(employeeLaptops.map(x=>String(x.branch||'Unassigned').trim()).filter(Boolean))].sort((a,b)=>a.localeCompare(b));
  rows=actualBranches.map(branch=>({branch,count:employeeLaptops.filter(x=>String(x.branch||'Unassigned').trim()===branch).length})).filter(x=>x.count>0);
  const total=rows.reduce((sum,x)=>sum+x.count,0);
  if(!total){
    host.innerHTML='<div class="chart-empty">No employee laptop records for this branch selection. Import the Excel workbook in Employee Laptop Management.</div>';
    renderDashboardBranchTable();
    return;
  }
  const palette=['#1769e8','#0e9f6e','#d97706','#7846d7','#0891b2','#e11d48','#8b5cf6','#64748b','#ca8a04','#0f766e','#be185d','#4f46e5'];
  let cursor=0;
  const slices=rows.map((x,i)=>{
    const from=cursor;cursor+=x.count/total*100;
    return `${palette[i%palette.length]} ${from}% ${cursor}%`;
  }).join(',');
  host.innerHTML=`<div class="pie-layout"><div class="pie-chart" role="img" aria-label="Employee laptop records by branch or return status" style="background:conic-gradient(${slices})"></div><div class="pie-legend">${rows.map((x,i)=>`<div class="legend-item"><span class="legend-dot" style="background:${palette[i%palette.length]}"></span><span>${esc(x.branch)}</span><span class="legend-value">${x.count} · ${Math.round(x.count/total*100)}%</span></div>`).join('')}<div class="legend-item"><strong>Total</strong><strong class="legend-value">${total}</strong></div></div></div>`;
  renderDashboardBranchTable();
}
function showDashboardTable(filter,scroll=true){
  let items=laptops,title='All Laptop Records';
  if(filter==='In Stock'){items=laptops.filter(x=>x.status==='In Stock');title='Currently In-Stock Laptops'}
  else if(filter==='Dispatched'){items=laptops.filter(x=>x.status==='Dispatched');title='Dispatched Laptops'}
  else if(filter==='Outbound'||filter==='IssuedSold'){items=laptops.filter(x=>['Dispatched','Issued','Sold'].includes(x.status));title='Dispatched / Issued / Sold Laptops'}
  $('dashboardTableTitle').textContent=title;
  $('dashboardTable').dataset.filter=filter;
  $('dashboardLaptopDetails')?.classList.remove('hidden');
  $('dashboardTable').innerHTML=items.length?tableHTML(items):'<div class="empty">No laptop records in this category.</div>';
  if(scroll)$('dashboardTable').scrollIntoView({behavior:'smooth',block:'nearest'});
}
function renderInventory(){
  const q=($('search')?.value||'').trim().toLowerCase(),s=$('statusFilter')?.value||'',g=$('generationFilter')?.value||'',selectedGeneration=generationKey(g),noteEl=$('inventoryNoteFilter'),noteFilter=noteEl?.value||'';
  const baseItems=laptops.filter(x=>(!s||x.status===s)&&(!selectedGeneration||generationKey(getLaptopGeneration(x))===selectedGeneration)&&FIELDS.some(k=>String(k==='generation'?getLaptopGeneration(x):(x[k]??'')).toLowerCase().includes(q)));
  const categoryOf=x=>{const note=String(x.notes||'').toLowerCase();return {microsoft:note.includes('microsoft'),mostrack:note.includes('mostrack')}};
  const microsoftCount=baseItems.filter(x=>categoryOf(x).microsoft).length;
  const mostrackCount=baseItems.filter(x=>categoryOf(x).mostrack).length;
  const othersCount=baseItems.filter(x=>{const c=categoryOf(x);return !c.microsoft&&!c.mostrack}).length;
  if(noteEl){const options=[['','All laptop notes',baseItems.length],['Microsoft','Microsoft',microsoftCount],['Mostrack','Mostrack',mostrackCount],['Others','Others',othersCount]];noteEl.innerHTML=options.map(([value,label,count])=>`<option value="${value}"${noteFilter===value?' selected':''}>${label} (${count})</option>`).join('')}
  const items=baseItems.filter(x=>{const c=categoryOf(x);if(noteFilter==='Microsoft'&&!c.microsoft)return false;if(noteFilter==='Mostrack'&&!c.mostrack)return false;if(noteFilter==='Others'&&(c.microsoft||c.mostrack))return false;return true});
  $('inventoryTable').innerHTML=tableHTML(items);
}
function renderCustomerFinder(){
  const brand=$('customerBrand')?.value||'',specs=$('customerSpecs')?.value||'',bt=$('customerBudget')?.value||'',budget=bt===''?null:Number(bt);
  const items=laptops.filter(x=>{
    if(x.status!=='In Stock')return false;
    if(brand&&String(x.brand||'')!==brand)return false;
    if(specs&&String(x.specs||'')!==specs)return false;
    const price=Number(x.sellingPrice)||0;
    if(budget!==null&&(!Number.isFinite(budget)||budget<0||!price||price>budget))return false;
    return true;
  }).sort((a,b)=>String(a.brand||'').localeCompare(String(b.brand||''))||String(a.model||'').localeCompare(String(b.model||'')));
  $('customerCount').textContent=`${items.length} available in-stock laptop(s) found`;
  $('customerResults').innerHTML=items.length?`<div class="tablewrap"><table class="customer-table"><thead><tr><th>Brand</th><th>Model</th><th>Specifications</th><th>Price</th><th>Availability</th></tr></thead><tbody>${items.map(x=>`<tr><td>${esc(x.brand||'—')}</td><td>${esc(x.model||'—')}</td><td>${esc(x.specs||'Not specified')}</td><td><strong>${Number(x.sellingPrice)>0?money(x.sellingPrice):'Contact for price'}</strong></td><td>${statusPill('In Stock')}</td></tr>`).join('')}</tbody></table></div>`:'<div class="empty">No in-stock laptops match these filters. Try another brand, specification or budget.</div>';
}
function renderReports(){const brands={};laptops.forEach(x=>{const b=x.brand||'Unknown';if(!brands[b])brands[b]={total:0,stock:0,value:0,dent:0};brands[b].total++;if(x.status==='In Stock'){brands[b].stock++;brands[b].value+=Number(x.purchasePrice)||0}if(x.status==='Dent')brands[b].dent++});const rows=Object.entries(brands).sort().map(([b,v])=>`<tr><td>${esc(b)}</td><td>${v.total}</td><td>${v.stock}</td><td>${v.dent}</td><td>${money(v.value)}</td></tr>`);$('brandReport').innerHTML=rows.length?`<div class="tablewrap"><table><thead><tr><th>Brand</th><th>Total Laptops</th><th>In Stock</th><th>Dent</th><th>Stock Value</th></tr></thead><tbody>${rows.join('')}</tbody></table></div>`:'<div class="empty">No records to report yet.</div>';if($('dayReportDate')&&!$('dayReportDate').value)$('dayReportDate').value=todayISO();renderDayWiseReport()}
function getDayWiseRows(date){const rows=[];laptops.forEach(x=>{if(x.purchaseDate===date&&!x.replacementReference)rows.push({date,activity:'Laptop Received',reference:x.serial||'',details:[x.brand,x.model,getLaptopGeneration(x)].filter(Boolean).join(' '),status:'In Stock',amount:Number(x.purchasePrice)||0});if(x.movementDate===date)rows.push({date,activity:'Stock Movement',reference:x.serial||'',details:[x.brand,x.model,x.holder].filter(Boolean).join(' · '),status:x.status||'',amount:Number(x.sellingPrice)||0})});let challans=[];try{const v=JSON.parse(localStorage.getItem('dosElectronicsDeliveryChallans_v1')||'[]');if(Array.isArray(v))challans=v}catch{}challans.filter(x=>x.date===date).forEach(x=>rows.push({date,activity:'Delivery Challan',reference:x.number||'',details:[x.customer,x.serial,x.description].filter(Boolean).join(' · '),status:x.status||'Created',amount:Number(x.amount)||0}));(replacements||[]).forEach(x=>{if(x.dateSent===date)rows.push({date,activity:'Replacement Sent',reference:x.reference||'',details:[x.oldSerial,x.supplier].filter(Boolean).join(' · '),status:x.status||'',amount:0});if(x.dateReceived===date)rows.push({date,activity:'Replacement Received',reference:x.reference||'',details:[x.newSerial,x.newBrand,x.newModel].filter(Boolean).join(' · '),status:x.status||'',amount:0})});return rows.sort((a,b)=>a.activity.localeCompare(b.activity)||a.reference.localeCompare(b.reference))}
function renderDayWiseReport(){
  const date=$('dayReportDate')?.value||todayISO(),rows=getDayWiseRows(date);
  const received=rows.filter(x=>x.activity==='Laptop Received'),movements=rows.filter(x=>x.activity==='Stock Movement'),challans=rows.filter(x=>x.activity==='Delivery Challan'),sent=rows.filter(x=>x.activity==='Replacement Sent'),replacementReceived=rows.filter(x=>x.activity==='Replacement Received');
  const total=laptops.length,inStock=laptops.filter(x=>x.status==='In Stock').length;
  const host=$('dayReportSummary');
  if(host)host.innerHTML=[['Total Laptops (Current)',total],['Available In Stock',inStock],['Laptops Received',received.length],['Delivery Challans',challans.length],['Replacement Sent',sent.length],['Replacement Received',replacementReceived.length],['Other Stock Movements',movements.length]].map(([label,value])=>`<div class="stat"><div class="label">${label}</div><div class="num">${value}</div></div>`).join('');
  const table=$('dayReportTable');if(!table)return;
  table.innerHTML=rows.length?`<div class="tablewrap"><table><thead><tr><th>Date</th><th>Activity</th><th>Reference</th><th>Details</th><th>Status</th><th>Amount / Cost</th></tr></thead><tbody>${rows.map(x=>`<tr><td>${esc(x.date)}</td><td>${esc(x.activity)}</td><td>${esc(x.reference||'—')}</td><td style="white-space:normal;min-width:180px">${esc(x.details||'—')}</td><td>${esc(x.status||'—')}</td><td>${money(x.amount)}</td></tr>`).join('')}</tbody></table></div>`:'<div class="empty">No activity found for '+esc(date)+'. Choose another date.</div>';
}
function exportDayWiseReport(){const date=$('dayReportDate')?.value||todayISO(),rows=getDayWiseRows(date),headers=['Date','Activity','Reference','Details','Status','Amount / Cost'],csv=[headers,...rows.map(x=>[x.date,x.activity,x.reference,x.details,x.status,x.amount])].map(r=>r.map(csvCell).join(',')).join('\r\n');download('dos-electronics-day-wise-report-'+date+'.csv',csv,'text/csv;charset=utf-8')}
function printDayWiseReport(){const date=$('dayReportDate')?.value||todayISO(),rows=getDayWiseRows(date),w=window.open('','_blank','width=1000,height=750');if(!w){alert('Please allow pop-ups to print the report.');return}w.document.write('<!doctype html><html><head><title>Day-Wise Report '+esc(date)+'</title><style>body{font:13px Arial;padding:25px;color:#172a43}h1{font-size:22px}table{border-collapse:collapse;width:100%}th,td{border:1px solid #dfe7f1;padding:9px;text-align:left}th{background:#f3f6fa}</style></head><body><h1>Dos Electronics — Day-Wise Report</h1><p>Date: '+esc(date)+'</p><table><thead><tr><th>Activity</th><th>Reference</th><th>Details</th><th>Status</th><th>Amount / Cost</th></tr></thead><tbody>'+rows.map(x=>'<tr><td>'+esc(x.activity)+'</td><td>'+esc(x.reference)+'</td><td>'+esc(x.details)+'</td><td>'+esc(x.status)+'</td><td>'+money(x.amount)+'</td></tr>').join('')+'</tbody></table><script>window.onload=()=>window.print()<\/script></body></html>');w.document.close()}
function renderStockInForm(){$('stockInForm').innerHTML=`<form id="quickIn" class="formgrid"><div class="field"><label>Serial Number *</label><input name="serial" required></div><div class="field"><label>Brand *</label><input name="brand" list="brandOptions" required></div><div class="field"><label>Processor Generation</label><input name="generation" list="generationOptions"></div><div class="field"><label>Model *</label><input name="model" required></div><div class="field"><label>Specifications</label><input name="specs" list="specsOptions"></div><div class="field"><label>Purchase Cost (₹) *</label><input name="purchasePrice" type="number" min="0" step=".01" required></div><div class="field"><label>Received Date *</label><input name="purchaseDate" type="date" value="${todayISO()}" required></div><div class="field"><label>Supplier</label><input name="supplier"></div><div class="field"><label>Invoice No.</label><input name="invoice"></div><div class="formactions"><button type="submit" class="primary">＋ Record Stock In</button></div></form>`;$('quickIn').addEventListener('submit',e=>{e.preventDefault();const v=Object.fromEntries(new FormData(e.target).entries());v.serial=v.serial.trim().toUpperCase();if(laptops.some(x=>String(x.serial).toUpperCase()===v.serial)){alert('Serial number already exists.');return}laptops.unshift({id:uid(),...v,purchasePrice:Number(v.purchasePrice),status:'In Stock',holder:'',sellingPrice:'',movementDate:'',warranty:'',notes:'',enquiry:'',createdAt:new Date().toISOString()});saveData();renderStockInForm();alert('Stock-in entry saved.')})}
function renderStockOutForm(){const eligible=laptops.filter(x=>true);$('stockOutForm').innerHTML=eligible.length?`<form id="quickOut" class="formgrid"><div class="field"><label>Laptop Serial Number *</label><select name="serial" required><option value="">Select laptop</option>${eligible.map(x=>`<option value="${esc(x.serial)}">${esc(x.serial)} — ${esc(x.brand)} ${esc(x.model)} (${esc(x.status)})</option>`).join('')}</select></div><div class="field"><label>Movement Type / Status *</label><select name="status" required>${STATUSES.map(s=>`<option>${esc(s)}</option>`).join('')}</select></div><div class="field"><label>Customer / Staff / Repair Vendor</label><input name="holder"></div><div class="field"><label>Issue / Status Date *</label><input name="movementDate" type="date" value="${todayISO()}" required></div><div class="field"><label>Selling Price (₹)</label><input name="sellingPrice" type="number" min="0" step=".01"></div><div class="field"><label>Notes / Damage Details</label><input name="notes" placeholder="e.g. dent on lid or corner"></div><div class="formactions"><button class="primary">Save Status Update</button></div></form>`:'<div class="empty">No laptop records available for a status update.</div>';const form=$('quickOut');if(!form)return;form.addEventListener('submit',e=>{e.preventDefault();const v=Object.fromEntries(new FormData(form).entries()),x=laptops.find(y=>y.serial===v.serial);if(!x)return;x.status=v.status;x.holder=v.status==='In Stock'?'':v.holder.trim();x.movementDate=v.status==='In Stock'?'':v.movementDate;x.sellingPrice=v.status==='In Stock'||v.sellingPrice===''?'':Number(v.sellingPrice);if(v.notes.trim())x.notes=v.notes.trim();saveData();renderStockOutForm();renderOutTable();alert('Laptop status updated.')})}
function renderOutTable(){$('outTable').innerHTML=tableHTML(laptops.filter(x=>['Dispatched','Issued','Sold','Repair','Replacement','Dent'].includes(x.status)))}
function refreshChallanLaptopOptions(){const el=$('dcLaptop');if(!el)return;const old=el.value;el.innerHTML='<option value="">Select laptop (In Stock only can be dispatched)</option>'+laptops.map(x=>`<option value="${escAttr(x.id)}" ${x.status==='In Stock'?'':'disabled'}>${esc(x.brand)} ${esc(x.model)} — ${esc(x.serial)} (${esc(x.status)}${x.status==='In Stock'?' · Available':' · Not available'})</option>`).join('');if(laptops.some(x=>x.id===old))el.value=old}
function fillChallanLaptop(){const x=laptops.find(item=>item.id===$('dcLaptop').value);if(!x){$('dcDescription').value='';$('dcSerial').value='';$('dcStatus').value='';$('dcRate').value='0';return}$('dcSerial').value=x.serial||'';$('dcStatus').value=x.status||'Unknown';$('dcDescription').value=[x.brand,x.model,getLaptopGeneration(x),x.specs].filter(Boolean).join(' ');$('dcRate').value=Number(x.sellingPrice)>0?x.sellingPrice:'0'}
function resetDeliveryChallan(){ $('dcNumber').value='DC-02333';$('dcDate').value=todayISO();$('dcCustomer').value='';$('dcAddress').value='';$('dcLaptop').value='';$('dcDescription').value='';$('dcSerial').value='';$('dcStatus').value='';$('dcShipment').value='';$('dcQty').value='1';$('dcRate').value='0'; }
function printDeliveryChallan(){const number=$('dcNumber').value.trim(),customerRecord=customers.find(x=>x.id===$('dcCustomer').value),customer=customerRecord?.name||'',customerAddress=customerRecord?.address||$('dcAddress').value.trim(),date=$('dcDate').value;if(!number||!customer||!date){alert('Please enter DC number and challan date, and select a customer from Customer Management.');return}if(!customerAddress){alert('The selected customer has no saved address. Please update the address in Customer Management.');return}const qty=Math.max(1,Number($('dcQty').value)||1),rate=Math.max(0,Number($('dcRate').value)||0),amount=qty*rate,fmt=n=>new Intl.NumberFormat('en-IN',{minimumFractionDigits:2,maximumFractionDigits:2}).format(n),dateText=new Date(date+'T00:00:00').toLocaleDateString('en-GB'),words=amount===0?'Indian Rupee Zero Only':'Indian Rupees '+numberToWords(Math.round(amount))+' Only',description=$('dcDescription').value.trim()||'Laptop / Computer',serial=$('dcSerial').value.trim(),status=$('dcStatus').value.trim(),shipment=$('dcShipment').value.trim(),terms=$('dcTerms').value.trim().split('\n').map(esc).join('<br>');const w=window.open('','_blank','width=1000,height=800');if(!w){alert('Please allow pop-ups to print the challan.');return}w.document.write(`<!doctype html><html><head><meta charset="utf-8"><title>Delivery Challan ${esc(number)}</title><style>*{box-sizing:border-box}body{margin:0;background:#f5f5f5;color:#111;font:12px Georgia,'Times New Roman',serif}.page{width:794px;min-height:1123px;margin:16px auto;background:white;padding:70px 62px 50px;position:relative;box-shadow:0 0 5px #ccc}.ribbon{position:absolute;top:18px;left:-2px;background:#95a6a7;color:#fff;padding:10px 35px;transform:rotate(-45deg) translate(-18px,-20px);font:12px Arial}.head{display:flex;justify-content:space-between;min-height:150px}.dc-brand{display:flex;align-items:center;gap:12px;margin-bottom:12px}.dc-mark{width:56px;height:56px;display:block;object-fit:contain;background:#fff;border:0;border-radius:0;flex-shrink:0}.dc-brand-name{font:bold 21px Arial,sans-serif;color:#172a43;letter-spacing:.2px}.dc-brand-sub{font:10px Arial,sans-serif;color:#1769e8;letter-spacing:2px;margin-top:4px}.company{line-height:1.65}.title{text-align:right;font-size:16px}.dcno{text-align:right;font-weight:bold;margin-top:8px}.deliver{display:flex;justify-content:space-between;margin:10px 0 24px;align-items:end}.blue{color:#1769e8;font-weight:bold;margin-top:8px}.date{display:flex;gap:55px;white-space:nowrap}table{width:100%;border-collapse:collapse;font-size:11px}th{background:#3e403e;color:#fff;text-align:left;padding:10px 9px}td{padding:13px 9px;border-bottom:1px solid #aaa;vertical-align:top}.num,.qty,.rate,.amount{text-align:right;white-space:nowrap}.totals{width:50%;margin:0 0 0 auto}.totals td{border:0;padding:10px}.total{background:#f2f2f2;font-weight:bold}.words{text-align:right;margin:15px 0}.signature-note{text-align:center;margin-top:82px;line-height:1.7}.terms{margin-top:34px;line-height:1.7;max-width:440px;white-space:normal}.terms-title{font-size:14px;margin-bottom:8px}.auth{margin-top:35px}.line{display:inline-block;border-bottom:1px solid #111;width:200px;vertical-align:middle}.printbtn{margin:18px auto;display:block;padding:10px 18px}@media print{body{background:white}.page{margin:0;width:100%;min-height:100vh;box-shadow:none;padding:70px 62px 40px}.printbtn{display:none}@page{size:A4;margin:0}}</style></head><body><div class="page"><div class="ribbon">Draft</div><div class="head"><div class="company"><div class="dc-brand"><img class="dc-mark" src="data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACkAAAAcCAIAAABztQG/AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAEXSURBVEhL7ZTZFcQgCEVTlwVZj9XYjMVkUBEw6GiWk/kY358RuazZ9t9psd/XYvcUvLPGbFLGWBfw+oYG7OBtZFmfUMGJGKxPFjf0nQ0wkKQUfPXxoobsBHqiwlqjfnOez/PHs4Y9zwHkvtfSwzg5i8O8vas91/WHuPDOOB8ChznTpz47ADP6sOA0HSkAGjP6xiCETyXeZlOXpQfOCeEN9Cm12AVyXCOClwsO8dLCaXYhqGRaaXK/s05VQLGn0XxuTv+EjmxV16I6JjITdjic+mlPXXaVd9md8idtoKkM83VXNZc+8nJhS2Vp2QjgsNbi0YkG6FmLnqsBin8p7fBglMwgDLydUov9lhYb2/aE0ONI/1nzff8A+xmBwRrjm5MAAAAASUVORK5CYII=" alt="Dos Electronics logo"><div><div class="dc-brand-name">Dos Electronics</div><div class="dc-brand-sub">YOUR TECH PARTNER</div></div></div>#874/1, 19TH MAIN, BANASHANKARI II STAGE<br>BANGALORE, Karnataka 560070<br>GSTIN 29ABPPC7860A1ZM</div><div><div class="title">DELIVERY CHALLAN</div><div class="dcno">DC no : ${esc(number)}</div></div></div><div class="deliver"><div style="max-width:60%">Deliver To<div class="blue">${esc(customer)}</div><div style="margin-top:7px;white-space:pre-line;line-height:1.5">${esc(customerAddress)}</div></div><div class="date"><span>Challan Date :</span><span>${esc(dateText)}</span></div></div><table><thead><tr><th style="width:7%">#</th><th>Item &amp; Description</th><th class="qty">Qty</th><th class="rate">Rate</th><th class="amount">Amount</th></tr></thead><tbody><tr><td>1</td><td>${esc(description)}${serial?'<br><br>S/N: '+esc(serial):''}${status?'<br>Status: '+esc(status):''}</td><td class="qty">${qty.toFixed(2)}</td><td class="rate">${fmt(rate)}</td><td class="amount">${fmt(amount)}</td></tr></tbody></table><table class="totals"><tr><td>Sub Total</td><td class="amount">${fmt(amount)}</td></tr><tr class="total"><td style="text-align:right">Total</td><td class="amount">₹${fmt(amount)}</td></tr></table><div class="words">Total In Words: &nbsp; <b><i>${esc(words)}</i></b></div><div style="margin-top:12px;font:12px Arial,sans-serif"><b>Laptop Status:</b> ${status?esc(status):'—'} &nbsp; | &nbsp; <b>Shipment Details:</b> ${shipment?esc(shipment):'—'}</div><div class="signature-note">Customer Signature<br>Please sign on the Delivery challan and send image of that on whatsapp</div><div class="terms"><div class="terms-title">Terms &amp; Conditions</div>${terms}</div><div class="auth">Authorized Signature <span class="line"></span></div></div><button class="printbtn" onclick="window.print()">Print / Save as PDF</button></body></html>`);w.document.close()}
function numberToWords(num){if(!num)return 'Zero';const a=['','One','Two','Three','Four','Five','Six','Seven','Eight','Nine','Ten','Eleven','Twelve','Thirteen','Fourteen','Fifteen','Sixteen','Seventeen','Eighteen','Nineteen'],b=['','','Twenty','Thirty','Forty','Fifty','Sixty','Seventy','Eighty','Ninety'];function under(n){if(n<20)return a[n];if(n<100)return b[Math.floor(n/10)]+(n%10?' '+a[n%10]:'');if(n<1000)return a[Math.floor(n/100)]+' Hundred'+(n%100?' '+under(n%100):'');return ''}let out=[];for(const [v,label] of [[10000000,'Crore'],[100000,'Lakh'],[1000,'Thousand'],[100,'Hundred']])if(num>=v){let q=Math.floor(num/v);out.push(under(q)+' '+label);num%=v}if(num)out.push(under(num));return out.join(' ')}
function renderAll(){refreshDynamicOptions();renderDashboard();renderInventory();if($('customerTable'))renderCustomers();if(currentRole==='employee'||!$('customerFinder').classList.contains('hidden'))renderCustomerFinder();if(!$('stockin').classList.contains('hidden'))renderStockInForm();if(!$('stockout').classList.contains('hidden')){renderStockOutForm();renderOutTable()}if(!$('reports').classList.contains('hidden'))renderReports();if(!$('employees').classList.contains('hidden'))renderEmployees();if($('employeeLaptops')&&!$('employeeLaptops').classList.contains('hidden'))renderEmployeeLaptops();if(!$('couriers').classList.contains('hidden'))renderCouriers();if(!$('payroll').classList.contains('hidden')){renderPayrollEmployees();renderPayroll()}}
// WhatsApp / Facebook manual laptop advertising
let selectedAdLaptopIds = new Set();
const AD_PHOTO_KEY='dosElectronicsAdPhotos_v1';
let adLaptopPhotos=(()=>{try{return JSON.parse(localStorage.getItem(AD_PHOTO_KEY)||'{}')||{}}catch(e){return {}}})();
function saveAdLaptopPhotos(){try{localStorage.setItem(AD_PHOTO_KEY,JSON.stringify(adLaptopPhotos));}catch(e){alert('Photo storage is full. Please use a smaller photo (under 1 MB) or remove older advertisement photos.');}}
function uploadAdLaptopPhoto(id,input){const file=input.files&&input.files[0];if(!file)return;if(!file.type.startsWith('image/')){alert('Please choose an image file.');input.value='';return;}if(file.size>12*1024*1024){alert('Please choose a photo smaller than 12 MB.');input.value='';return;}const reader=new FileReader();reader.onload=()=>{const img=new Image();img.onload=()=>{const max=950,scale=Math.min(1,max/Math.max(img.width,img.height)),canvas=document.createElement('canvas');canvas.width=Math.max(1,Math.round(img.width*scale));canvas.height=Math.max(1,Math.round(img.height*scale));canvas.getContext('2d').drawImage(img,0,0,canvas.width,canvas.height);adLaptopPhotos[String(id)]=canvas.toDataURL('image/jpeg',0.68);saveAdLaptopPhotos();renderAdLaptopList();previewAdMessage();};img.onerror=()=>alert('Could not read this image. Please choose another photo.');img.src=reader.result;};reader.readAsDataURL(file);input.value='';}
function removeAdLaptopPhoto(id){delete adLaptopPhotos[String(id)];saveAdLaptopPhotos();renderAdLaptopList();previewAdMessage();}
function downloadAdLaptopPhoto(id){const data=adLaptopPhotos[String(id)];if(!data){alert('No photo uploaded for this laptop.');return;}const a=document.createElement('a');a.href=data;a.download='Dos-Electronics-'+String(id).replace(/[^a-z0-9_-]/gi,'_')+'-laptop.jpg';document.body.appendChild(a);a.click();a.remove();}
function getAdAvailableLaptops(){return laptops.filter(x=>x.status==='In Stock');}
function renderAdLaptopList(){
  const host=$('adLaptopList');if(!host)return;
  const available=getAdAvailableLaptops();
  const brand=$('adBrandFilter')?.value||'',q=($('adLaptopSearch')?.value||'').trim().toLowerCase();
  const brands=[...new Set(available.map(x=>String(x.brand||'').trim()).filter(Boolean))].sort((a,b)=>a.localeCompare(b));
  const brandEl=$('adBrandFilter');if(brandEl){const old=brandEl.value;brandEl.innerHTML='<option value="">All brands</option>'+brands.map(b=>`<option value="${escAttr(b)}">${esc(b)}</option>`).join('');if(brands.includes(old))brandEl.value=old;}
  const selectedBrand=$('adBrandFilter')?.value||brand;
  const rows=available.filter(x=>(!selectedBrand||String(x.brand||'')===selectedBrand)&&(!q||[x.serial,x.brand,x.generation,x.model,x.specs].join(' ').toLowerCase().includes(q)));
  host.innerHTML=rows.length?`<div class="tablewrap"><table><thead><tr><th>Select</th><th>Brand</th><th>Model</th><th>Generation</th><th>Specifications</th><th>Price</th><th>Serial</th><th>Laptop Photo</th></tr></thead><tbody>${rows.map(x=>`<tr><td><input type="checkbox" aria-label="Select ${escAttr(x.serial||x.model||'laptop')}" ${selectedAdLaptopIds.has(String(x.id))?'checked':''} onchange="toggleAdLaptop('${escAttr(x.id)}',this.checked)"></td><td>${esc(x.brand||'—')}</td><td>${esc(x.model||'—')}</td><td>${esc(getLaptopGeneration(x)||'—')}</td><td style="white-space:normal;min-width:180px">${esc(x.specs||'—')}</td><td>${Number(x.sellingPrice)>0?money(x.sellingPrice):'Contact for price'}</td><td>${esc(x.serial||'—')}</td><td style="min-width:150px">${adLaptopPhotos[String(x.id)]?`<img src="${adLaptopPhotos[String(x.id)]}" alt="Laptop photo" style="width:72px;height:56px;object-fit:cover;border-radius:6px;display:block;margin-bottom:5px"><button class="light" type="button" onclick="downloadAdLaptopPhoto('${escAttr(x.id)}')">Download</button> <button class="light" type="button" onclick="removeAdLaptopPhoto('${escAttr(x.id)}')">Remove</button>`:'<span class="muted">No photo</span>'}<br><label class="light" style="display:inline-block;padding:6px 8px;border-radius:6px;cursor:pointer;margin-top:5px">${adLaptopPhotos[String(x.id)]?'Change photo':'＋ Add photo'}<input type="file" accept="image/*" style="display:none" onchange="uploadAdLaptopPhoto('${escAttr(x.id)}',this)"></label></td></tr>`).join('')}</tbody></table></div>`:'<div class="empty">No available laptops match this search.</div>';
  updateAdSelectionCount();
}
function toggleAdLaptop(id,checked){if(checked)selectedAdLaptopIds.add(String(id));else selectedAdLaptopIds.delete(String(id));updateAdSelectionCount();previewAdMessage();}
function selectVisibleAdLaptops(checked){const available=getAdAvailableLaptops(),brand=$('adBrandFilter')?.value||'',q=($('adLaptopSearch')?.value||'').trim().toLowerCase();available.filter(x=>(!brand||String(x.brand||'')===brand)&&(!q||[x.serial,x.brand,x.generation,x.model,x.specs].join(' ').toLowerCase().includes(q))).forEach(x=>{if(checked)selectedAdLaptopIds.add(String(x.id));else selectedAdLaptopIds.delete(String(x.id));});renderAdLaptopList();previewAdMessage();}
function getSelectedAdLaptops(){const available=getAdAvailableLaptops();return [...selectedAdLaptopIds].map(id=>available.find(x=>String(x.id)===id)).filter(Boolean);}
function updateAdSelectionCount(){const el=$('adSelectionCount');if(el)el.textContent=`${getSelectedAdLaptops().length} laptop(s) selected for this advertisement`;}
function buildAdMessage(){
  const heading=$('adHeading')?.value.trim()||'Laptop Deals at Dos Electronics',greeting=$('adGreeting')?.value.trim()||'Greetings from Dos Electronics! We hope you are doing well.',intro=$('adMessage')?.value.trim(),phone=$('adPhone')?.value.trim(),website=$('adWebsite')?.value.trim(),includePrice=$('adIncludePrice')?.checked!==false,items=getSelectedAdLaptops();
  const lines=[greeting,'',`💻 ${heading}`,'','Available laptops from Dos Electronics:'];
  if(!items.length)lines.push('Please select one or more in-stock laptops from the list.');
  items.forEach((x,i)=>{lines.push('',`${i+1}. ${[x.brand,x.model].filter(Boolean).join(' ')||'Laptop'}`);if(getLaptopGeneration(x))lines.push(`   Processor: ${getLaptopGeneration(x)}`);if(x.specs)lines.push(`   Specifications: ${x.specs}`);if(includePrice)lines.push(`   Price: ${Number(x.sellingPrice)>0?money(x.sellingPrice):'Contact for price'}`);});
  if(intro)lines.push('',intro);
  lines.push('','Contact Dos Electronics for availability and details.');if(phone)lines.push(`WhatsApp / Call: ${phone}`);if(website)lines.push(`Website: ${website}`);lines.push('','Dos Electronics | New & Refurbished Laptops | Repair & Service');
  return lines.join('\n');
}
function renderAdPhotoPreview(){const host=$('adPhotoPreview');if(!host)return;const items=getSelectedAdLaptops().filter(x=>adLaptopPhotos[String(x.id)]);host.innerHTML=items.length?'<div class="muted" style="margin:10px 0 6px">Selected laptop photos (download or attach these manually when posting):</div><div style="display:flex;gap:10px;flex-wrap:wrap">'+items.map(x=>`<div style="width:112px"><img src="${adLaptopPhotos[String(x.id)]}" alt="${escAttr(x.brand||'Laptop')} photo" style="width:112px;height:82px;object-fit:cover;border-radius:7px;border:1px solid #d5deea"><div style="font-size:11px;margin-top:4px">${esc(x.brand||'')} ${esc(x.model||'')}</div><button class="light" type="button" onclick="downloadAdLaptopPhoto('${escAttr(x.id)}')">Download photo</button></div>`).join('')+'</div>':'<p class="note">No photos uploaded for the selected laptops yet. Add photos in the Laptop Photo column above.</p>'; }
function previewAdMessage(){const el=$('adPreview');if(el)el.value=buildAdMessage();renderAdPhotoPreview();}
async function copyAdText(){const text=buildAdMessage();try{await navigator.clipboard.writeText(text);alert('Advertisement text copied.');}catch(e){const el=$('adPreview');if(el){el.value=text;el.focus();el.select();alert('Select and copy the advertisement text.');}}}
async function shareAdWhatsApp(){
  const items=getSelectedAdLaptops();
  if(!items.length){alert('Please select at least one in-stock laptop.');return;}
  const photoItems=items.filter(x=>adLaptopPhotos[String(x.id)]);
  const missing=items.length-photoItems.length;
  const message=buildAdMessage();
  // Use the browser's native share sheet so the user can choose WhatsApp and send the actual image files.
  try{
    const files=photoItems.map((x,i)=>{const data=adLaptopPhotos[String(x.id)],parts=data.split(','),mime=(parts[0].match(/data:([^;]+)/)||[])[1]||'image/jpeg',binary=atob(parts[1]),bytes=new Uint8Array(binary.length);for(let j=0;j<binary.length;j++)bytes[j]=binary.charCodeAt(j);const name='Dos-Electronics-'+String(x.serial||x.id).replace(/[^a-z0-9_-]/gi,'_')+'.jpg';return new File([bytes],name,{type:mime});});
    if(files.length&&navigator.share&&navigator.canShare&&navigator.canShare({files})){
      await navigator.share({title:'Dos Electronics Laptop Advertisement',text:message,files});
      return;
    }
  }catch(err){if(err&&err.name==='AbortError')return;console.warn('Native photo sharing unavailable:',err);}
  // Fallback for browsers that cannot attach files through the share sheet.
  photoItems.forEach(x=>downloadAdLaptopPhoto(x.id));
  const url='https://wa.me/?text='+encodeURIComponent(message);
  window.open(url,'_blank','noopener,noreferrer');
  if(!photoItems.length)alert('No photos are uploaded for the selected laptops. Add laptop photos first. WhatsApp opened with the advertisement text.');
  else alert((missing?missing+' selected laptop(s) have no uploaded photo. ':'')+'Your uploaded photos have been downloaded. Attach them in the WhatsApp chat before sending. This browser cannot attach photos automatically.');
}
async function shareAdFacebook(){
  const items=getSelectedAdLaptops();
  if(!items.length){alert('Please select at least one in-stock laptop.');return;}
  const photoItems=items.filter(x=>adLaptopPhotos[String(x.id)]);
  const missing=items.length-photoItems.length;
  const message=buildAdMessage();
  // On supported phones/tablets, open the native share sheet with the real image files.
  try{
    const files=photoItems.map(x=>{
      const data=adLaptopPhotos[String(x.id)],parts=data.split(',');
      const mime=(parts[0].match(/data:([^;]+)/)||[])[1]||'image/jpeg';
      const binary=atob(parts[1]),bytes=new Uint8Array(binary.length);
      for(let i=0;i<binary.length;i++)bytes[i]=binary.charCodeAt(i);
      const name='Dos-Electronics-'+String(x.serial||x.id).replace(/[^a-z0-9_-]/gi,'_')+'.jpg';
      return new File([bytes],name,{type:mime});
    });
    if(files.length&&navigator.share&&navigator.canShare&&navigator.canShare({files})){
      await navigator.share({title:'Dos Electronics Laptop Advertisement',text:message,files});
      return;
    }
  }catch(err){
    if(err&&err.name==='AbortError')return;
    console.warn('Native Facebook photo sharing unavailable:',err);
  }
  // Desktop fallback: download every selected photo, copy the caption and open Facebook.
  photoItems.forEach(x=>downloadAdLaptopPhoto(x.id));
  try{await navigator.clipboard.writeText(message);}
  catch(e){const box=$('adPreview');if(box){box.value=message;box.focus();box.select();}}
  const fbWindow=window.open('https://www.facebook.com/','_blank','noopener,noreferrer');
  if(!fbWindow){
    alert('Facebook was blocked by your browser. Allow pop-ups, then click Share on Facebook again. Your selected photos have been downloaded and the caption copied.');
    return;
  }
  alert((missing?missing+' selected laptop(s) have no photo. ':'')+
    (photoItems.length?'Your selected laptop photos have been downloaded. ':'No laptop photos are uploaded. ')+
    'The advertisement text has been copied. In Facebook, create a Page post, paste the text, attach the downloaded photos, review and publish.');
}

// Secure server-side WhatsApp Cloud API + Meta Page/Ads integration
const AD_API_SETTINGS_KEY='dosElectronicsAdsApiSettings_v1';
function getAdApiSettings(){try{return JSON.parse(sessionStorage.getItem(AD_API_SETTINGS_KEY)||'{}')||{}}catch(e){return {}}}
function saveAdApiSettings(){const url=($('adApiUrl')?.value||'').trim().replace(/\/$/,'');const token=($('adApiToken')?.value||'').trim();if(!/^https:\/\//i.test(url)){alert('Enter the HTTPS URL of your deployed advertising API server.');return;}if(!token){alert('Enter the advertising API secret configured on the server.');return;}sessionStorage.setItem(AD_API_SETTINGS_KEY,JSON.stringify({url,token}));alert('Advertising API settings saved for this browser session only. Meta access tokens must stay on your secure server.');}
function loadAdApiSettings(){const s=getAdApiSettings();if($('adApiUrl'))$('adApiUrl').value=s.url||'';if($('adApiToken'))$('adApiToken').value=s.token||'';}
async function adApiRequest(path,payload){const s=getAdApiSettings();if(!s.url||!s.token)throw new Error('Save your HTTPS advertising API URL and secret first.');const r=await fetch(s.url+path,{method:payload?'POST':'GET',headers:{'x-ads-token':s.token,...(payload?{'content-type':'application/json'}:{})},...(payload?{body:JSON.stringify(payload)}:{})});const j=await r.json().catch(()=>({}));if(!r.ok||!j.ok)throw new Error(j.error||('Advertising API error '+r.status));return j;}
async function testAdApiConnection(){const status=$('adApiStatus');if(status)status.textContent='Checking…';try{const j=await adApiRequest('/api/ads/health');if(status)status.textContent=`Connected · WhatsApp ${j.whatsapp?'ready':'not configured'} · Facebook Page ${j.facebookOrganic?'ready':'not configured'} · Paid ${j.facebookPaid?'configured':'not configured'}`;}catch(e){if(status)status.textContent='Connection failed';alert(e.message);}}
function getAdPrimaryImage(){const x=getSelectedAdLaptops().find(l=>adLaptopPhotos[String(l.id)]);return x?adLaptopPhotos[String(x.id)]:null;}
async function sendAdWhatsAppApi(){const items=getSelectedAdLaptops();if(!items.length){alert('Select at least one In Stock laptop.');return;}const numbers=($('adWhatsAppRecipients')?.value||'').split(',').map(x=>x.trim()).filter(Boolean);if(!numbers.length){alert('Enter at least one WhatsApp number with country code.');return;}if(!$('adConsentConfirm')?.checked){alert('Confirm that every recipient has opted in to promotional WhatsApp messages.');return;}if(!confirm(`Send the approved Dos Electronics marketing template to ${numbers.length} recipient(s)?`))return;const image=getAdPrimaryImage();let sent=0;try{for(const to of numbers){await adApiRequest('/api/ads/whatsapp',{to,message:buildAdMessage(),parameters:[buildAdMessage()],image});sent++;}alert(`WhatsApp API accepted ${sent} message(s). Check delivery status in WhatsApp Manager.`);}catch(e){alert('WhatsApp send stopped: '+e.message+(sent?`\nAccepted before error: ${sent}`:''));}}
async function publishAdFacebookApi(){const items=getSelectedAdLaptops();if(!items.length){alert('Select at least one In Stock laptop.');return;}if(!confirm('Publish this selected-laptop advertisement to your connected Dos Electronics Facebook Page now?'))return;try{const j=await adApiRequest('/api/ads/facebook/publish',{message:buildAdMessage(),image:getAdPrimaryImage()});alert('Facebook Page post created. Post ID: '+(j.postId||'accepted'));}catch(e){alert('Facebook publishing failed: '+e.message);}}
async function createPaidAdDraft(){const items=getSelectedAdLaptops();if(!items.length){alert('Select at least one In Stock laptop.');return;}const link=($('adWebsite')?.value||'').trim();if(!/^https:\/\//i.test(link)){alert('Enter a public HTTPS product or website URL. Meta Ads needs a public destination link.');return;}if(!getAdPrimaryImage()){alert('Upload a photo for at least one selected laptop before creating the paid ad.');return;}if(!confirm('Create a PAUSED Meta campaign with a total budget of ₹1,000 for 30 days? It will not spend until you review and activate it in Ads Manager.'))return;try{const j=await adApiRequest('/api/ads/facebook/paid-draft',{message:buildAdMessage(),image:getAdPrimaryImage(),link});alert(`Paused campaign created. Campaign: ${j.campaignId}\nAd set: ${j.adsetId}\nAd: ${j.adId}\nBudget: ₹${j.budgetINR} / ${j.durationDays} days\nReview targeting and activate in Meta Ads Manager.`);}catch(e){alert('Paid ad draft failed: '+e.message);}}
function showView(id){if(!currentRole)return;if(currentRole==='employee'&&id!=='customerFinder')return;document.querySelectorAll('.view').forEach(x=>x.classList.add('hidden'));$(id).classList.remove('hidden');document.querySelectorAll('.nav').forEach(b=>b.classList.toggle('active',b.dataset.view===id));$('laptopFormSection').classList.add('hidden');if(id==='stockin')renderStockInForm();if(id==='challan'){refreshChallanLaptopOptions();refreshCustomerDropdown();if(!$('dcDate').value)$('dcDate').value=todayISO()}if(id==='quotation'){refreshQuotationCustomers();renderQuotationRegister();if(!$('qNumber').value)resetQuotation()}if(id==='invoices'){refreshInvoicePartyOptions();refreshInvoiceLaptopOptions();refreshInvoiceReferenceOptions();renderInvoices();if(!$('invoiceNumber').value)resetInvoiceForm()}if(id==='customers')renderCustomers();if(id==='stockout'){renderStockOutForm();renderOutTable()}if(id==='reports'){renderReports();if(currentRole==='admin'){renderTransactionFlow();renderLaptopHistory()}}if(id==='dashboard'){renderDashboard();renderDashboardTracking();}if(id==='inventory')renderInventory();if(id==='customerFinder'){refreshDynamicOptions();renderCustomerFinder()}if(id==='advertising'){renderAdLaptopList();previewAdMessage();loadAdApiSettings()}if(id==='employees')renderEmployees();if(id==='employeeLaptops'){populateEmployeeLaptopBranches();renderEmployeeLaptops();}if(id==='couriers')renderCouriers();if(id==='payroll'){renderPayrollEmployees();renderPayroll()}if(id==='tally'){renderTallyCentre()}}
document.querySelectorAll('.nav').forEach(b=>b.addEventListener('click',()=>showView(b.dataset.view)));
// Explicitly expose the post-login routine so the login submit handler can always reach it.
window.finishSupabaseLogin = async function(user){
  currentRole=await getCurrentUserRole(user);
  remoteSyncEnabled=false;
  await loadCollectionsFromDatabase();
  installStorageSync();
  remoteSyncEnabled=true;
  $('loginMessage').textContent='';
  $('loginPage').classList.add('hidden');
  $('appShell').classList.remove('hidden');
  $('userBadge').textContent=`Signed in: ${currentRole} (${user.email||''})`;
  document.querySelectorAll('.nav').forEach(b=>b.classList.toggle('hidden',currentRole==='employee'&&b.dataset.view!=='customerFinder'));
  document.querySelectorAll('.admin-only').forEach(el=>el.classList.toggle('hidden',currentRole!=='admin'));
  showView(currentRole==='employee'?'customerFinder':'dashboard');
  renderAll();
  renderDashboardTracking();
  renderCustomers();
  refreshCustomerDropdown();
  renderReplacementModule();
  if(typeof renderQuotationRegister==='function')renderQuotationRegister();
  if(typeof renderChallanTable==='function')renderChallanTable();
  showDatabaseMessage('Connected to Supabase.');
};

$('loginForm').addEventListener('submit',async e=>{e.preventDefault();$('loginMessage').textContent='Connecting to database…';if(!supabaseClient){$('loginMessage').textContent='Supabase is not configured. Add your Project URL and Publishable key in app.js, then upload the file again.';return}const email=$('loginUsername').value.trim(),password=$('loginPassword').value;try{const {data,error}=await supabaseClient.auth.signInWithPassword({email,password});if(error)throw error;await window.finishSupabaseLogin(data.user)}catch(err){console.error(err);try{await supabaseClient.auth.signOut()}catch(signOutError){console.warn('Could not clear failed sign-in session',signOutError)}$('appShell').classList.add('hidden');$('loginPage').classList.remove('hidden');currentRole=null;remoteSyncEnabled=false;$('loginMessage').textContent=err.message||'Sign-in failed. Check your email, password, and Supabase setup.'}});
async function logout(){remoteSyncEnabled=false;currentRole=null;if(supabaseClient)await supabaseClient.auth.signOut();$('appShell').classList.add('hidden');$('loginPage').classList.remove('hidden');$('loginForm').reset();$('loginMessage').textContent=''}
function openForm(id=null){if(currentRole!=='admin')return;editingId=id;const item=laptops.find(x=>x.id===id);$('laptopFormSection').classList.remove('hidden');$('formTitle').textContent=item?'Edit Laptop':'Add New Laptop';$('formMessage').textContent='';$('laptopForm').reset();$('purchaseDate').value=todayISO();refreshDynamicOptions();if(item)FIELDS.forEach(k=>{if($(k))$(k).value=item[k]??''});$('laptopFormSection').scrollIntoView({behavior:'smooth',block:'start'})}
function closeForm(){$('laptopFormSection').classList.add('hidden');editingId=null}
function resetForm(){$('laptopForm').reset();$('purchaseDate').value=todayISO()}
$('laptopForm').addEventListener('submit',e=>{e.preventDefault();if(currentRole!=='admin')return;const v={};FIELDS.forEach(k=>v[k]=$(k).value.trim());v.serial=v.serial.toUpperCase();v.purchasePrice=Number(v.purchasePrice);v.sellingPrice=v.sellingPrice===''?'':Number(v.sellingPrice);if(!STATUSES.includes(v.status)){alert('Please select a valid status.');return}if(laptops.some(x=>String(x.serial).toUpperCase()===v.serial&&x.id!==editingId)){alert('This serial number already exists. Each laptop must have a unique serial number.');return}if(['Sold','Issued'].includes(v.status)&&!v.holder&&!confirm('No customer/staff name entered. Save anyway?'))return;if(v.status==='In Stock'){v.holder='';v.movementDate='';v.sellingPrice=''}if(editingId)laptops=laptops.map(x=>x.id===editingId?{...x,...v}:x);else laptops.unshift({id:uid(),createdAt:new Date().toISOString(),...v});saveData();closeForm();showView('dashboard')});
function deleteLaptop(id){if(currentRole!=='admin')return;const x=laptops.find(y=>y.id===id);if(x&&confirm(`Delete laptop ${x.serial}? Download a backup first if needed.`)){laptops=laptops.filter(y=>y.id!==id);saveData()}}
function csvCell(v){return '"'+String(v??'').replace(/"/g,'""')+'"'}function download(name,content,type='text/plain;charset=utf-8'){const blob=new Blob(['\ufeff',content],{type}),url=URL.createObjectURL(blob),a=document.createElement('a');a.href=url;a.download=name;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),1000)}
function exportCSV(){const csv=[HEADERS,...laptops.map(x=>FIELDS.map(k=>x[k]??''))].map(r=>r.map(csvCell).join(',')).join('\r\n');download('laptop-stock-register.csv',csv,'text/csv;charset=utf-8')}
function parseCSV(text){const rows=[];let row=[],cell='',quoted=false;for(let i=0;i<text.length;i++){const c=text[i];if(quoted){if(c==='"'&&text[i+1]==='"'){cell+='"';i++}else if(c==='"')quoted=false;else cell+=c}else if(c==='"')quoted=true;else if(c===','){row.push(cell);cell=''}else if(c==='\n'){row.push(cell.replace(/\r$/,''));rows.push(row);row=[];cell=''}else cell+=c}if(cell.length||row.length){row.push(cell.replace(/\r$/,''));rows.push(row)}return rows}
function importCSV(e){if(currentRole!=='admin'){e.target.value='';return}const file=e.target.files[0];if(!file)return;const reader=new FileReader();reader.onload=()=>{try{const rows=parseCSV(String(reader.result).replace(/^\ufeff/,'')),imported=rows.slice(1).filter(r=>r.some(v=>v.trim())).map(r=>{const x={};FIELDS.forEach((k,i)=>x[k]=r[i]??'');x.serial=x.serial.trim().toUpperCase();x.purchasePrice=Number(x.purchasePrice)||0;x.sellingPrice=x.sellingPrice===''?'':Number(x.sellingPrice);x.status=STATUSES.includes(x.status)?x.status:'In Stock';x.id=uid();return x}).filter(x=>x.serial);let added=0,skipped=0;for(const x of imported){if(laptops.some(y=>String(y.serial).toUpperCase()===x.serial)){skipped++;continue}laptops.unshift(x);added++}saveData();alert(`Import complete. Added: ${added}. Skipped duplicate serial numbers: ${skipped}.`)}catch{alert('Could not import this CSV. Use a CSV exported from this app.')}e.target.value=''};reader.readAsText(file)}
function backupJSON(){let deliveryChallans=[];try{deliveryChallans=JSON.parse(localStorage.getItem('dosElectronicsDeliveryChallans_v1')||'[]')}catch{}download('dos-electronics-full-backup.json',JSON.stringify({app:'Dos Electronics Office App',version:7,exportedAt:new Date().toISOString(),laptops,customers,employees,couriers,payrolls,quotations,replacements,invoices,deliveryChallans,employeeLaptops},null,2),'application/json')}
function restoreJSON(e){if(currentRole!=='admin'){e.target.value='';return}const file=e.target.files[0];if(!file)return;const r=new FileReader();r.onload=()=>{try{const data=JSON.parse(r.result),arr=Array.isArray(data)?data:data.laptops;if(!Array.isArray(arr))throw Error('Invalid backup');if(!confirm(`Replace current ${laptops.length} records with ${arr.length} backup records?`)){e.target.value='';return}const seen=new Set();laptops=arr.filter(x=>{const s=String(x.serial||'').trim().toUpperCase();if(!s||seen.has(s))return false;seen.add(s);return true}).map(x=>({...x,id:x.id||uid(),serial:String(x.serial).trim().toUpperCase(),status:STATUSES.includes(x.status)?x.status:'In Stock'}));if(Array.isArray(data.employees)){employees=data.employees;writeStore(EMP_KEY,employees)}if(Array.isArray(data.employeeLaptops)){employeeLaptops=data.employeeLaptops;writeStore(EMP_LAPTOP_KEY,employeeLaptops)}if(Array.isArray(data.couriers)){couriers=data.couriers;writeStore(COURIER_KEY,couriers)}if(Array.isArray(data.payrolls)){payrolls=data.payrolls;writeStore(PAYROLL_KEY,payrolls)}if(Array.isArray(data.quotations)){quotations=data.quotations;writeStore(QUOTE_KEY,quotations)}if(Array.isArray(data.invoices)){invoices=data.invoices;writeStore(INVOICE_KEY,invoices)}if(Array.isArray(data.customers)){customers=data.customers;writeStore(CUSTOMER_KEY,customers)}if(Array.isArray(data.replacements)){replacements=data.replacements;writeStore(REPLACEMENT_KEY,replacements)}if(Array.isArray(data.deliveryChallans)){writeStore('dosElectronicsDeliveryChallans_v1',data.deliveryChallans)}saveData();renderCustomers();refreshCustomerDropdown();renderReplacementModule();if(typeof renderQuotationRegister==='function')renderQuotationRegister();
    if(typeof renderInvoices==='function')renderInvoices();
    if(typeof renderDashboardTracking==='function')renderDashboardTracking();if(typeof renderQuotationTable==='function')renderQuotationTable();if(typeof renderChallanTable==='function')renderChallanTable();alert('Backup restored.')}catch{alert('Invalid backup file.')}e.target.value=''};r.readAsText(file)}
async function clearAll(){
  if(currentRole!=='admin'){alert('Only an administrator can clear the Laptop Register.');return;}
  if(!supabaseClient){alert('The shared database is not connected. No records were deleted.');return;}
  if(!confirm('Delete ALL Laptop Register records from this browser and the shared database? Other modules will NOT be deleted.'))return;
  if(!confirm('Final confirmation: permanently delete every Laptop Register record? Download a backup first.'))return;
  const previousSync=remoteSyncEnabled;
  try{
    if(typeof backupJSON==='function')backupJSON();
    remoteSyncEnabled=false;
    laptops=[];
    localStorage.setItem(KEY,JSON.stringify([]));
    localStorage.removeItem('officeLaptopStock_v1');
    localStorage.removeItem('officeLaptopStock');
    await upsertCollection('laptops',[]);
    remoteSyncEnabled=previousSync;
    renderAll();renderReports();
    alert('Laptop Register cleared successfully. Other module records were preserved.');
  }catch(err){
    remoteSyncEnabled=previousSync;
    console.error('Laptop Register deletion failed:',err);
    alert('Could not confirm deletion in the shared database. Please check the connection and try again.');
  }
}
// Employee laptop management: separate collection; never touches stock inventory.
function populateEmployeeLaptopBranches(){
  // Rebuild the branch list from both configured names and the imported records.
  // This is important after a page reload: imported worksheet names must remain
  // available in the dropdown even though they were not in the original list.
  const actual=[...new Set((employeeLaptops||[]).map(x=>String(x.branch||'').trim()).filter(Boolean))];
  actual.forEach(name=>{if(!EMPLOYEE_LAPTOP_BRANCHES.some(b=>employeeLaptopHeaderKey(b)===employeeLaptopHeaderKey(name)))EMPLOYEE_LAPTOP_BRANCHES.push(name);});
  const branches=[...new Set(EMPLOYEE_LAPTOP_BRANCHES)].sort((a,b)=>a.localeCompare(b,undefined,{sensitivity:'base'}));
  const make=(id,allLabel)=>{const el=$(id);if(!el)return;const old=el.value;el.innerHTML=(allLabel?'<option value="">All Branches</option>':'<option value="">Select Branch</option>')+branches.map(b=>`<option value="${escAttr(b)}">${esc(b)}</option>`).join('');if(branches.includes(old))el.value=old;};
  make('elBranch',false);make('employeeLaptopBranchFilter',true);make('dashboardBranchFilter',true);
}
$('dashboardBranchFilter')?.addEventListener('change',renderDashboardBranchChart);
function resetEmployeeLaptopForm(){const f=$('employeeLaptopForm');if(!f)return;f.reset();$('employeeLaptopEditId').value='';$('employeeLaptopFormTitle').textContent='Add Employee Laptop Record';}
function renderEmployeeLaptops(){
  if(!$('employeeLaptopTable'))return;populateEmployeeLaptopBranches();
  const branch=$('employeeLaptopBranchFilter').value,q=($('employeeLaptopSearch').value||'').trim().toLowerCase();
  const rows=employeeLaptops.filter(x=>(!branch||employeeLaptopHeaderKey(x.branch)===employeeLaptopHeaderKey(branch))&&[x.employee,x.brand,x.serial,x.phone,x.address,x.branch].join(' ').toLowerCase().includes(q));
  $('employeeLaptopCount').textContent=`Showing ${rows.length} of ${employeeLaptops.length} employee laptop record(s)`;
  $('employeeLaptopTable').innerHTML=rows.length?`<div class="tablewrap"><table><thead><tr><th>Branch</th><th>Employee</th><th>Brand / Model</th><th>Serial Number</th><th>Shipping Date</th><th>Return Received</th><th>Phone</th><th>Courier Charges</th><th>Address / Courier Location</th><th>Actions</th></tr></thead><tbody>${rows.map(x=>`<tr><td>${esc(x.branch||'—')}</td><td>${esc(x.employee||'—')}</td><td>${esc(x.brand||'—')}</td><td>${esc(x.serial||'—')}</td><td>${esc(x.shippingDate||'—')}</td><td>${esc(x.returnDate||'—')}</td><td>${esc(x.phone||'—')}</td><td>${x.courierCharges!==''&&x.courierCharges!=null?money(x.courierCharges):'—'}</td><td style="white-space:normal;min-width:220px">${esc(x.address||'—')}</td><td><div class="actions"><button class="light" type="button" onclick="editEmployeeLaptop('${escAttr(x.id)}')">Edit</button><button class="danger" type="button" onclick="deleteEmployeeLaptop('${escAttr(x.id)}')">Delete</button></div></td></tr>`).join('')}</tbody></table></div>`:'<div class="empty">No employee laptop records found. Import your branch CSV or add a record.</div>';
}
function editEmployeeLaptop(id){const x=employeeLaptops.find(y=>y.id===id);if(!x)return;populateEmployeeLaptopBranches();$('employeeLaptopEditId').value=x.id;$('elBranch').value=x.branch||'';$('elEmployee').value=x.employee||'';$('elBrand').value=x.brand||'';$('elSerial').value=x.serial||'';$('elShippingDate').value=x.shippingDate||'';$('elReturnDate').value=x.returnDate||'';$('elPhone').value=x.phone||'';$('elCourierCharges').value=x.courierCharges??'';$('elAddress').value=x.address||'';$('employeeLaptopFormTitle').textContent='Edit Employee Laptop Record';$('employeeLaptopForm').scrollIntoView({behavior:'smooth'});}
function deleteEmployeeLaptop(id){if(currentRole!=='admin')return;const x=employeeLaptops.find(y=>y.id===id);if(!x||!confirm('Delete employee laptop record for '+(x.employee||'this employee')+'?'))return;employeeLaptops=employeeLaptops.filter(y=>y.id!==id);if(writeStore(EMP_LAPTOP_KEY,employeeLaptops)){renderEmployeeLaptops();renderDashboardBranchChart();}}
$('employeeLaptopForm')?.addEventListener('submit',e=>{e.preventDefault();if(currentRole!=='admin')return;const id=$('employeeLaptopEditId').value;const item={id:id||makeId('EL'),branch:$('elBranch').value,employee:$('elEmployee').value.trim(),brand:$('elBrand').value.trim(),serial:$('elSerial').value.trim(),shippingDate:$('elShippingDate').value,returnDate:$('elReturnDate').value,phone:$('elPhone').value.trim(),courierCharges:$('elCourierCharges').value===''?'':Number($('elCourierCharges').value),address:$('elAddress').value.trim()};if(!item.branch||!item.employee){alert('Please select a branch and enter employee name.');return}employeeLaptops=id?employeeLaptops.map(x=>x.id===id?item:x):[item,...employeeLaptops];if(writeStore(EMP_LAPTOP_KEY,employeeLaptops)){resetEmployeeLaptopForm();renderEmployeeLaptops();renderDashboardBranchChart();}});
function exportEmployeeLaptopsCSV(){const headers=['Branch','Employee','Brand / Model','Serial Number','Shipping Date','Return Received Date','Phone Number','Courier Charges','Address / Courier Location'];const keys=['branch','employee','brand','serial','shippingDate','returnDate','phone','courierCharges','address'];const csv=[headers,...employeeLaptops.map(x=>keys.map(k=>x[k]??''))].map(r=>r.map(csvCell).join(',')).join('\r\n');download('dos-electronics-employee-laptops.csv',csv,'text/csv;charset=utf-8');}
function employeeLaptopHeaderKey(value){return String(value??'').trim().toLowerCase().replace(/[^a-z0-9]/g,'');}
function employeeLaptopHeaderIndex(headers,aliases){const normalized=headers.map(employeeLaptopHeaderKey);for(const alias of aliases){const i=normalized.indexOf(employeeLaptopHeaderKey(alias));if(i>=0)return i;}return -1;}
function employeeLaptopDate(value){
  if(value===null||value===undefined||value==='')return '';
  if(value instanceof Date&&!isNaN(value))return value.toISOString().slice(0,10);
  if(typeof value==='number'&&window.XLSX?.SSF?.parse_date_code){const d=XLSX.SSF.parse_date_code(value);if(d)return `${d.y}-${String(d.m).padStart(2,'0')}-${String(d.d).padStart(2,'0')}`;}
  const text=String(value).trim();if(!text)return '';
  if(/^\d{4}-\d{1,2}-\d{1,2}/.test(text)){const d=new Date(text);return isNaN(d)?text:d.toISOString().slice(0,10);}
  const m=text.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{2,4})$/);if(m){let year=Number(m[3]);if(year<100)year+=2000;return `${year}-${String(Number(m[2])).padStart(2,'0')}-${String(Number(m[1])).padStart(2,'0')}`;}
  const d=new Date(text);return isNaN(d)?text:d.toISOString().slice(0,10);
}
function employeeLaptopBranchFromSheet(sheetName){
  const key=employeeLaptopHeaderKey(sheetName);
  const match=EMPLOYEE_LAPTOP_BRANCHES.find(b=>employeeLaptopHeaderKey(b)===key);if(match)return match;
  const aliases={
    coreblore:'Core Blore',coreblr:'Core Blore',bangalore:'Core Blore',bengaluru:'Core Blore',blr:'Core Blore',
    corehyd:'core Hyd',hyderabad:'core Hyd',hyd:'core Hyd',
    corechennai:'core chennai',chennai:'core chennai',
    nonitmashreqbank:'NON IT Mashreq bank',nonitmashreq:'NON IT Mashreq bank',
    mashreqbank1:'Mashreq Bank- 1',mashreq1:'Mashreq Bank- 1',mashreq:'Mashreq Bank- 1',
    morganstanley:'Morgan stanley',coreexit:'core exit',creditsuisse:'credit suisse',
    deputedexit:'DEPUTED exit',monitor:'monitor',quadeye:'Quad eye',tcs:'Tcs'
  };
  if(aliases[key])return aliases[key];
  const clean=String(sheetName||'').trim();if(clean&&!EMPLOYEE_LAPTOP_BRANCHES.includes(clean))EMPLOYEE_LAPTOP_BRANCHES.push(clean);return clean||'Unassigned';
}
function employeeLaptopMeta(grid){
  const meta={employee:'',phone:'',email:''};
  for(let r=0;r<Math.min(grid.length,20);r++){
    const row=grid[r]||[];
    for(let c=0;c<row.length;c++){
      const key=employeeLaptopHeaderKey(row[c]);
      if(['name','employeename','employee'].includes(key)&&!meta.employee){
        for(let k=c+1;k<Math.min(row.length,c+3);k++){
          const candidate=String(row[k]??'').trim();
          if(candidate&&!/no rentals|rentals now|closed|paid till|not applicable/i.test(candidate)){meta.employee=candidate;break;}
        }
      }
      if(['phno','phone','phonenumber','mobile'].includes(key)&&!meta.phone){
        for(let k=c+1;k<row.length;k++)if(String(row[k]??'').trim()){meta.phone=String(row[k]).trim();break;}
      }
      if(['emailid','email','emailaddress'].includes(key)&&!meta.email){
        for(let k=c+1;k<row.length;k++)if(String(row[k]??'').trim()){meta.email=String(row[k]).trim();break;}
      }
    }
  }
  // Some older worksheets have an unlabelled employee name in the row directly
  // above the email/contact information (for example the NearTekPod sheet).
  if(!meta.employee){
    const headerAt=grid.findIndex(row=>(row||[]).some(v=>['date','deliverydate','product','make','sn','serialnumber'].includes(employeeLaptopHeaderKey(v))));
    if(headerAt>0){
      for(let r=0;r<headerAt;r++){
        const values=(grid[r]||[]).filter(v=>v!==null&&v!==undefined&&String(v).trim());
        if(values.length===1){
          const value=String(values[0]).trim();
          if(value.length>2&&!/^\d+([.,]\d+)?$/.test(value)&&!/@/.test(value)&&!['name','phno','emailid','e-mailid'].includes(employeeLaptopHeaderKey(value))&&!/phone\s*number|no rentals|rentals now|closed|paid till/i.test(value)&&!/^(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)$/i.test(value)){meta.employee=value;break;}
        }
      }
    }
  }
  return meta;
}
function employeeLaptopLooksDate(value){
  if(value instanceof Date&&!isNaN(value))return true;
  const s=String(value??'').trim();
  return /^\d{4}[-/]\d{1,2}[-/]\d{1,2}/.test(s)||/^\d{1,2}[./-]\d{1,2}[./-]\d{2,4}$/.test(s)||/^\d{1,2}(st|nd|rd|th)?\s+(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)/i.test(s);
}
function employeeLaptopLooksSerial(value){
  const raw=String(value??'').trim().replace(/^s\/n\s*:/i,'').replace(/[;\s]+$/g,'');
  const parts=raw.split(',').map(v=>v.trim()).filter(Boolean);
  if(!parts.length)return false;
  return parts.every(part=>{
    if(/\s/.test(part))return false;
    const s=part;
    if(s.length<6||s.length>28)return false;
    if(/laptop|monitor|desktop|bill|nos|paid|recd|return|shipped|jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec|rentals|closed/i.test(s))return false;
    if(!/[a-z]/i.test(s)||!/\d/.test(s))return false;
    if(/^\d{1,2}[./-]\d{1,2}/.test(s))return false;
    return /^[a-z0-9-]+$/i.test(s);
  });
}
function employeeLaptopRowsFromGrid(grid,sheetName){
  if(!Array.isArray(grid)||!grid.length)return [];
  if(['aptly','sheet47','uday'].includes(employeeLaptopHeaderKey(sheetName)))return [];
  const defaultBranch=employeeLaptopBranchFromSheet(sheetName),meta=employeeLaptopMeta(grid);
  const aliases={
    employee:['EMPLOYEES','EMPLOYEE','EMPLOYEE NAME','NAME','STAFF NAME','ASSIGNED TO','USER NAME'],
    brand:['Brand name','Brand','Brand / Model','Laptop Brand','Model','Product','Make','Description','Item','Configuration','Configerations','Configurations','Product Description'],
    serial:['serial number','serial no','serial','service tag','asset serial','S/N','S N','SN','Serial #','Serial Number / Service Tag'],
    shippingDate:['Shipping date','Ship date','Dispatch date','Date shipped','Date','Delivery Date','Issued Date'],
    returnDate:['Return Received dt','Return Received Date','Return date','Received date','Laptop return date','Date Returned'],
    phone:['Phone number','Phone','Mobile number','Contact number','Mobile'],
    courierCharges:['Courier charges','Courier charge','Shipping charges','Courier cost'],
    address:['Address','Location','Courier location','Employee address'],
    branch:['Branch','Branch name','Location name'],
    status:['Activity','Status','Laptop Status','Movement']
  };
  let headerRow=-1,ix={};
  for(let r=0;r<Math.min(grid.length,25);r++){
    const row=grid[r]||[],found={};
    for(const [field,names] of Object.entries(aliases))found[field]=employeeLaptopHeaderIndex(row,names);
    const hasSerial=found.serial>=0,hasDescription=found.brand>=0;
    if(hasSerial&&(hasDescription||found.employee>=0)){headerRow=r;ix=found;break;}
  }
  const out=[];
  const makeRecord=(row,values={})=>{
    const charge=String(values.courierCharges??'').replace(/[₹,\s]/g,'');
    return {id:makeId('EL'),branch:String(values.branch||defaultBranch).trim()||defaultBranch,
      employee:String(values.employee||meta.employee||'Unassigned').trim(),
      brand:String(values.brand||'').trim(),
      serial:employeeLaptopLooksSerial(values.serial)?String(values.serial||'').trim().replace(/^s\/n\s*:/i,'').replace(/[\s,;]+$/g,'').toUpperCase():'',
      shippingDate:employeeLaptopDate(values.shippingDate),
      returnDate:employeeLaptopDate(values.returnDate),
      phone:String(values.phone||meta.phone||'').trim(),
      courierCharges:charge===''?'':(Number(charge)||0),
      address:String(values.address||'').trim()};
  };
  if(headerRow>=0){
    const get=(row,field)=>ix[field]>=0?row[ix[field]]:'';
    for(const row of grid.slice(headerRow+1)){
      if(!Array.isArray(row)||!row.some(v=>String(v??'').trim()))continue;
      const base={employee:get(row,'employee'),brand:get(row,'brand'),shippingDate:get(row,'shippingDate'),returnDate:get(row,'returnDate'),phone:get(row,'phone'),courierCharges:get(row,'courierCharges'),address:get(row,'address'),branch:get(row,'branch')};
      const serials=String(get(row,'serial')||'').split(',').map(v=>v.trim()).filter(employeeLaptopLooksSerial);
      if(serials.length>1)serials.forEach(serial=>{const record=makeRecord(row,{...base,serial});if(record.employee)out.push(record);});
      else {const record=makeRecord(row,{...base,serial:serials[0]||''});if(record.employee&&(record.serial||record.brand))out.push(record);}
    }
  }

  // Fallback for the actual historical workbook: its branch tabs use several
  // layouts rather than one consistent header row (date/no/product/make/SN,
  // shipped/recd tables, side-by-side old/new laptop tables, and rental logs).
  const statusWords=/^(shipped|hand delivered|recd|received|returned|return|pickup|delivered|replacement|replaced|rental|issued|dispatch|dispatched|in use|active)$/i;
  for(let r=0;r<grid.length;r++){
    const row=grid[r]||[];
    if(!row.some(v=>String(v??'').trim()))continue;
    const texts=row.map(v=>String(v??'').trim());
    if(texts.some(v=>/^(name|phno|emailid|e-mailid):?$/i.test(v)))continue;
    if(texts.some(v=>/^(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)$/i.test(v)))continue;
    if(texts.some(v=>/no rentals now|paid till|closed|oct bill|total laptops/i.test(v)))continue;
    // Do not treat headings or notes as laptop entries.
    if(texts.some(v=>/^(date|sl\.?no|s\.?no|serial number|product|make|activity|return date)$/i.test(v)))continue;
    const serialIndexes=[];
    row.forEach((v,i)=>{if(employeeLaptopLooksSerial(v))serialIndexes.push(i);});
    let serialIndex=serialIndexes.length?serialIndexes[serialIndexes.length-1]:-1;
    let brand='',employee=meta.employee||'',shippingDate='',returnDate='',phone=meta.phone||'',address='',statusIndex=-1;
    const statusAt=row.findIndex(v=>statusWords.test(String(v??'').trim()));
    if(statusAt>=0)statusIndex=statusAt;
    // In shipped/recd layout the product description sits immediately before
    // the serial; some sheets place it two columns before the serial.
    if(serialIndex>=0){
      for(let c=serialIndex-1;c>=0;c--){
        const v=String(row[c]??'').trim();
        if(!v||employeeLaptopLooksDate(row[c])||statusWords.test(v)||/^\d+([.,]\d+)?$/.test(v))continue;
        if(/@/.test(v)||/^\+?[\d\s()-]{7,}$/.test(v))continue;
        if(v.length>=4){brand=v;break;}
      }
      // Employee/user commonly appears after serial or in the known employee
      // column of the newer rental/dispatch worksheets.
      for(let c=serialIndex+1;c<row.length;c++){
        const v=String(row[c]??'').trim();
        if(!v||statusWords.test(v)||employeeLaptopLooksDate(row[c])||/^\+?[\d\s()-]{7,}$/.test(v)||/\b(pvt|private|limited|ltd|technologies|technology|company|inc\.?|llp)\b/i.test(v))continue;
        if(v.length>2&&!/^\d+([.,]\d+)?$/.test(v)&&!/@/.test(v)){employee=v;break;}
      }
      // A few layouts put employee before the product/serial pair.
      if(!employee){
        for(let c=0;c<serialIndex;c++){
          const v=String(row[c]??'').trim();
          if(v&&!employeeLaptopLooksDate(row[c])&&!statusWords.test(v)&&!/^\d+([.,]\d+)?$/.test(v)&&!employeeLaptopLooksSerial(v)&&!/@/.test(v)&&v.length>2){employee=v;}
        }
      }
    }else{
      // Keep rows without serial only when a real employee name and a clear
      // laptop/product description are present.
      const productIndex=row.findIndex(v=>/laptop|thinkpad|macbook|dell|hp |lenovo|acer|desktop|monitor/i.test(String(v??'')));
      if(productIndex>=0)brand=String(row[productIndex]).trim();
    }
    row.forEach((v,c)=>{
      if(employeeLaptopLooksDate(v)){
        if(c<=(serialIndex>=0?serialIndex:row.length-1)&&!shippingDate)shippingDate=employeeLaptopDate(v);
        else if(!returnDate)returnDate=employeeLaptopDate(v);
      }
      const value=String(v??'').trim();
      if(!phone&&/^\+?[\d\s()-]{9,}$/.test(value))phone=value;
    });
    if(!brand&&serialIndex>=0){
      // Fall back to the nearest meaningful product-like cell before serial.
      const candidates=row.slice(0,serialIndex).map(v=>String(v??'').trim()).filter(v=>v.length>4&&!employeeLaptopLooksDate(v)&&!statusWords.test(v)&&!employeeLaptopLooksSerial(v)&&!/^\d+([.,]\d+)?$/.test(v));
      brand=candidates[candidates.length-1]||'';
    }
    // Some newer sheets store employee in fixed columns H (after serial G)
    // or G (after serial F); the loop above handles these, while metadata
    // employee names are retained for older per-customer sheets.
    const serialValue=serialIndex>=0?String(row[serialIndex]??''):'';
    const serials=serialValue.split(',').map(v=>v.trim()).filter(employeeLaptopLooksSerial);
    const makeOne=serial=>makeRecord(row,{employee,brand,serial,shippingDate,returnDate,phone,address});
    const records=serials.length>1?serials.map(makeOne):[makeOne(serials[0]||'')];
    for(const record of records){
      if(record.employee&&(record.serial||record.brand)&&
         !/^(total|laptops?|old laptops?|new laptops?|monitors?)$/i.test(record.brand)&&
         !/^\d+\s*(laptops?|monitors?|desktops?)$/i.test(record.brand)&&
         !/no rentals now|paid till|oct bill|closed/i.test(record.brand))out.push(record);
    }
  }
  return out;
}
function commitEmployeeLaptopImport(sheets,fileName){
  // Preserve every real worksheet name in the branch selector, including tabs with zero rows.
  sheets.forEach(sheet=>{const name=String(sheet.name||'').trim();if(name&&!['sheet47'].includes(employeeLaptopHeaderKey(name))&&!EMPLOYEE_LAPTOP_BRANCHES.some(b=>employeeLaptopHeaderKey(b)===employeeLaptopHeaderKey(name)))EMPLOYEE_LAPTOP_BRANCHES.push(name);});
  const sheetResults=sheets.map(s=>({name:s.name,records:employeeLaptopRowsFromGrid(s.rows,s.name)}));
  const imported=sheetResults.flatMap(s=>s.records);
  if(!imported.length)throw new Error('No employee laptop rows were detected. This workbook uses multiple older branch layouts; check that the selected workbook contains employee/laptop rows.');
  const duplicateKey=x=>{
    const branch=employeeLaptopHeaderKey(x.branch);
    if(x.serial)return branch+'|SN|'+employeeLaptopHeaderKey(x.serial);
    return branch+'|NO-SN|'+[x.employee,x.brand,x.shippingDate,x.returnDate].map(employeeLaptopHeaderKey).join('|');
  };
  const seen=new Set(employeeLaptops.map(duplicateKey));
  const accepted=[];let skipped=0,missingSerial=0;
  for(const item of imported){
    if(!item.employee){skipped++;continue;}
    if(!item.serial)missingSerial++;
    const key=duplicateKey(item);
    if(seen.has(key)){skipped++;continue;}
    accepted.push(item);seen.add(key);
  }
  if(!accepted.length)throw new Error('All detected rows were duplicates or had no employee name. Nothing was imported.');
  const sheetSummary=sheetResults.map(s=>`${s.name}: ${s.records.length}`).join('\n');
  const preview=accepted.slice(0,8).map(x=>`${x.branch} | ${x.employee} | ${x.brand||'No description'} | ${x.serial||'No serial'}`).join('\n');
  if(!confirm(`Import from ${fileName}?\n\nWorksheets found: ${sheets.length}\nDetected laptop records: ${imported.length}\n\nRecords detected by worksheet:\n${sheetSummary}\n\nNew records: ${accepted.length}\nDuplicates / invalid rows: ${skipped}\nRecords without serial number: ${missingSerial}\n\nFirst records:\n${preview}\n\nContinue?`))return;
  employeeLaptops=[...accepted,...employeeLaptops];
  if(!writeStore(EMP_LAPTOP_KEY,employeeLaptops))throw new Error('Could not save records to browser storage.');
  populateEmployeeLaptopBranches();renderEmployeeLaptops();renderDashboardBranchChart();
  alert(`Import complete. Added: ${accepted.length}. Skipped duplicates / invalid rows: ${skipped}. Records without serial number: ${missingSerial}.\n\nAll worksheet branch names are now available in the Branch dropdown.`);
}
function importEmployeeLaptopsFile(e){
  if(currentRole!=='admin'){e.target.value='';return;}
  const file=e.target.files?.[0];if(!file)return;
  const ext=(file.name.split('.').pop()||'').toLowerCase();
  if(ext==='csv'){
    const reader=new FileReader();reader.onload=()=>{try{const grid=parseCSV(String(reader.result).replace(/^\ufeff/,''));commitEmployeeLaptopImport([{name:file.name.replace(/\.csv$/i,''),rows:grid}],file.name);}catch(err){console.error(err);alert('CSV import failed: '+err.message);}finally{e.target.value='';}};
    reader.readAsText(file);return;
  }
  if(!['xlsx','xls'].includes(ext)){alert('Please select an Excel (.xlsx or .xls) or CSV file.');e.target.value='';return;}
  if(!window.XLSX){alert('Excel reader could not load. Check your internet connection, refresh the app, and try again.');e.target.value='';return;}
  const reader=new FileReader();reader.onload=()=>{
    try{
      const workbook=XLSX.read(reader.result,{type:'array',cellDates:true});
      const sheets=workbook.SheetNames.map(name=>({name,rows:XLSX.utils.sheet_to_json(workbook.Sheets[name],{header:1,defval:'',raw:true,blankrows:false})}));
      commitEmployeeLaptopImport(sheets,file.name);
    }catch(err){console.error('Employee laptop import failed:',err);alert('Excel import failed: '+err.message);}
    finally{e.target.value='';}
  };
  reader.onerror=()=>{alert('Could not read this Excel file.');e.target.value='';};
  reader.readAsArrayBuffer(file);
}
function importEmployeeLaptopsCSV(e){importEmployeeLaptopsFile(e);}


// Employee management (saved in this browser, separate from laptop records)
function resetEmployeeForm(){ $('employeeForm').reset();$('employeeEditId').value='';$('employeeFormTitle').textContent='Add Employee';$('employeeActive').value='Active'; }
$('employeeForm').addEventListener('submit',e=>{e.preventDefault();if(currentRole!=='admin')return;const id=$('employeeEditId').value,code=$('employeeCode').value.trim().toUpperCase();if(employees.some(x=>String(x.code).toUpperCase()===code&&x.id!==id)){alert('Employee ID already exists.');return}const item={id:id||makeId('EMP'),code,name:$('employeeName').value.trim(),phone:$('employeePhone').value.trim(),designation:$('employeeDesignation').value.trim(),joinDate:$('employeeJoinDate').value,salary:Number($('employeeSalary').value)||0,bank:$('employeeBank').value.trim(),status:$('employeeActive').value};employees=id?employees.map(x=>x.id===id?item:x):[item,...employees];if(writeStore(EMP_KEY,employees)){resetEmployeeForm();renderEmployees();renderPayrollEmployees()}});
function editEmployee(id){const x=employees.find(y=>y.id===id);if(!x)return;$('employeeEditId').value=x.id;$('employeeCode').value=x.code||'';$('employeeName').value=x.name||'';$('employeePhone').value=x.phone||'';$('employeeDesignation').value=x.designation||'';$('employeeJoinDate').value=x.joinDate||'';$('employeeSalary').value=x.salary||0;$('employeeBank').value=x.bank||'';$('employeeActive').value=x.status||'Active';$('employeeFormTitle').textContent='Edit Employee';$('employeeForm').scrollIntoView({behavior:'smooth'})}
function deleteEmployee(id){if(confirm('Delete this employee? Existing saved payslips will remain.')){employees=employees.filter(x=>x.id!==id);writeStore(EMP_KEY,employees);renderEmployees();renderPayrollEmployees()}}
function renderEmployees(){if(!$('employeeTable'))return;const q=($('employeeSearch')?.value||'').toLowerCase();const rows=employees.filter(x=>[x.code,x.name,x.phone,x.designation,x.status].join(' ').toLowerCase().includes(q));$('employeeTable').innerHTML=rows.length?'<div class="tablewrap"><table><thead><tr><th>Employee ID</th><th>Name</th><th>Phone</th><th>Designation</th><th>Monthly Salary</th><th>Status</th><th>Actions</th></tr></thead><tbody>'+rows.map(x=>`<tr><td>${esc(x.code)}</td><td>${esc(x.name)}</td><td>${esc(x.phone||'—')}</td><td>${esc(x.designation||'—')}</td><td>${safeMoney(x.salary)}</td><td>${esc(x.status||'Active')}</td><td><div class="actions"><button class="light" onclick="editEmployee('${escAttr(x.id)}')">Edit</button><button class="danger" onclick="deleteEmployee('${escAttr(x.id)}')">Delete</button></div></td></tr>`).join('')+'</tbody></table></div>':'<div class="empty">No employees yet. Add the first employee above.</div>'}
// Manual courier register and update history
function resetCourierForm(){$('courierForm').reset();$('courierEditId').value='';$('courierFormTitle').textContent='Add Courier Shipment';$('courierDispatchDate').value=todayISO();$('courierStatus').value='Booked'}
$('courierForm').addEventListener('submit',e=>{e.preventDefault();if(currentRole!=='admin')return;const id=$('courierEditId').value,tracking=$('courierTracking').value.trim();const existing=couriers.find(x=>String(x.tracking).toLowerCase()===tracking.toLowerCase()&&x.id!==id);if(existing&&!confirm('This tracking number already exists. Save another shipment anyway?'))return;const old=couriers.find(x=>x.id===id);const item={id:id||makeId('CR'),company:$('courierCompany').value.trim(),tracking,recipient:$('courierRecipient').value.trim(),phone:$('courierPhone').value.trim(),dispatchDate:$('courierDispatchDate').value,expectedDate:$('courierExpectedDate').value,status:$('courierStatus').value,notes:$('courierNotes').value.trim(),history:old?.history||[]};item.history.push({date:new Date().toISOString(),status:item.status,notes:item.notes||'Shipment details saved'});couriers=id?couriers.map(x=>x.id===id?item:x):[item,...couriers];if(writeStore(COURIER_KEY,couriers)){resetCourierForm();renderCouriers()}});
function editCourier(id){const x=couriers.find(y=>y.id===id);if(!x)return;$('courierEditId').value=x.id;$('courierCompany').value=x.company||'';$('courierTracking').value=x.tracking||'';$('courierRecipient').value=x.recipient||'';$('courierPhone').value=x.phone||'';$('courierDispatchDate').value=x.dispatchDate||'';$('courierExpectedDate').value=x.expectedDate||'';$('courierStatus').value=x.status||'Booked';$('courierNotes').value=x.notes||'';$('courierFormTitle').textContent='Update Courier Shipment';$('courierForm').scrollIntoView({behavior:'smooth'})}
function courierHistory(id){const x=couriers.find(y=>y.id===id);if(!x)return;const h=(x.history||[]).map(v=>new Date(v.date).toLocaleString('en-IN')+' — '+v.status+(v.notes?' — '+v.notes:'')).join('\n');alert('Tracking history: '+(h||'No history'))}
function deleteCourier(id){if(confirm('Delete this shipment record?')){couriers=couriers.filter(x=>x.id!==id);writeStore(COURIER_KEY,couriers);renderCouriers()}}
function renderCouriers(){if(!$('courierTable'))return;const q=($('courierSearch')?.value||'').toLowerCase();const rows=couriers.filter(x=>[x.company,x.tracking,x.recipient,x.phone,x.status].join(' ').toLowerCase().includes(q));$('courierTable').innerHTML=rows.length?'<div class="tablewrap"><table><thead><tr><th>Courier</th><th>Tracking / AWB</th><th>Recipient</th><th>Dispatch</th><th>Expected</th><th>Status</th><th>Latest Notes</th><th>Actions</th></tr></thead><tbody>'+rows.map(x=>`<tr><td>${esc(x.company)}</td><td>${esc(x.tracking)}</td><td>${esc(x.recipient)}</td><td>${esc(x.dispatchDate||'—')}</td><td>${esc(x.expectedDate||'—')}</td><td>${esc(x.status)}</td><td>${esc(x.notes||'—')}</td><td><div class="actions"><button class="light" onclick="editCourier('${escAttr(x.id)}')">Update</button><button class="light" onclick="courierHistory('${escAttr(x.id)}')">History</button><button class="danger" onclick="deleteCourier('${escAttr(x.id)}')">Delete</button></div></td></tr>`).join('')+'</tbody></table></div>':'<div class="empty">No courier shipments yet.</div>'}
// Payroll calculations and printable payslips
function renderPayrollEmployees(){if(!$('payEmployee'))return;const old=$('payEmployee').value;const active=employees.filter(x=>x.status!=='Inactive');$('payEmployee').innerHTML='<option value="">Select employee</option>'+active.map(x=>`<option value="${escAttr(x.id)}">${esc(x.code)} — ${esc(x.name)}</option>`).join('');if(active.some(x=>x.id===old))$('payEmployee').value=old;const emp=employees.find(x=>x.id===$('payEmployee').value);if(emp&&!$('payBasic').value)$('payBasic').value=emp.salary||0}
$('payEmployee').addEventListener('change',()=>{const x=employees.find(y=>y.id===$('payEmployee').value);$('payBasic').value=x?x.salary:0;calculatePayrollPreview()});['payBasic','payAllowances','payDeductions','payDays'].forEach(id=>$(id).addEventListener('input',calculatePayrollPreview));
function payrollAmounts(){let basic=Number($('payBasic').value)||0,allow=Number($('payAllowances').value)||0,deduct=Number($('payDeductions').value)||0,days=$('payDays').value;let paidBasic=basic;if(days!==''&&Number(days)<30)paidBasic=basic*Math.max(0,Number(days))/30;return {basic:paidBasic,allow,deduct,net:paidBasic+allow-deduct}}
function calculatePayrollPreview(){if(!$('payPreview'))return;const a=payrollAmounts();$('payPreview').textContent='Estimated net pay: '+safeMoney(a.net)}
$('payrollForm').addEventListener('submit',e=>{e.preventDefault();if(currentRole!=='admin')return;const emp=employees.find(x=>x.id===$('payEmployee').value);if(!emp){alert('Please add and select an employee first.');return}const month=$('payMonth').value;if(!month){alert('Select payroll month.');return}if(payrolls.some(x=>x.employeeId===emp.id&&x.month===month)&&!confirm('Payroll already exists for this employee and month. Save another record?'))return;const a=payrollAmounts();if(a.net<0&&!confirm('Net pay is negative. Save anyway?'))return;const item={id:makeId('PAY'),employeeId:emp.id,employeeCode:emp.code,employeeName:emp.name,designation:emp.designation||'',month,basic:a.basic,allowances:a.allow,deductions:a.deduct,net:a.net,paidDays:$('payDays').value||'',paymentDate:$('payDate').value,status:$('payStatus').value,createdAt:new Date().toISOString()};payrolls.unshift(item);if(writeStore(PAYROLL_KEY,payrolls)){renderPayroll();printPayslip(item.id)}});
function renderPayroll(){if(!$('payrollTable'))return;const month=$('payrollSearch')?.value||'';const rows=payrolls.filter(x=>!month||x.month===month);$('payrollTable').innerHTML=rows.length?'<div class="tablewrap"><table><thead><tr><th>Month</th><th>Employee</th><th>Basic Pay</th><th>Allowances</th><th>Deductions</th><th>Net Pay</th><th>Status</th><th>Actions</th></tr></thead><tbody>'+rows.map(x=>`<tr><td>${esc(x.month)}</td><td>${esc(x.employeeName)} (${esc(x.employeeCode)})</td><td>${safeMoney(x.basic)}</td><td>${safeMoney(x.allowances)}</td><td>${safeMoney(x.deductions)}</td><td><strong>${safeMoney(x.net)}</strong></td><td>${esc(x.status)}</td><td><div class="actions"><button class="primary" onclick="printPayslip('${escAttr(x.id)}')">Print Payslip</button><button class="danger" onclick="deletePayroll('${escAttr(x.id)}')">Delete</button></div></td></tr>`).join('')+'</tbody></table></div>':'<div class="empty">No payroll records found for this month.</div>'}
function deletePayroll(id){if(confirm('Delete this payroll record?')){payrolls=payrolls.filter(x=>x.id!==id);writeStore(PAYROLL_KEY,payrolls);renderPayroll()}}
function printPayslip(id){const x=payrolls.find(y=>y.id===id);if(!x)return;const w=window.open('','_blank','width=800,height=900');if(!w){alert('Please allow pop-ups to print the payslip.');return}w.document.write(`<!doctype html><html><head><title>Payslip ${esc(x.employeeCode)} ${esc(x.month)}</title><meta charset="utf-8"><style>body{font-family:Arial,sans-serif;color:#172a43;margin:35px}h1{text-align:center}table{width:100%;border-collapse:collapse;margin-top:20px}td,th{padding:12px;border:1px solid #dfe7f1;text-align:left}.total{font-size:20px;font-weight:bold}.muted{color:#65758b}.sign{display:flex;justify-content:space-between;margin-top:80px}@media print{button{display:none}}</style></head><body><h1><img src="data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACkAAAAcCAIAAABztQG/AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAEXSURBVEhL7ZTZFcQgCEVTlwVZj9XYjMVkUBEw6GiWk/kY358RuazZ9t9psd/XYvcUvLPGbFLGWBfw+oYG7OBtZFmfUMGJGKxPFjf0nQ0wkKQUfPXxoobsBHqiwlqjfnOez/PHs4Y9zwHkvtfSwzg5i8O8vas91/WHuPDOOB8ChznTpz47ADP6sOA0HSkAGjP6xiCETyXeZlOXpQfOCeEN9Cm12AVyXCOClwsO8dLCaXYhqGRaaXK/s05VQLGn0XxuTv+EjmxV16I6JjITdjic+mlPXXaVd9md8idtoKkM83VXNZc+8nJhS2Vp2QjgsNbi0YkG6FmLnqsBin8p7fBglMwgDLydUov9lhYb2/aE0ONI/1nzff8A+xmBwRrjm5MAAAAASUVORK5CYII=" alt="Dos Electronics logo" style="width:48px;height:48px;object-fit:contain;vertical-align:middle;margin-right:10px">Dos Electronics</h1><p style="text-align:center">Salary Payslip — ${esc(x.month)}</p><hr><p><b>Employee:</b> ${esc(x.employeeName)}<br><b>Employee ID:</b> ${esc(x.employeeCode)}<br><b>Designation:</b> ${esc(x.designation||'—')}<br><b>Paid days:</b> ${esc(x.paidDays||'Full month')}<br><b>Payment date:</b> ${esc(x.paymentDate||'—')}</p><table><tr><th>Earnings</th><th>Amount</th></tr><tr><td>Basic salary (adjusted)</td><td>${safeMoney(x.basic)}</td></tr><tr><td>Allowances / incentives</td><td>${safeMoney(x.allowances)}</td></tr><tr><th>Total earnings</th><th>${safeMoney(Number(x.basic)+Number(x.allowances))}</th></tr><tr><td>Deductions</td><td>${safeMoney(x.deductions)}</td></tr><tr class="total"><th>Net salary</th><th>${safeMoney(x.net)}</th></tr></table><p><b>Payment status:</b> ${esc(x.status)}</p><div class="sign"><span>Employee signature: __________________</span><span>Authorised signature: __________________</span></div><p class="muted">Generated by Dos Electronics local office app.</p><button onclick="window.print()">Print / Save as PDF</button><script>window.onload=()=>window.print()<\/script></body></html>`);w.document.close()}
// Ensure modules are refreshed on first app load and are included in the full backup.

$('today').textContent=new Date().toLocaleDateString('en-IN',{day:'2-digit',month:'short',year:'numeric'});if($('dcDate'))$('dcDate').value=todayISO();refreshChallanLaptopOptions();refreshCustomerDropdown();$('dcLaptop')?.addEventListener('change',fillChallanLaptop);refreshDynamicOptions();renderAll();if($('qTaxType'))$('qTaxType').addEventListener('change',renderQuotationTotals);

/* ===== Extracted from original inline script block ===== */

/* =========================================================
   DELIVERY CHALLAN EXTENSION
   Adds Ship To, saved challan register, view, print and delete.
   Keeps the existing login and other app modules unchanged.
   ========================================================= */
(function () {
  'use strict';

  const DC_KEY = 'dosElectronicsDeliveryChallans_v1';
  const $dc = id => document.getElementById(id);

  function readChallans() {
    try {
      const data = JSON.parse(localStorage.getItem(DC_KEY) || '[]');
      return Array.isArray(data) ? data : [];
    } catch (e) {
      return [];
    }
  }

  function saveChallans(data) {
    try {
      localStorage.setItem(DC_KEY, JSON.stringify(data));
      return true;
    } catch (e) {
      alert('Could not save challan. Browser storage may be full.');
      return false;
    }
  }

  function escapeHTML(value) {
    return String(value == null ? '' : value).replace(
      /[&<>"']/g,
      c => ({
        '&': '&amp;',
        '<': '&lt;',
        '>': '&gt;',
        '"': '&quot;',
        "'": '&#39;'
      })[c]
    );
  }

  function currency(value) {
    return Number(value || 0).toLocaleString('en-IN', {
      style: 'currency',
      currency: 'INR',
      maximumFractionDigits: 2
    });
  }

  function addShipToField() {
    if (!$dc('dcShipment') || $dc('dcShipTo')) return;

    const shipmentField = $dc('dcShipment').closest('.field');
    const shipTo = document.createElement('div');

    shipTo.className = 'field';
    shipTo.innerHTML = `
      <label for="dcShipTo">Ship To</label>
      <textarea id="dcShipTo" rows="2"
        placeholder="Delivery address, recipient or destination"></textarea>
    `;

    if (shipmentField && shipmentField.parentNode) {
      shipmentField.insertAdjacentElement('afterend', shipTo);
    }
  }

  function addChallanTable() {
    if ($dc('createdChallanTable')) return;

    const section = $dc('challan');
    if (!section) return;

    const panel = document.createElement('div');
    panel.className = 'panel';
    panel.innerHTML = `
      <div class="panelhead">
        <h2>Created Delivery Challans</h2>
        <div class="tools">
          <input id="dcTableSearch"
            placeholder="Search DC number, customer, Ship To..."
            aria-label="Search delivery challans">
          <button type="button" class="green"
            onclick="exportDeliveryChallans()">Export Challans CSV</button>
        </div>
      </div>
      <div id="createdChallanTable"></div>
      <p class="note">
        Created challans are saved in this browser. Download regular
        backups if you need to transfer records to another computer.
      </p>
    `;

    section.appendChild(panel);

    $dc('dcTableSearch').addEventListener('input', renderChallanTable);
  }

  function getFormData() {
    const customerId = $dc('dcCustomer').value;
    const customer = (customers || []).find(c => c.id === customerId);

    const quantity = Math.max(1, Number($dc('dcQty').value) || 1);
    const rate = Math.max(0, Number($dc('dcRate').value) || 0);

    return {
      id: 'DCREC-' + Date.now() + '-' +
        Math.random().toString(36).slice(2, 7),
      number: $dc('dcNumber').value.trim(),
      date: $dc('dcDate').value,
      customerId: customerId,
      customer: customer ? customer.name : '',
      address: customer ? (customer.address || '') : '',
      shipTo: $dc('dcShipTo').value.trim(),
      laptopId: $dc('dcLaptop').value,
      description: $dc('dcDescription').value.trim(),
      serial: $dc('dcSerial').value.trim(),
      status: $dc('dcStatus').value.trim(),
      shipment: $dc('dcShipment').value.trim(),
      quantity: quantity,
      rate: rate,
      amount: quantity * rate,
      terms: $dc('dcTerms').value,
      createdAt: new Date().toISOString()
    };
  }

  function renderChallanTable() {
    const host = $dc('createdChallanTable');
    if (!host) return;

    const query = ($dc('dcTableSearch')?.value || '')
      .trim().toLowerCase();

    const records = readChallans().filter(x =>
      [
        x.number, x.date, x.customer, x.shipTo,
        x.shipment, x.serial, x.description
      ].join(' ').toLowerCase().includes(query)
    );

    if (!records.length) {
      host.innerHTML =
        '<div class="empty">No delivery challans created yet.</div>';
      return;
    }

    host.innerHTML = `
      <div class="tablewrap">
        <table>
          <thead>
            <tr>
              <th>DC Number</th>
              <th>Date</th>
              <th>Customer</th>
              <th>Ship To</th>
              <th>Shipment Details</th>
              <th>Item</th>
              <th>Quantity</th>
              <th>Amount</th>
              <th>Actions</th>
            </tr>
          </thead>
          <tbody>
            ${records.map(x => `
              <tr>
                <td><strong>${escapeHTML(x.number)}</strong></td>
                <td>${escapeHTML(x.date)}</td>
                <td>${escapeHTML(x.customer)}</td>
                <td style="white-space:normal;min-width:180px">
                  ${escapeHTML(x.shipTo || '—')}
                </td>
                <td>${escapeHTML(x.shipment || '—')}</td>
                <td style="white-space:normal;min-width:150px">
                  ${escapeHTML(x.description || 'Laptop / Computer')}
                  ${x.serial ? '<br>S/N: ' + escapeHTML(x.serial) : ''}
                </td>
                <td>${escapeHTML(x.quantity)}</td>
                <td>${currency(x.amount)}</td>
                <td>
                  <div class="actions">
                    <button type="button" class="light"
                      onclick="viewDeliveryChallan('${escapeHTML(x.id)}')">
                      View
                    </button>
                    <button type="button" class="primary"
                      onclick="reprintDeliveryChallan('${escapeHTML(x.id)}')">
                      Print
                    </button>
                    <button type="button" class="danger"
                      onclick="deleteDeliveryChallan('${escapeHTML(x.id)}')">
                      Delete
                    </button>
                  </div>
                </td>
              </tr>
            `).join('')}
          </tbody>
        </table>
      </div>
    `;
  }

  // Save the challan and update inventory exactly once. A selected physical laptop
  // must be in stock, and each serial-numbered laptop is dispatched individually.
  const originalPrint = window.printDeliveryChallan;
  window.printDeliveryChallan = function () {
    if (typeof originalPrint !== 'function') {
      alert('The original challan print function was not found.');
      return;
    }
    const number = $dc('dcNumber').value.trim();
    const date = $dc('dcDate').value;
    const customerId = $dc('dcCustomer').value;
    const customer = (customers || []).find(c => c.id === customerId);
    const address = customer && (customer.address || '').trim();
    const laptopId = $dc('dcLaptop').value;
    const laptop = (laptops || []).find(x => x.id === laptopId);
    const quantity = Math.max(1, Number($dc('dcQty').value) || 1);
    if (!number || !date || !customer) {
      alert('Please enter DC number and date, and select a customer from Customer Management.');
      return;
    }
    if (!address) {
      alert('The selected customer has no saved address. Please update the address in Customer Management.');
      return;
    }
    if (!laptopId || !laptop) {
      alert('Please select the physical laptop from the Laptop / Item dropdown so inventory can be updated.');
      return;
    }
    if (quantity !== 1) {
      alert('This challan is linked to one serial-numbered laptop. Set Quantity to 1. Create a separate challan line/record for each laptop serial number.');
      return;
    }
    const records = readChallans();
    const existing = records.find(x => String(x.number || '').toLowerCase() === number.toLowerCase());
    if (existing && !confirm('This DC number already exists. Update the saved challan with the current details?')) return;
    if (existing && existing.stockMovement && existing.stockMovement.applied && existing.stockMovement.laptopId === laptopId) {
      // Editing the same challan/laptop changes its details only; do not deduct twice.
      const record = getFormData();
      record.id = existing.id;
      record.createdAt = existing.createdAt;
      record.status = 'Dispatched';
      record.stockMovement = existing.stockMovement;
      const sameLaptop = laptops.find(x => x.id === laptopId);
      if (sameLaptop && sameLaptop.lastDeliveryChallanId === existing.id) {
        sameLaptop.status = 'Dispatched';
        sameLaptop.holder = customer.name || record.shipTo || 'Delivery Challan';
        sameLaptop.movementDate = date;
        if (!saveData()) return;
      }
      const updated = records.map(x => x.id === existing.id ? record : x);
      if (!saveChallans(updated)) return;
      renderChallanTable();
      $dc('dcStatus').value = 'Dispatched';
      originalPrint();
      return;
    }

    const oldLaptops = laptops.map(x => ({...x}));
    // If this challan is being changed to a different laptop, safely reverse its previous movement.
    if (existing && existing.stockMovement && existing.stockMovement.applied) {
      const oldItem = laptops.find(x => x.id === existing.stockMovement.laptopId);
      if (!oldItem || !['Dispatched','Issued'].includes(oldItem.status) || oldItem.lastDeliveryChallanId !== existing.id) {
        alert('This challan’s original laptop status has changed since dispatch. Review its inventory record before editing this challan.');
        return;
      }
      Object.assign(oldItem, {
        status: existing.stockMovement.previousStatus || 'In Stock',
        holder: existing.stockMovement.previousHolder || '',
        movementDate: existing.stockMovement.previousMovementDate || '',
        sellingPrice: existing.stockMovement.previousSellingPrice ?? '',
        lastDeliveryChallanId: ''
      });
    }
    const target = laptops.find(x => x.id === laptopId);
    if (!target || target.status !== 'In Stock') {
      alert('This laptop is not currently In Stock. Select an available laptop. Inventory has not been changed.');
      laptops = oldLaptops;
      return;
    }

    const record = getFormData();
    if (existing) {
      record.id = existing.id;
      record.createdAt = existing.createdAt;
    }
    record.status = 'Dispatched';
    record.stockMovement = {
      applied: true,
      laptopId: target.id,
      previousStatus: target.status,
      previousHolder: target.holder || '',
      previousMovementDate: target.movementDate || '',
      previousSellingPrice: target.sellingPrice ?? ''
    };
    target.status = 'Dispatched';
    target.holder = customer.name || record.shipTo || 'Delivery Challan';
    target.movementDate = date;
    target.lastDeliveryChallanId = record.id;

    if (!saveData()) {
      laptops = oldLaptops;
      try { localStorage.setItem(KEY, JSON.stringify(laptops)); } catch (e) {}
      return;
    }
    const updated = existing
      ? records.map(x => x.id === existing.id ? record : x)
      : [record, ...records];
    if (!saveChallans(updated)) {
      laptops = oldLaptops;
      try { localStorage.setItem(KEY, JSON.stringify(laptops)); renderAll(); } catch (e) {}
      return;
    }
    renderChallanTable();
    refreshChallanLaptopOptions();
    $dc('dcLaptop').value = laptopId;
    $dc('dcStatus').value = 'Dispatched';
    originalPrint();
    alert('Delivery challan saved. Inventory updated: ' + target.serial + ' is now Dispatched and no longer counted as available stock.');
  };

  window.viewDeliveryChallan = function (id) {
    const x = readChallans().find(r => r.id === id);
    if (!x) {
      alert('Challan record not found.');
      return;
    }

    alert(
      'DELIVERY CHALLAN DETAILS\n\n' +
      'DC Number: ' + x.number + '\n' +
      'Date: ' + x.date + '\n' +
      'Customer: ' + x.customer + '\n' +
      'Customer Address: ' + x.address + '\n' +
      'Ship To: ' + (x.shipTo || '—') + '\n' +
      'Shipment: ' + (x.shipment || '—') + '\n' +
      'Item: ' + (x.description || 'Laptop / Computer') + '\n' +
      'Serial Number: ' + (x.serial || '—') + '\n' +
      'Status: ' + (x.status || '—') + '\n' +
      'Quantity: ' + x.quantity + '\n' +
      'Rate: ' + currency(x.rate) + '\n' +
      'Amount: ' + currency(x.amount)
    );
  };

  window.reprintDeliveryChallan = function (id) {
    const x = readChallans().find(r => r.id === id);
    if (!x) {
      alert('Challan record not found.');
      return;
    }

    // Restore the saved values into the existing form, then use its
    // original print layout. Do not create a new saved challan.
    $dc('dcNumber').value = x.number || '';
    $dc('dcDate').value = x.date || '';
    $dc('dcCustomer').value = x.customerId || '';
    if (typeof fillChallanCustomer === 'function') {
      fillChallanCustomer();
    }
    $dc('dcShipTo').value = x.shipTo || '';
    $dc('dcLaptop').value = x.laptopId || '';

    if (typeof fillChallanLaptop === 'function') {
      fillChallanLaptop();
    }

    $dc('dcDescription').value = x.description || '';
    $dc('dcSerial').value = x.serial || '';
    $dc('dcStatus').value = x.status || '';
    $dc('dcShipment').value = x.shipment || '';
    $dc('dcQty').value = x.quantity || 1;
    $dc('dcRate').value = x.rate || 0;
    $dc('dcTerms').value = x.terms || '';

    if (typeof originalPrint === 'function') originalPrint();
  };

  window.deleteDeliveryChallan = function (id) {
    const x = readChallans().find(r => r.id === id);
    if (!x) return;

    if (!confirm('Delete delivery challan ' + x.number + '?')) return;

    const remaining = readChallans().filter(r => r.id !== id);
    if (x.stockMovement && x.stockMovement.applied) {
      const laptop = laptops.find(y => y.id === x.stockMovement.laptopId);
      if (laptop && ['Dispatched','Issued'].includes(laptop.status) && laptop.lastDeliveryChallanId === x.id) {
        const previous = {...laptop};
        Object.assign(laptop, {
          status: x.stockMovement.previousStatus || 'In Stock',
          holder: x.stockMovement.previousHolder || '',
          movementDate: x.stockMovement.previousMovementDate || '',
          sellingPrice: x.stockMovement.previousSellingPrice ?? '',
          lastDeliveryChallanId: ''
        });
        if (!saveData()) { Object.assign(laptop, previous); return; }
      } else if (!confirm('This laptop’s status has changed since the challan was saved. Delete the challan without automatically restoring stock?')) {
        return;
      }
    }
    if (saveChallans(remaining)) { renderChallanTable(); refreshChallanLaptopOptions(); }
  };

  window.exportDeliveryChallans = function () {
    const records = readChallans();
    if (!records.length) {
      alert('There are no delivery challans to export.');
      return;
    }

    const columns = [
      ['DC Number', 'number'],
      ['Date', 'date'],
      ['Customer', 'customer'],
      ['Customer Address', 'address'],
      ['Ship To', 'shipTo'],
      ['Shipment Details', 'shipment'],
      ['Item Description', 'description'],
      ['Serial Number', 'serial'],
      ['Status', 'status'],
      ['Quantity', 'quantity'],
      ['Rate', 'rate'],
      ['Amount', 'amount']
    ];

    const cell = v => '"' +
      String(v == null ? '' : v).replace(/"/g, '""') + '"';

    const csv = [
      columns.map(c => cell(c[0])).join(','),
      ...records.map(r => columns.map(c => cell(r[c[1]])).join(','))
    ].join('\r\n');

    const blob = new Blob(['\ufeff', csv], {
      type: 'text/csv;charset=utf-8'
    });

    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'dos-electronics-delivery-challans.csv';
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  };

  // Extend the existing reset without changing its original behaviour.
  const originalReset = window.resetDeliveryChallan;
  window.resetDeliveryChallan = function () {
    if (typeof originalReset === 'function') originalReset();
    if ($dc('dcShipTo')) $dc('dcShipTo').value = '';
  };

  function initialize() {
    addShipToField();
    addChallanTable();
    renderChallanTable();
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', initialize);
  } else {
    initialize();
  }
})();

/* QUOTATION MODULE — added while retaining the existing application */
const QUOTE_KEY='dosElectronicsQuotations_v1';
const INVOICE_KEY='dosElectronicsInvoices_v1';
let invoices=readStore(INVOICE_KEY,[]), invoiceItems=[];
let quotations=readStore(QUOTE_KEY,[]), quotationItems=[];
function quotationNextNumber(){let max=0;quotations.forEach(q=>{const m=String(q.number||'').match(/(\d+)$/);if(m)max=Math.max(max,Number(m[1]))});return 'DE/QTN/'+String(max+1).padStart(4,'0')}
function refreshQuotationCustomers(){const el=$('qCustomer');if(!el)return;const old=el.value;el.innerHTML='<option value="">Select customer</option>'+customers.slice().sort((a,b)=>String(a.name).localeCompare(String(b.name))).map(c=>`<option value="${escAttr(c.id)}">${esc(c.name)}</option>`).join('');if(customers.some(c=>c.id===old))el.value=old}
function resetQuotation(){if(!$('qNumber'))return;$('qNumber').value=quotationNextNumber();$('qDate').value=todayISO();$('qCustomer').value='';$('qTaxType').value='intra';if($('qTemplate'))$('qTemplate').value='corporate-blue';$('qNotes').value='Looking forward to your business.';$('qTerms').value='Warranty: Based on manufacturer\nPayment: 100% against delivery\nDelivery: Subject to availability';quotationItems=[{description:'',qty:1,rate:0}];refreshQuotationCustomers();renderQuotationItems()}
function addQuotationItem(){quotationItems.push({description:'',qty:1,rate:0});renderQuotationItems()}
function updateQuotationItem(i,k,v){if(!quotationItems[i])return;quotationItems[i][k]=k==='description'?v:Math.max(0,Number(v)||0);renderQuotationItems(i)}
function removeQuotationItem(i){quotationItems.splice(i,1);if(!quotationItems.length)quotationItems.push({description:'',qty:1,rate:0});renderQuotationItems()}
function quoteAmounts(){const subtotal=quotationItems.reduce((n,x)=>n+Math.max(0,Number(x.qty)||0)*Math.max(0,Number(x.rate)||0),0),type=$('qTaxType')?.value||'intra',tax=type==='none'?0:subtotal*.18;return {subtotal,cgst:type==='intra'?tax/2:0,sgst:type==='intra'?tax/2:0,igst:type==='inter'?tax:0,total:subtotal+tax}}
function renderQuotationItems(){const host=$('qItems');if(!host)return;host.innerHTML='<div class="tablewrap"><table><thead><tr><th>Sl No.</th><th>Item &amp; Description</th><th>Qty</th><th>Unit Price (₹)</th><th>Amount (₹)</th><th>Action</th></tr></thead><tbody>'+quotationItems.map((x,i)=>`<tr><td>${i+1}</td><td><input aria-label="Item description" value="${escAttr(x.description)}" oninput="updateQuotationItem(${i},'description',this.value)"></td><td><input type="number" min="1" step="1" value="${Number(x.qty)||1}" oninput="updateQuotationItem(${i},'qty',this.value)"></td><td><input type="number" min="0" step=".01" value="${Number(x.rate)||0}" oninput="updateQuotationItem(${i},'rate',this.value)"></td><td>${money((Number(x.qty)||0)*(Number(x.rate)||0))}</td><td><button type="button" class="danger" onclick="removeQuotationItem(${i})">Remove</button></td></tr>`).join('')+'</tbody></table></div>';renderQuotationTotals()}
function renderQuotationTotals(){const el=$('qTotals');if(!el)return;const a=quoteAmounts();el.innerHTML=`<div style="max-width:380px;margin-left:auto"><p>Sub Total: <b>${money(a.subtotal)}</b></p><p>CGST: <b>${money(a.cgst)}</b></p><p>SGST: <b>${money(a.sgst)}</b></p><p>IGST: <b>${money(a.igst)}</b></p><hr><h2>Total: ${money(a.total)}</h2><p><b>Total in Words:</b> Indian Rupees ${esc(numberToWords(Math.round(a.total)))} Only</p></div>`}
function saveQuotation(){if(currentRole!=='admin'){alert('Only an admin can save quotations.');return}const c=customers.find(x=>x.id===$('qCustomer').value);if(!c){alert('Please select a customer from Customer Management.');return}if(!quotationItems.some(x=>x.description.trim()&&Number(x.qty)>0)){alert('Add at least one item with description and quantity.');return}const number=$('qNumber').value||quotationNextNumber();if(quotations.some(q=>q.number===number)){alert('This quotation number already exists. Click New Quotation.');return}const q={id:makeId('QTN'),number,date:$('qDate').value||todayISO(),customerId:c.id,customerName:c.name,customerAddress:c.address||'',customerGSTIN:c.gstin||'',taxType:$('qTaxType').value,template:$('qTemplate')?.value||'corporate-blue',items:quotationItems.map(x=>({description:x.description.trim(),qty:Number(x.qty)||0,rate:Number(x.rate)||0})),notes:$('qNotes').value.trim(),terms:$('qTerms').value.trim(),amounts:quoteAmounts(),createdAt:new Date().toISOString()};quotations.unshift(q);if(!writeStore(QUOTE_KEY,quotations)){quotations.shift();return}renderQuotationRegister();alert('Quotation saved successfully.');resetQuotation()}
function renderQuotationRegister(){const host=$('qRegister');if(!host)return;const term=($('qSearch')?.value||'').trim().toLowerCase(),list=quotations.filter(q=>[q.number,q.customerName,q.date].join(' ').toLowerCase().includes(term));host.innerHTML=list.length?'<div class="tablewrap"><table><thead><tr><th>Quotation No.</th><th>Date</th><th>Customer</th><th>Total</th><th>Actions</th></tr></thead><tbody>'+list.map(q=>`<tr><td>${esc(q.number)}</td><td>${esc(q.date)}</td><td>${esc(q.customerName)}</td><td>${money(q.amounts?.total||0)}</td><td><div class="actions"><button type="button" class="light" onclick="printSavedQuotation('${escAttr(q.id)}')">Print</button><button type="button" class="danger" onclick="deleteQuotation('${escAttr(q.id)}')">Delete</button></div></td></tr>`).join('')+'</tbody></table></div>':'<div class="empty">No saved quotations yet.</div>'}
function deleteQuotation(id){if(currentRole!=='admin'||!confirm('Delete this quotation?'))return;const old=quotations;quotations=quotations.filter(q=>q.id!==id);if(writeStore(QUOTE_KEY,quotations))renderQuotationRegister();else quotations=old}
function printQuotation(){const c=customers.find(x=>x.id===$('qCustomer').value);if(!c){alert('Select a customer first.');return}printQuotationRecord({number:$('qNumber').value||quotationNextNumber(),date:$('qDate').value||todayISO(),customerName:c.name,customerAddress:c.address||'',customerGSTIN:c.gstin||'',template:$('qTemplate')?.value||'corporate-blue',items:quotationItems,notes:$('qNotes').value,terms:$('qTerms').value,amounts:quoteAmounts()})}
function printSavedQuotation(id){const q=quotations.find(x=>x.id===id);if(q)printQuotationRecord(q)}
function printQuotationRecord(q){
 const w=window.open('','_blank','width=1000,height=800');if(!w){alert('Please allow pop-ups to preview the quotation.');return}
 const a=q.amounts||{subtotal:0,cgst:0,sgst:0,igst:0,total:0},fmt=n=>new Intl.NumberFormat('en-IN',{minimumFractionDigits:2,maximumFractionDigits:2}).format(Number(n)||0),dt=q.date?new Date(q.date+'T00:00:00').toLocaleDateString('en-GB'):'';
 const styles={
 'corporate-blue':{name:'Corporate Blue',accent:'#1769e8',dark:'#172a43',soft:'#eaf2ff',font:'Arial, sans-serif',border:'#c9d8ef'},
 'minimal-white':{name:'Minimal White',accent:'#333333',dark:'#111111',soft:'#f5f5f5',font:'Arial, sans-serif',border:'#dddddd'},
 'premium-gold':{name:'Premium Black & Gold',accent:'#b58a35',dark:'#171717',soft:'#f7f0df',font:'Georgia, serif',border:'#c9a85b'},
 'executive-navy':{name:'Executive Navy',accent:'#263f66',dark:'#10233f',soft:'#e9eef5',font:'Georgia, serif',border:'#b9c7d8'},
 'modern-green':{name:'Modern Green',accent:'#18845b',dark:'#124b39',soft:'#e8f5ef',font:'Arial, sans-serif',border:'#b8ddca'},
 'grey-orange':{name:'Grey & Orange',accent:'#e47725',dark:'#34383d',soft:'#f4eee8',font:'Arial, sans-serif',border:'#d6c8bb'},
 'elegant-purple':{name:'Elegant Purple',accent:'#7651a8',dark:'#392653',soft:'#f1ebf8',font:'Georgia, serif',border:'#d4c5e5'},
 'modern-red':{name:'Modern Red',accent:'#c43b43',dark:'#4a2025',soft:'#faeeee',font:'Arial, sans-serif',border:'#e5c1c4'},
 'product-focus':{name:'Product Focus',accent:'#087e8b',dark:'#123b45',soft:'#e7f4f5',font:'Arial, sans-serif',border:'#b9dadd'},
 'professional':{name:'Premium Professional',accent:'#526477',dark:'#253444',soft:'#edf1f4',font:'Arial, sans-serif',border:'#cbd3da'}
 };
 const templateKey=styles[q.template]?q.template:'corporate-blue';
 const t=styles[templateKey];
 const rows=(q.items||[]).map((x,i)=>`<tr><td>${i+1}</td><td>${esc(x.description)}</td><td class="right">${Number(x.qty)||0}</td><td class="right">₹${fmt(x.rate)}</td><td class="right">₹${fmt((Number(x.qty)||0)*(Number(x.rate)||0))}</td></tr>`).join('');
 w.document.write(`<!doctype html><html><head><meta charset="utf-8"><title>Quotation ${esc(q.number)}</title><style>
 *{box-sizing:border-box}body{font:12px ${t.font};color:#20252b;background:#f1f3f6;margin:0;padding:20px}.toolbar{max-width:800px;margin:0 auto 14px;display:flex;justify-content:flex-end;gap:8px}.toolbar button{border:0;border-radius:5px;background:${t.accent};color:#fff;padding:10px 18px;font-weight:700;cursor:pointer}.toolbar .close{background:#59636e}.page{width:800px;max-width:100%;margin:0 auto;background:#fff;border:1px solid ${t.border};padding:34px;box-shadow:0 4px 22px #00000012;border-top:9px solid ${t.accent}}.head{display:flex;justify-content:space-between;align-items:flex-start;gap:20px}.brand{display:flex;gap:12px;align-items:center;color:${t.dark};font-size:21px}.logo{width:50px;height:50px;object-fit:contain}.company{line-height:1.6;color:#59616b;margin:8px 0}.doc{text-align:right;min-width:190px}.doc h1{margin:0;color:${t.accent};font-size:30px;letter-spacing:1px}.docno{display:inline-block;background:${t.soft};color:${t.dark};padding:7px 12px;margin-top:8px;font-weight:bold}.rule{height:3px;background:${t.accent};margin:20px 0}.customer{background:${t.soft};padding:14px 16px;border-left:4px solid ${t.accent};line-height:1.7}.customer b{color:${t.dark}}table{width:100%;border-collapse:collapse;margin-top:20px}th,td{border:1px solid ${t.border};padding:10px 8px;text-align:left}th{background:${t.dark};color:#fff;font-size:11px;text-transform:uppercase;letter-spacing:.4px}.right{text-align:right}.totals{width:48%;margin-left:auto}.totals td{padding:8px}.totals tr:last-child th{background:${t.accent};font-size:15px}.words{font-weight:600;color:${t.dark};margin-top:16px}.notes{margin-top:22px;padding:14px;background:${t.soft};line-height:1.65;white-space:pre-line}.sign{text-align:right;margin-top:48px;color:${t.dark};font-weight:bold}.sign span{display:block;border-top:1px solid ${t.border};width:190px;margin:38px 0 0 auto;padding-top:8px}.foot{margin-top:25px;padding-top:10px;border-top:1px solid ${t.border};text-align:center;color:#727b84;font-size:10px}
 /* Each quotation template has its own visible layout treatment, not only a different accent colour. */
 body.design-minimal-white .page{border:0;border-top:2px solid #222;box-shadow:none;padding:48px}
 body.design-minimal-white .brand{font-size:25px;letter-spacing:1px}
 body.design-minimal-white .doc h1{font-size:24px;letter-spacing:4px}
 body.design-minimal-white .customer{background:#fff;border-left:0;border-top:1px solid #aaa;border-bottom:1px solid #aaa;padding:18px 0}
 body.design-minimal-white th{background:#fff;color:#222;border-left:0;border-right:0;border-top:2px solid #222;border-bottom:2px solid #222}
 body.design-premium-gold .page{border:5px double #b58a35;padding:30px}
 body.design-premium-gold .head{background:#171717;color:#fff;margin:-30px -30px 22px;padding:26px 30px}
 body.design-premium-gold .brand,body.design-premium-gold .company{color:#fff}
 body.design-premium-gold .doc h1{color:#d7b765}
 body.design-premium-gold .customer{background:#171717;color:#fff;border-left:5px solid #d7b765}
 body.design-premium-gold .customer b,body.design-premium-gold .customer strong{color:#f2d995}
 body.design-executive-navy .page{border:0;padding:0 34px 34px}
 body.design-executive-navy .head{background:#10233f;color:#fff;margin:0 -34px 22px;padding:30px 34px}
 body.design-executive-navy .brand,body.design-executive-navy .company{color:#fff}
 body.design-executive-navy .doc h1{color:#fff}
 body.design-executive-navy .doc p,body.design-executive-navy .doc small{color:#e5edf7}
 body.design-executive-navy .customer{border-left:0;border-top:3px solid #263f66}
 body.design-modern-green .page{border-left:12px solid #18845b;border-top:0}
 body.design-modern-green .brand{color:#124b39}
 body.design-modern-green .customer{border-left:7px solid #18845b;border-radius:0 12px 12px 0}
 body.design-grey-orange .page{border:1px solid #c9cdd1;border-top:0}
 body.design-grey-orange .head{border-bottom:8px solid #e47725;padding-bottom:18px}
 body.design-grey-orange .docno{border-radius:0 12px 0 12px}
 body.design-grey-orange th{background:#34383d;border-bottom:4px solid #e47725}
 body.design-elegant-purple .page{border:2px solid #7651a8;border-radius:18px;padding:38px}
 body.design-elegant-purple .head{padding-bottom:20px;border-bottom:1px solid #d4c5e5}
 body.design-elegant-purple .doc h1{font-family:Georgia,serif;font-style:italic}
 body.design-elegant-purple .customer{border-left:0;border-radius:14px;background:#f1ebf8}
 body.design-modern-red .page{border:0;border-top:14px solid #c43b43}
 body.design-modern-red .doc h1{font-weight:900;text-transform:uppercase}
 body.design-modern-red .customer{background:#fff;border:2px solid #e5c1c4;border-left:8px solid #c43b43}
 body.design-modern-red th{background:#4a2025}
 body.design-product-focus .page{padding:24px;border:1px solid #b9dadd}
 body.design-product-focus .head{background:#e7f4f5;padding:22px;margin:-24px -24px 22px}
 body.design-product-focus .doc h1{font-size:25px}
 body.design-product-focus table:not(.totals){border-collapse:separate;border-spacing:0 7px}
 body.design-product-focus table:not(.totals) td{background:#f5fbfb;border-top:1px solid #b9dadd;border-bottom:1px solid #b9dadd}
 body.design-product-focus table:not(.totals) td:first-child{border-left:4px solid #087e8b}
 body.design-professional .page{border:1px solid #cbd3da;border-top:7px solid #526477;padding:40px}
 body.design-professional .head{align-items:center;padding-bottom:18px;border-bottom:2px solid #526477}
 body.design-professional .docno{background:#253444;color:#fff}
 body.design-professional .customer{background:#edf1f4;border-left:0;border-radius:6px}
 @media print{body{background:#fff;padding:0}.toolbar{display:none}.page{width:100%;margin:0;border:0;border-top:9px solid ${t.accent};box-shadow:none;padding:12px}@page{size:A4;margin:12mm}}
 </style></head><body class="design-${templateKey}"><div class="toolbar"><button class="close" onclick="window.close()">Close Preview</button><button onclick="window.print()">Print / Save as PDF</button></div><main class="page"><div class="head"><div><div class="brand"><img class="logo" src="data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACkAAAAcCAIAAABztQG/AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAEXSURBVEhL7ZTZFcQgCEVTlwVZj9XYjMVkUBEw6GiWk/kY358RuazZ9t9psd/XYvcUvLPGbFLGWBfw+oYG7OBtZFmfUMGJGKxPFjf0nQ0wkKQUfPXxoobsBHqiwlqjfnOez/PHs4Y9zwHkvtfSwzg5i8O8vas91/WHuPDOOB8ChznTpz47ADP6sOA0HSkAGjP6xiCETyXeZlOXpQfOCeEN9Cm12AVyXCOClwsO8dLCaXYhqGRaaXK/s05VQLGn0XxuTv+EjmxV16I6JjITdjic+mlPXXaVd9md8idtoKkM83VXNZc+8nJhS2Vp2QjgsNbi0YkG6FmLnqsBin8p7fBglMwgDLydUov9lhYb2/aE0ONI/1nzff8A+xmBwRrjm5MAAAAASUVORK5CYII=" alt="Dos Electronics logo"><b>Dos Electronics</b></div><div class="company">#874/1, 19th Main, Banashankari II Stage<br>Bangalore, Karnataka 560070<br>GSTIN 29ABPPC7860A1ZM</div></div><div class="doc"><h1>QUOTATION</h1><div class="docno">${esc(q.number)}</div><p>Date: <b>${esc(dt)}</b></p><small>Design: ${t.name}</small></div></div><div class="rule"></div><section class="customer"><b>QUOTATION FOR</b><br><strong>${esc(q.customerName)}</strong><br>${esc(q.customerAddress||'')}<br>GSTIN: ${esc(q.customerGSTIN||'—')}</section><table><thead><tr><th>Sl No.</th><th>Item &amp; Description</th><th class="right">Qty</th><th class="right">Unit Price</th><th class="right">Amount</th></tr></thead><tbody>${rows}</tbody></table><table class="totals"><tr><td>Sub Total</td><td class="right">₹${fmt(a.subtotal)}</td></tr><tr><td>CGST</td><td class="right">₹${fmt(a.cgst)}</td></tr><tr><td>SGST</td><td class="right">₹${fmt(a.sgst)}</td></tr><tr><td>IGST</td><td class="right">₹${fmt(a.igst)}</td></tr><tr><th>Total</th><th class="right">₹${fmt(a.total)}</th></tr></table><p class="words">Total in Words: Indian Rupees ${esc(numberToWords(Math.round(a.total)))} Only</p><div class="notes"><b>Notes</b><br>${esc(q.notes||'Looking forward to your business.')}<br><br><b>Terms &amp; Conditions</b><br>${esc(q.terms||'')}</div><div class="sign"><span>Authorized Signature</span></div><div class="foot">Thank you for choosing Dos Electronics</div></main></body></html>`);w.document.close();
}
function initQuotationPage(){refreshQuotationCustomers();resetQuotation();renderQuotationRegister()}
if(document.readyState==='loading'){document.addEventListener('DOMContentLoaded',initQuotationPage)}else{initQuotationPage()}

/* ===== Extracted from original inline script block ===== */

/* REPLACEMENT MANAGEMENT — records both the outgoing laptop and the actual incoming unit. */
const REPLACEMENT_KEY = 'dosElectronicsReplacements_v1';
let replacements = readStore(REPLACEMENT_KEY, []);
function replacementEsc(v){return esc(v == null ? '' : v)}
function nextReplacementRef(){let n=0;replacements.forEach(x=>{const m=String(x.reference||'').match(/(\d+)$/);if(m)n=Math.max(n,Number(m[1]))});return 'REP-'+new Date().getFullYear()+'-'+String(n+1).padStart(4,'0')}
function refreshReplacementSerials(selected=''){
  const el=$('repOldSerial');if(!el)return;const old=el.value||selected;
  el.innerHTML='<option value="">Select old laptop</option>'+laptops.filter(x=>['In Stock','Repair','Dent','Replacement'].includes(x.status)).slice().sort((a,b)=>String(a.serial).localeCompare(String(b.serial))).map(x=>`<option value="${escAttr(x.serial)}">${esc(x.serial)} — ${esc(x.brand)} ${esc(x.model)} (${esc(x.status)})</option>`).join('');
  if(laptops.some(x=>x.serial===old))el.value=old;
  fillReplacementOldSummary();
}
function fillReplacementOldSummary(){const serial=$('repOldSerial')?.value,x=laptops.find(y=>y.serial===serial),host=$('repOldSummary');if(!host)return;host.innerHTML=x?`<strong>Old laptop:</strong> ${esc(x.brand)} ${esc(x.model)} · Serial ${esc(x.serial)} · Current status: ${statusPill(x.status)}<br><strong>Specifications:</strong> ${esc(x.specs||'Not specified')}`:'Select the old laptop serial number to see its current details.'}
function resetReplacementForm(){const f=$('replacementForm');if(!f)return;f.reset();$('replacementEditId').value='';$('replacementFormTitle').textContent='Record Replacement';$('repReference').value=nextReplacementRef();$('repDateSent').value=todayISO();$('repDateReceived').value='';$('repCondition').value='New';$('repStatus').value='Pending';$('repOldSerial').disabled=false;refreshReplacementSerials();}
function renderReplacementModule(){if(!$('replacementTable'))return;refreshReplacementSerials($('repOldSerial')?.value||'');renderReplacementTable();}
function renderReplacementTable(){const host=$('replacementTable');if(!host)return;const q=($('repSearch')?.value||'').trim().toLowerCase();const rows=replacements.filter(x=>[x.reference,x.supplier,x.oldSerial,x.oldModel,x.newSerial,x.newBrand,x.newModel,x.invoice,x.status,x.notes].join(' ').toLowerCase().includes(q));if(!rows.length){host.innerHTML='<div class="empty">No replacement records yet. Create a replacement entry above.</div>';return;}host.innerHTML='<div class="tablewrap"><table><thead><tr><th>Reference</th><th>Date Sent</th><th>Supplier</th><th>Old Laptop Sent</th><th>Replacement Received</th><th>Date Received</th><th>Status</th><th>Actions</th></tr></thead><tbody>'+rows.map(x=>`<tr><td><strong>${esc(x.reference)}</strong></td><td>${esc(x.dateSent||'—')}</td><td>${esc(x.supplier||'—')}</td><td>${esc(x.oldSerial||'—')}<br>${esc(x.oldModel||'')}</td><td>${x.newSerial?esc(x.newSerial)+'<br>'+esc([x.newBrand,x.newModel].filter(Boolean).join(' ')):'—'}</td><td>${esc(x.dateReceived||'—')}</td><td>${statusPill(x.status)}</td><td><div class="actions">${x.status!=='Received'?`<button type="button" class="light" onclick="editReplacement('${escAttr(x.id)}')">Update</button>`:'<span class="note">Received</span>'}<button type="button" class="danger" onclick="deleteReplacement('${escAttr(x.id)}')">Delete</button></div></td></tr>`).join('')+'</tbody></table></div>'}
$('repOldSerial')?.addEventListener('change',fillReplacementOldSummary);
$('replacementForm')?.addEventListener('submit',e=>{
  e.preventDefault();if(currentRole!=='admin'){alert('Only an admin can save replacement records.');return;}
  const id=$('replacementEditId').value,existing=replacements.find(x=>x.id===id),reference=$('repReference').value.trim(),supplier=$('repSupplier').value.trim(),oldSerial=$('repOldSerial').value,dateSent=$('repDateSent').value,status=$('repStatus').value;
  if(!reference||!supplier||!oldSerial||!dateSent){alert('Enter reference number, supplier, old laptop serial and date sent.');return;}
  if(replacements.some(x=>String(x.reference).toLowerCase()===reference.toLowerCase()&&x.id!==id)){alert('Replacement reference number already exists.');return;}
  if(existing&&existing.oldSerial!==oldSerial){alert('The old laptop serial cannot be changed when updating an existing replacement.');return;}
  if(existing&&existing.status==='Received'){alert('This replacement has already been received. Create a new reference for any further correction; the received stock record will not be duplicated.');return;}
  const oldLaptop=laptops.find(x=>x.serial===oldSerial);if(!oldLaptop){alert('Old laptop record not found.');return;}
  if(!existing&&!['In Stock','Repair','Dent'].includes(oldLaptop.status)){alert('The old laptop must be In Stock, Repair or Dent status before it can be sent for replacement.');return;}
  const newSerial=$('repNewSerial').value.trim().toUpperCase(),newBrand=$('repNewBrand').value.trim(),newModel=$('repNewModel').value.trim(),newSpecs=$('repNewSpecs').value.trim(),dateReceived=$('repDateReceived').value,invoice=$('repInvoice').value.trim(),condition=$('repCondition').value,notes=$('repNotes').value.trim();
  if(status==='Received'&&(!newSerial||!newBrand||!newModel||!dateReceived)){alert('To mark the replacement Received, enter the received laptop serial number, brand, model and date received.');return;}
  if(status==='Received'&&laptops.some(x=>String(x.serial).toUpperCase()===newSerial&&x.id!==existing?.incomingLaptopId)){alert('The received laptop serial number already exists in Laptop Register. Use the correct unique serial number.');return;}
  const oldSnapshot=existing?.oldPrevious||{status:oldLaptop.status,holder:oldLaptop.holder||'',movementDate:oldLaptop.movementDate||'',sellingPrice:oldLaptop.sellingPrice??''};
  const record={id:id||makeId('REP'),reference,supplier,oldSerial,oldModel:[oldLaptop.brand,oldLaptop.model].filter(Boolean).join(' '),oldSpecs:oldLaptop.specs||'',dateSent,status,newSerial,newBrand,newModel,newSpecs,dateReceived,invoice,condition,notes,oldPrevious:oldSnapshot,incomingLaptopId:existing?.incomingLaptopId||'',createdAt:existing?.createdAt||new Date().toISOString(),updatedAt:new Date().toISOString()};
  const oldLaptopBackup={...oldLaptop},laptopsBackup=laptops.map(x=>({...x}));
  if(!existing){oldLaptop.status='Replacement';oldLaptop.holder=supplier;oldLaptop.movementDate=dateSent;oldLaptop.notes=[oldLaptop.notes,`Sent for replacement ${reference}`].filter(Boolean).join(' | ');}else if(oldLaptop.status==='Replacement'){oldLaptop.holder=supplier;oldLaptop.movementDate=dateSent;}
  if(status==='Received'&&!record.incomingLaptopId){
    const incoming={id:uid(),serial:newSerial,brand:newBrand,generation:'',model:newModel,specs:newSpecs,enquiry:'Replacement',purchaseDate:dateReceived,purchasePrice:0,supplier,invoice,warranty:'',status:'In Stock',holder:'',sellingPrice:'',movementDate:'',notes:`Received as replacement for ${oldSerial}. Reference: ${reference}. Condition: ${condition}.${notes?' '+notes:''}`,createdAt:new Date().toISOString(),replacementReference:reference,replacementFromSerial:oldSerial};
    laptops.unshift(incoming);record.incomingLaptopId=incoming.id;
  }
  if(!saveData()){laptops=laptopsBackup;return;}
  const next=existing?replacements.map(x=>x.id===id?record:x):[record,...replacements];
  if(!writeStore(REPLACEMENT_KEY,next)){laptops=laptopsBackup;try{localStorage.setItem(KEY,JSON.stringify(laptops));renderAll()}catch(err){}return;}
  replacements=next;resetReplacementForm();renderReplacementModule();alert(status==='Received'?'Replacement saved. Incoming laptop '+newSerial+' has been added to stock.':'Replacement record saved. Old laptop '+oldSerial+' is marked Replacement.');
});
function editReplacement(id){const x=replacements.find(y=>y.id===id);if(!x)return;if(x.status==='Received'){alert('This replacement is already received; the incoming laptop is already in stock.');return;}$('replacementEditId').value=x.id;$('replacementFormTitle').textContent='Update Replacement';$('repReference').value=x.reference||'';$('repSupplier').value=x.supplier||'';refreshReplacementSerials(x.oldSerial);$('repOldSerial').value=x.oldSerial||'';$('repOldSerial').disabled=true;$('repDateSent').value=x.dateSent||todayISO();$('repNewSerial').value=x.newSerial||'';$('repNewBrand').value=x.newBrand||'';$('repNewModel').value=x.newModel||'';$('repNewSpecs').value=x.newSpecs||'';$('repDateReceived').value=x.dateReceived||'';$('repInvoice').value=x.invoice||'';$('repCondition').value=x.condition||'New';$('repStatus').value=x.status==='Rejected'?'Rejected':'Pending';$('repNotes').value=x.notes||'';fillReplacementOldSummary();$('replacementForm').scrollIntoView({behavior:'smooth',block:'start'});}
function deleteReplacement(id){const x=replacements.find(y=>y.id===id);if(!x)return;if(x.status==='Received'){alert('Received replacement records cannot be deleted here because the incoming laptop is already in stock. Use the laptop register and an audit correction if needed.');return;}if(!confirm('Delete replacement record '+x.reference+'? The old laptop status will be restored if it is still marked Replacement for this record.'))return;const old=laptops.find(y=>y.serial===x.oldSerial);if(old&&old.status==='Replacement'&&old.holder===x.supplier){old.status=x.oldPrevious?.status||'In Stock';old.holder=x.oldPrevious?.holder||'';old.movementDate=x.oldPrevious?.movementDate||'';old.sellingPrice=x.oldPrevious?.sellingPrice??'';old.notes=String(old.notes||'').replace(new RegExp('Sent for replacement '+String(x.reference).replace(/[.*+?^${}()|[\]\\]/g,'\\$&')+'(?: \| )?'),'').trim();if(!saveData())return;}const next=replacements.filter(y=>y.id!==id);if(writeStore(REPLACEMENT_KEY,next)){replacements=next;resetReplacementForm();renderReplacementModule();}}
function exportReplacementsCSV(){if(!replacements.length){alert('No replacement records to export.');return;}const cols=['Reference','Supplier','Old Serial','Old Model','Date Sent','New Serial','New Brand','New Model','Specifications','Date Received','Invoice / RMA','Condition','Status','Notes'];const keys=['reference','supplier','oldSerial','oldModel','dateSent','newSerial','newBrand','newModel','newSpecs','dateReceived','invoice','condition','status','notes'];const csv=[cols,...replacements.map(x=>keys.map(k=>x[k]??''))].map(row=>row.map(csvCell).join(',')).join('\r\n');download('dos-electronics-replacements.csv',csv,'text/csv;charset=utf-8');}
// Keep replacement module current after the app's normal navigation.
document.querySelectorAll('.nav[data-view="replacement"]').forEach(b=>b.addEventListener('click',()=>renderReplacementModule()));



/* ===== SALES & PURCHASE INVOICE MODULE ===== */
function invoiceFinancialYear(date=new Date()){
  const d=date instanceof Date?date:new Date(date+'T00:00:00');const y=d.getFullYear(),start=d.getMonth()>=3?y:y-1;return String(start).slice(-2)+'-'+String(start+1).slice(-2);
}
function invoiceNextNumber(type){
  if(type==='purchase'){let max=0;invoices.filter(x=>x.type==='purchase').forEach(x=>{const m=String(x.number||'').match(/(\d+)$/);if(m)max=Math.max(max,Number(m[1]));});return 'DE/PUR/'+String(max+1).padStart(4,'0');}
  // The supplied last sales invoice is DE/173/26-27. Continue that financial-year series.
  const fy=invoiceFinancialYear(new Date()),re=new RegExp('^DE/(\\d+)/'+fy.replace('-','\\-')+'$','i');
  let max=fy==='26-27'?173:0;
  invoices.filter(x=>x.type==='sales').forEach(x=>{const m=String(x.number||'').match(re);if(m)max=Math.max(max,Number(m[1])||0);});
  let candidate;do{max++;candidate=`DE/${String(max).padStart(3,'0')}/${fy}`;}while(invoices.some(x=>x.type==='sales'&&String(x.number||'').toLowerCase()===candidate.toLowerCase()));
  return candidate;
}
function refreshInvoicePartyOptions(){
  const type=$('invoiceType')?.value||'sales',el=$('invoiceParty');if(!el)return;
  $('invoiceSupplierWrap').classList.toggle('hidden',type!=='purchase');$('invoiceParty').required=type==='sales';
  const old=el.value;
  if(type==='sales'){
    el.innerHTML='<option value="">Select customer</option>'+customers.slice().sort((a,b)=>a.name.localeCompare(b.name)).map(x=>`<option value="${escAttr(x.id)}">${esc(x.name)}</option>`).join('');
    $('invoicePartyLabel').textContent='Customer *';
  }else{
    const suppliers=[...new Set(laptops.map(x=>String(x.supplier||'').trim()).filter(Boolean))].sort();
    el.innerHTML='<option value="">Select / enter supplier below</option>'+suppliers.map(x=>`<option value="${escAttr(x)}">${esc(x)}</option>`).join('');
    $('invoicePartyLabel').textContent='Supplier / Vendor *';
  }
  if([...el.options].some(o=>o.value===old))el.value=old;
}
function resetInvoiceForm(){
  if(!$('invoiceNumber'))return;
  $('invoiceEditId').value='';
  const type=$('invoiceType').value||'sales';
  $('invoiceFormTitle').textContent=type==='sales'?'Create Sales Invoice':'Create Purchase Invoice';
  $('invoiceNumber').value=invoiceNextNumber(type);$('invoiceDate').value=todayISO();$('invoiceDueDate').value='';
  $('invoiceParty').value='';$('invoiceSupplierName').value='';$('invoicePartyAddress').value='';$('invoicePartyGSTIN').value='';$('invoiceBuyerState').value='';$('invoiceBuyerStateCode').value='';$('invoiceTaxType').value='intra';$('invoiceStatus').value='Unpaid';$('invoicePaid').value='0';$('invoicePaymentDate').value='';$('invoicePaymentMode').value='';$('invoicePaymentReference').value='';$('invoiceReference').value='';$('invoiceNotes').value='';setInvoiceDetailValues({});
  invoiceItems=[{description:'',details:'',hsn:'',qty:1,unit:'nos',rate:0,gstRate:18}];refreshInvoicePartyOptions();refreshInvoiceLaptopOptions();renderInvoiceItems();
}
function addInvoiceItem(){invoiceItems.push({description:'',details:'',hsn:'',qty:1,unit:'nos',rate:0,gstRate:18});renderInvoiceItems();}
function updateInvoiceItem(i, k, v) {
  if (!invoiceItems[i]) return;

  invoiceItems[i][k] = ['description','details','hsn','unit'].includes(k)
    ? v
    : (k==='gstRate'?Math.min(100,Math.max(0,Number(v)||0)):Math.max(0, Number(v) || 0));

  // Update only this item's amount.
  // Do not rebuild the invoice table while the user is typing.
  const amountCell = $('invoiceItemAmount_' + i);

  if (amountCell) {
    amountCell.textContent = money(
      (Number(invoiceItems[i].qty) || 0) *
      (Number(invoiceItems[i].rate) || 0)
    );
  }

  // Refresh totals without disturbing the input fields.
  renderInvoiceTotals();
}
function removeInvoiceItem(i){invoiceItems.splice(i,1);if(!invoiceItems.length)invoiceItems.push({description:'',details:'',hsn:'',qty:1,unit:'nos',rate:0,gstRate:18});renderInvoiceItems();}
function calculateInvoiceAmounts(items,type='intra'){
  let subtotal=0,cgst=0,sgst=0,igst=0;const groups={};
  (items||[]).forEach(x=>{const taxable=(Number(x.qty)||0)*(Number(x.rate)||0),rate=type==='none'?0:Math.max(0,Number(x.gstRate??18)||0);subtotal+=taxable;const tax=taxable*rate/100;if(type==='intra'){cgst+=tax/2;sgst+=tax/2;}else if(type==='inter')igst+=tax;const key=[String(x.hsn||'').trim()||'—',rate].join('|');groups[key]??={hsn:String(x.hsn||'').trim()||'—',rate,taxable:0,cgst:0,sgst:0,igst:0};groups[key].taxable+=taxable;if(type==='intra'){groups[key].cgst+=tax/2;groups[key].sgst+=tax/2;}else if(type==='inter')groups[key].igst+=tax;});
  const taxTotal=cgst+sgst+igst,total=subtotal+taxTotal;return {subtotal,cgst,sgst,igst,taxTotal,total,taxGroups:Object.values(groups)};
}
function invoiceAmounts(){return calculateInvoiceAmounts(invoiceItems,$('invoiceTaxType')?.value||'intra');}
function renderInvoiceItems() {
  const host=$('invoiceItems');if(!host)return;
  host.innerHTML='<div class="tablewrap"><table><thead><tr><th>#</th><th>Description of Goods / Serial Details</th><th>HSN/SAC</th><th>Qty</th><th>Unit</th><th>Rate (₹)</th><th>GST %</th><th>Amount (₹)</th><th></th></tr></thead><tbody>'+
    invoiceItems.map((x,i)=>`<tr>
      <td>${i+1}</td>
      <td style="min-width:230px"><input style="width:100%;min-width:220px" type="text" value="${escAttr(x.description||'')}" aria-label="Item description" placeholder="Rental Charges / Laptop model" oninput="updateInvoiceItem(${i},'description',this.value)"><input style="width:100%;min-width:220px;margin-top:5px" type="text" value="${escAttr(x.details||'')}" aria-label="Serial details" placeholder="Serial numbers / IMEI / configuration" oninput="updateInvoiceItem(${i},'details',this.value)"></td>
      <td><input style="min-width:85px;width:85px" type="text" value="${escAttr(x.hsn||'')}" aria-label="HSN or SAC" oninput="updateInvoiceItem(${i},'hsn',this.value)"></td>
      <td><input style="width:70px" type="number" min="0.01" step="0.01" value="${Number(x.qty)||1}" oninput="updateInvoiceItem(${i},'qty',this.value)"></td>
      <td><input style="width:58px" type="text" value="${escAttr(x.unit||'nos')}" oninput="updateInvoiceItem(${i},'unit',this.value)"></td>
      <td><input style="width:100px" type="number" min="0" step="0.01" value="${Number(x.rate)||0}" oninput="updateInvoiceItem(${i},'rate',this.value)"></td>
      <td><input style="width:75px" type="number" min="0" max="100" step="0.01" aria-label="GST rate" value="${Number(x.gstRate??18)}" oninput="updateInvoiceItem(${i},'gstRate',this.value)"></td>
      <td id="invoiceItemAmount_${i}">${money((Number(x.qty)||0)*(Number(x.rate)||0))}</td>
      <td><button class="danger" type="button" onclick="removeInvoiceItem(${i})">Remove</button></td>
    </tr>`).join('')+'</tbody></table></div>';
  renderInvoiceTotals();
}
function renderInvoiceTotals(){
  const host=$('invoiceTotals');if(!host)return;const a=invoiceAmounts();
  host.innerHTML=`<div style="max-width:480px;margin-left:auto"><p>Taxable Value: <b>${money(a.subtotal)}</b></p><p>CGST: <b>${money(a.cgst)}</b></p><p>SGST: <b>${money(a.sgst)}</b></p><p>IGST: <b>${money(a.igst)}</b></p><h2>Total: ${money(a.total)}</h2><p>Amount Received: <b>${money(Number($('invoicePaid')?.value)||0)}</b></p><p>Balance: <b>${money(Math.max(0,a.total-(Number($('invoicePaid')?.value)||0)))}</b></p></div>`;
}
function saveInvoice(){
  if(currentRole!=='admin'){alert('Only an admin can save invoices.');return;}
  const type=$('invoiceType').value,number=$('invoiceNumber').value.trim(),date=$('invoiceDate').value,partyId=$('invoiceParty').value;
  let partyName='';
  if(type==='sales'){const c=customers.find(x=>x.id===partyId);partyName=c?.name||'';}
  else partyName=$('invoiceSupplierName').value.trim()||partyId.trim();
  if(!number||!date||!partyName){alert('Enter invoice number, date and select a customer / supplier.');return;}
  const customerRecord=type==='sales'?customers.find(x=>x.id===partyId):null;
  const items=invoiceItems.filter(x=>String(x.description||'').trim()&&Number(x.qty)>0).map(x=>({description:String(x.description).trim(),details:String(x.details||'').trim(),hsn:String(x.hsn||'').trim(),qty:Number(x.qty),unit:String(x.unit||'nos').trim()||'nos',rate:Number(x.rate)||0,gstRate:Number(x.gstRate??18)}));
  if(!items.length){alert('Add at least one item with description and quantity.');return;}
  if($('invoiceTaxType').value!=='none'&&items.some(x=>Number(x.gstRate)>0&&!x.hsn)){alert('Enter the correct HSN/SAC for every taxable item before saving the GST invoice.');return;}
  const editId=$('invoiceEditId')?.value||'';
  if(invoices.some(x=>x.number.toLowerCase()===number.toLowerCase()&&x.id!==editId)){alert('This invoice number already exists.');return;}
  const amounts=invoiceAmounts(),paid=Math.min(amounts.total,Math.max(0,Number($('invoicePaid').value)||0));
  if($('invoiceStatus').value==='Paid'&&paid<amounts.total){alert('Enter the full invoice amount in Amount Received / Paid before marking it Paid.');return;}const status=paid>=amounts.total&&amounts.total>0?'Paid':paid>0?'Partially Paid':'Unpaid';
  const oldRecord=invoices.find(x=>x.id===editId);
  const stateFromGST=stateFromGSTIN($('invoicePartyGSTIN').value.trim()||customerRecord?.gstin||'');const record={id:editId||makeId('INV'),type,number,date,dueDate:$('invoiceDueDate').value,partyId: type==='sales'?partyId:'',partyName,partyAddress:$('invoicePartyAddress').value.trim()||customerRecord?.address||oldRecord?.partyAddress||'',partyGSTIN:$('invoicePartyGSTIN').value.trim()||customerRecord?.gstin||oldRecord?.partyGSTIN||'',partyState:$('invoiceBuyerState').value.trim()||stateFromGST.name,partyStateCode:$('invoiceBuyerStateCode').value.trim()||stateFromGST.code,reference:$('invoiceReference').value.trim(),...invoiceDetailValues(),taxType:$('invoiceTaxType').value,items,amounts,paid,balance:Math.max(0,amounts.total-paid),status,notes:$('invoiceNotes').value.trim(),createdAt:oldRecord?.createdAt||new Date().toISOString(),updatedAt:new Date().toISOString()};
  const previous=invoices;
  invoices=editId?invoices.map(x=>x.id===editId?record:x):[record,...invoices];
  if(!writeStore(INVOICE_KEY,invoices)){invoices=previous;return;}
  renderInvoices();renderDashboardTracking();alert((type==='sales'?'Sales':'Purchase')+' invoice '+(editId?'updated':'saved')+' successfully.');resetInvoiceForm();
}
function renderInvoices(){
  const host=$('invoiceTable');if(!host)return;
  const type=$('invoiceListType')?.value||'',q=($('invoiceSearch')?.value||'').toLowerCase().trim();
  const rows=invoices.filter(x=>(!type||x.type===type)&&[x.number,x.partyName,x.status,x.reference].join(' ').toLowerCase().includes(q));
  host.innerHTML=rows.length?'<div class="tablewrap"><table><thead><tr><th>Type</th><th>Invoice No.</th><th>Date</th><th>Party</th><th>Total</th><th>Paid</th><th>Balance</th><th>Payment Status</th><th>Actions</th></tr></thead><tbody>'+
    rows.map(x=>`<tr><td>${x.type==='sales'?'Sales':'Purchase'}</td><td><b>${esc(x.number)}</b></td><td>${esc(x.date)}</td><td>${esc(x.partyName)}</td><td>${money(x.amounts?.total)}</td><td>${money(x.paid)}</td><td>${money(x.balance)}</td><td>${esc(x.status)}</td><td><div class="actions"><button class="light" onclick="editInvoice('${escAttr(x.id)}')">Edit</button><button class="light" onclick="printSavedInvoice('${escAttr(x.id)}')">Print</button><button class="danger" onclick="deleteInvoice('${escAttr(x.id)}')">Delete</button></div></td></tr>`).join('')+'</tbody></table></div>':'<div class="empty">No invoices found.</div>';
}

function editInvoice(id){
  if(currentRole!=='admin')return;const x=invoices.find(y=>y.id===id);if(!x)return;
  $('invoiceEditId').value=x.id;$('invoiceType').value=x.type||'sales';refreshInvoicePartyOptions();
  $('invoiceFormTitle').textContent='Edit '+(x.type==='sales'?'Sales':'Purchase')+' Invoice';
  $('invoiceNumber').value=x.number||'';$('invoiceDate').value=x.date||'';$('invoiceDueDate').value=x.dueDate||'';
  $('invoiceParty').value=x.type==='sales'?(x.partyId||''):(x.partyName||'');
  $('invoiceSupplierName').value=x.type==='purchase'?(x.partyName||''):'';$('invoicePartyAddress').value=x.partyAddress||'';$('invoicePartyGSTIN').value=x.partyGSTIN||'';$('invoiceBuyerState').value=x.partyState||stateFromGSTIN(x.partyGSTIN).name;$('invoiceBuyerStateCode').value=x.partyStateCode||stateFromGSTIN(x.partyGSTIN).code;
  $('invoiceTaxType').value=x.taxType||'intra';$('invoiceStatus').value=x.status||'Unpaid';$('invoicePaid').value=x.paid||0;
  $('invoiceReference').value=x.reference||'';$('invoiceNotes').value=x.notes||'';setInvoiceDetailValues(x);
  invoiceItems=(x.items||[]).map(v=>({unit:'nos',hsn:'',details:'',gstRate:18,...v}));if(!invoiceItems.length)invoiceItems=[{description:'',details:'',hsn:'',qty:1,unit:'nos',rate:0,gstRate:18}];
  renderInvoiceItems();refreshInvoiceLaptopOptions();$('invoiceNumber').focus();$('invoiceFormTitle').scrollIntoView({behavior:'smooth',block:'center'});
}
function deleteInvoice(id){if(currentRole!=='admin'||!confirm('Delete this invoice record?'))return;invoices=invoices.filter(x=>x.id!==id);if(writeStore(INVOICE_KEY,invoices)){renderInvoices();renderDashboardTracking();}}
function printCurrentInvoice(){
  const type=$('invoiceType').value,partyId=$('invoiceParty').value,party=type==='sales'?(customers.find(x=>x.id===partyId)?.name||''):($('invoiceSupplierName').value.trim()||partyId);
  if(!party){alert('Select a customer or supplier first.');return;}
  const a=invoiceAmounts(),paid=Math.min(a.total,Number($('invoicePaid').value)||0);
  printInvoiceRecord({type,number:$('invoiceNumber').value,date:$('invoiceDate').value,partyName:party,partyAddress:$('invoicePartyAddress').value.trim()||(type==='sales'?(customers.find(c=>c.id===partyId)?.address||''):''),partyGSTIN:$('invoicePartyGSTIN').value.trim()||(type==='sales'?(customers.find(c=>c.id===partyId)?.gstin||''):''),partyState:$('invoiceBuyerState').value.trim(),partyStateCode:$('invoiceBuyerStateCode').value.trim(),dueDate:$('invoiceDueDate').value,...invoiceDetailValues(),taxType:$('invoiceTaxType').value,reference:$('invoiceReference').value,items:invoiceItems,amounts:a,paid,balance:Math.max(0,a.total-paid),status:paid>=a.total?'Paid':paid>0?'Partially Paid':$('invoiceStatus').value,notes:$('invoiceNotes').value});
}
function printSavedInvoice(id){const x=invoices.find(y=>y.id===id);if(x)printInvoiceRecord(x);}
function printInvoiceRecord(x){
  const w=window.open('','_blank','width=1000,height=850');
  if(!w){alert('Please allow pop-ups to print the invoice.');return;}
  const a=x.amounts?.taxGroups?x.amounts:calculateInvoiceAmounts((x.items||[]).map(v=>({gstRate:18,...v})),x.taxType||'intra'),fmt=n=>new Intl.NumberFormat('en-IN',{minimumFractionDigits:2,maximumFractionDigits:2}).format(Number(n)||0);
  const dateText=value=>{if(!value)return '';const d=new Date(value+'T00:00:00');return isNaN(d)?esc(value):d.toLocaleDateString('en-GB',{day:'2-digit',month:'short',year:'numeric'});};
  const customer=x.type==='sales'?(customers.find(c=>c.id===x.partyId)||{}):{};
  const buyerAddress=x.partyAddress||customer.address||'';
  const buyerGST=x.partyGSTIN||customer.gstin||'';
  const gstState=stateFromGSTIN(buyerGST);const buyerStateCode=x.partyStateCode||gstState.code;
  const buyerState=x.partyState||gstState.name||'';
  const items=x.items||[];
  const rows=items.map((v,i)=>`<tr class="itemrow"><td class="center">${i+1}</td><td class="description"><b>${esc(v.description||'')}</b>${v.details?'<br>'+esc(v.details).replace(/\n/g,'<br>'):''}</td><td class="center">${esc(v.hsn||'')}</td><td class="num">${fmt(v.qty)} ${esc(v.unit||'nos')}</td><td class="num">${fmt(v.rate)}</td><td class="center">${esc(v.unit||'nos')}</td><td class="num"><b>${fmt((Number(v.qty)||0)*(Number(v.rate)||0))}</b></td></tr>`).join('');
  const totalWords=typeof numberToWords==='function'?numberToWords(Math.floor(Number(a.total)||0))+(Math.round((Number(a.total)||0)*100)%100?' and '+numberToWords(Math.round((Number(a.total)||0)*100)%100)+' Paise':''):'';
  const groups=a.taxGroups||[];const taxRows=groups.map(g=>{const half=Number(g.rate||0)/2;return (Number(g.cgst)>0?`<tr class="taxrow"><td></td><td colspan="5" class="taxlabel">CGST &nbsp;&nbsp; ${fmt(half)} %</td><td class="num">${fmt(g.cgst)}</td></tr>`:'')+(Number(g.sgst)>0?`<tr class="taxrow"><td></td><td colspan="5" class="taxlabel">SGST &nbsp;&nbsp; ${fmt(half)} %</td><td class="num">${fmt(g.sgst)}</td></tr>`:'')+(Number(g.igst)>0?`<tr class="taxrow"><td></td><td colspan="5" class="taxlabel">IGST &nbsp;&nbsp; ${fmt(g.rate)} %</td><td class="num">${fmt(g.igst)}</td></tr>`:'');}).join('');
  const qtyTotal=items.reduce((n,v)=>n+(Number(v.qty)||0),0);
  const taxSummaryHead=x.taxType==='inter'?'<tr><th>HSN/SAC</th><th>Taxable Value</th><th>IGST Rate</th><th>IGST Amount</th><th>Total Tax Amount</th></tr>':'<tr><th>HSN/SAC</th><th>Taxable Value</th><th>CGST Rate / Amount</th><th>SGST Rate / Amount</th><th>Total Tax Amount</th></tr>';
  const taxSummaryRows=groups.map(g=>x.taxType==='inter'?`<tr><td>${esc(g.hsn)}</td><td class="num">${fmt(g.taxable)}</td><td class="center">${fmt(g.rate)}%</td><td class="num">${fmt(g.igst)}</td><td class="num">${fmt(g.igst)}</td></tr>`:`<tr><td>${esc(g.hsn)}</td><td class="num">${fmt(g.taxable)}</td><td class="center">${fmt(g.rate/2)}% / ${fmt(g.cgst)}</td><td class="center">${fmt(g.rate/2)}% / ${fmt(g.sgst)}</td><td class="num">${fmt(Number(g.cgst)+Number(g.sgst))}</td></tr>`).join('');
  const taxSummaryTotalCells=x.taxType==='inter'?`<td></td><td class="num">${fmt(a.taxTotal||0)}</td><td class="num">${fmt(a.taxTotal||0)}</td>`:`<td></td><td></td><td class="num">${fmt(a.taxTotal||0)}</td>`;
  const taxWords=typeof numberToWords==='function'?numberToWords(Math.floor(Number(a.taxTotal)||0))+(Math.round((Number(a.taxTotal)||0)*100)%100?' and '+numberToWords(Math.round((Number(a.taxTotal)||0)*100)%100)+' Paise':''):'';
  const sellerState='Karnataka, Code : 29';
  w.document.write(`<!doctype html><html><head><meta charset="utf-8"><title>Tax Invoice ${esc(x.number||'')}</title>
  <style>
  *{box-sizing:border-box}html,body{margin:0;padding:0;color:#111;font:10px Arial,Helvetica,sans-serif}.page{width:190mm;min-height:270mm;margin:8mm auto;padding:0;position:relative}.title{text-align:center;font-size:16px;font-weight:bold;margin:0 0 7px}table{width:100%;border-collapse:collapse;table-layout:fixed}td,th{border:1px solid #555;padding:4px 5px;vertical-align:top;overflow-wrap:anywhere}.meta td{height:25px}.seller{font-size:11px;line-height:1.4}.seller strong{font-size:15px}.buyer{font-size:11px;line-height:1.45}.items{margin-top:0}.items th{text-align:center;font-weight:normal;height:34px}.items td{height:25px}.items .description{font-size:11px;line-height:1.4}.center{text-align:center}.num{text-align:right;white-space:nowrap}.taxrow td{height:23px;border-top:0;border-bottom:0}.taxlabel{text-align:right;font-style:italic;font-weight:bold}.totalrow td{font-weight:bold;height:24px}.amount-words{border:1px solid #555;border-top:0;padding:6px;min-height:31px;font-size:10px}.footer{display:grid;grid-template-columns:1fr 1fr;border:1px solid #555;border-top:0;min-height:116px}.leftfoot{padding:6px;border-right:1px solid #555;display:flex;flex-direction:column;justify-content:space-between;line-height:1.35}.rightfoot{padding:6px;display:flex;flex-direction:column;justify-content:space-between;line-height:1.35}.bank{line-height:1.35}.sign{height:50px;display:flex;align-items:flex-end;justify-content:flex-end;text-align:right;font-weight:bold}.computer{text-align:center;margin-top:8px;font-size:11px}.taxsummary{margin-top:0;font-size:9px}.taxsummary th{font-weight:normal;text-align:center}.taxsummary td{height:20px}.taxwords{border-top:0;padding:6px 2px;font-size:10px}.muted{color:#333}@page{size:A4;margin:10mm}@media print{.page{width:auto;min-height:0;margin:0}body{print-color-adjust:exact;-webkit-print-color-adjust:exact}}
  </style></head><body><div class="page"><div class="title">${x.type==='purchase'?'Purchase Invoice Record':'Tax Invoice'}</div>
  <table class="meta"><colgroup><col style="width:50%"><col style="width:24%"><col style="width:26%"></colgroup>
  <tr><td rowspan="4"><div class="seller"><strong>Dos Electronics</strong><br>No 874 , 19th Main<br>Banashankari II Stage<br>Bangalore 560070<br>GSTIN/UIN: 29ABPPC7860A1ZM<br>State Name : Karnataka, Code : 29<br>E-Mail : shekhar.shc@gmail.com</div></td><td><b>Invoice No.</b><br>${esc(x.number||'')}</td><td><b>Dated</b><br>${dateText(x.date)}</td></tr>
  <tr><td><b>Delivery Note</b><br>${esc(x.deliveryNote||'')}</td><td><b>Mode/Terms of Payment</b><br>${esc(x.paymentTerms||'')}<br><b>Due Date:</b> ${dateText(x.dueDate)}</td></tr>
  <tr><td><b>Reference No. &amp; Date.</b><br>${esc(x.reference||'')} ${x.referenceDate?' / '+dateText(x.referenceDate):''}</td><td><b>Other References</b><br>${esc(x.otherReferences||'')}</td></tr>
  <tr><td><b>Buyer's Order No.</b><br>${esc(x.buyerOrderNo||'')}</td><td><b>Dated</b><br>${dateText(x.buyerOrderDate)}</td></tr>
  <tr><td rowspan="3" class="buyer"><b>${x.type==='sales'?'Buyer (Bill to)':'Supplier'}</b><br><b>${esc(x.partyName||'')}</b><br>${esc(buyerAddress).replace(/\n/g,'<br>')}<br>GSTIN/UIN &nbsp;&nbsp;&nbsp; : &nbsp; ${esc(buyerGST||'')}<br>State Name &nbsp;&nbsp;&nbsp; : &nbsp; ${esc(buyerState)}${buyerStateCode?', Code : '+esc(buyerStateCode):''}</td><td><b>Dispatch Doc No.</b><br>${esc(x.dispatchDocNo||'')}</td><td><b>Delivery Note Date</b><br>${dateText(x.deliveryNoteDate)}</td></tr>
  <tr><td><b>Dispatched through</b><br>${esc(x.dispatchedThrough||'')}</td><td><b>Destination</b><br>${esc(x.destination||'')}</td></tr><tr><td colspan="2"><b>Terms of Delivery</b><br>${esc(x.termsDelivery||'')}</td></tr></table>
  <table class="items"><colgroup><col style="width:5%"><col style="width:47%"><col style="width:10%"><col style="width:12%"><col style="width:11%"><col style="width:6%"><col style="width:9%"></colgroup>
  <thead><tr><th>Sl<br>No.</th><th>Description of Goods</th><th>HSN/SAC</th><th>Quantity</th><th>Rate</th><th>per</th><th>Amount</th></tr></thead><tbody>${rows}${taxRows}<tr class="totalrow"><td></td><td colspan="2" class="num">Total</td><td class="num">${fmt(qtyTotal)} nos</td><td></td><td></td><td class="num">₹ ${fmt(a.total)}</td></tr></tbody></table>
  <div class="amount-words">Amount Chargeable (in words)<br><b>INR ${esc(totalWords)} Only</b><span style="float:right;font-style:italic">E. &amp; O.E</span></div>
  <table class="taxsummary"><thead>${taxSummaryHead}</thead><tbody>${taxSummaryRows}<tr class="totalrow"><td>Total</td><td class="num">${fmt(a.subtotal)}</td>${taxSummaryTotalCells}</tr></tbody></table>
  <div class="taxwords">Tax Amount (in words) : &nbsp; <b>INR ${esc(taxWords)} Only</b></div>
  <div class="footer"><div class="leftfoot"><div><b>Declaration</b><br>We declare that this invoice shows the actual price of the goods described and that all particulars are true and correct.</div><div class="small"> </div></div><div class="rightfoot"><div class="bank"><b>Company's Bank Details</b><br>A/c Holder's Name : &nbsp; <b>Doselectronics</b><br>Bank Name &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; : &nbsp; <b>Axis Bank</b><br>A/c No. &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; : &nbsp; <b>913020010633277</b><br>Branch &amp; IFS Code: &nbsp; <b>Banashankari &amp; UTIB0000102</b></div><div class="sign">for Dos Electronics<br>Authorised Signatory</div></div></div>
  <div class="computer">This is a Computer Generated Invoice</div></div><script>window.onload=()=>{window.focus();window.print()}<\/script></body></html>`);
  w.document.close();
}
function renderDashboardTracking(){
  const sales=invoices.filter(x=>x.type==='sales'),purchase=invoices.filter(x=>x.type==='purchase');
  const transit=couriers.filter(x=>['Picked Up','In Transit','Out for Delivery','Delayed'].includes(String(x.status||'').trim())).length;
  const delivered=couriers.filter(x=>String(x.status||'').trim().toLowerCase()==='delivered').length;
  if($('purchaseInvoiceCount'))$('purchaseInvoiceCount').textContent=purchase.length;
  if($('salesInvoiceCount'))$('salesInvoiceCount').textContent=sales.length;
  if($('courierTransitCount'))$('courierTransitCount').textContent=transit;
  if($('courierDeliveredCount'))$('courierDeliveredCount').textContent=delivered;
  // Keep the legacy tracking container empty if it exists; the requested metrics are dashboard cards.
  const host=$('dashboardTracking');if(host)host.innerHTML='';
}
function stateFromGSTIN(gstin){const code=String(gstin||'').trim().slice(0,2);const states={'01':'Jammu and Kashmir','02':'Himachal Pradesh','03':'Punjab','04':'Chandigarh','05':'Uttarakhand','06':'Haryana','07':'Delhi','08':'Rajasthan','09':'Uttar Pradesh','10':'Bihar','11':'Sikkim','12':'Arunachal Pradesh','13':'Nagaland','14':'Manipur','15':'Mizoram','16':'Tripura','17':'Meghalaya','18':'Assam','19':'West Bengal','20':'Jharkhand','21':'Odisha','22':'Chhattisgarh','23':'Madhya Pradesh','24':'Gujarat','26':'Dadra and Nagar Haveli and Daman and Diu','27':'Maharashtra','29':'Karnataka','30':'Goa','31':'Lakshadweep','32':'Kerala','33':'Tamil Nadu','34':'Puducherry','35':'Andaman and Nicobar Islands','36':'Telangana','37':'Andhra Pradesh','38':'Ladakh'};return {code:states[code]?code:'',name:states[code]||''};}
function setInvoiceTaxTypeFromState(){const code=String($('invoiceBuyerStateCode')?.value||'').trim();if(code.length===2&&/^\d{2}$/.test(code))$('invoiceTaxType').value=code==='29'?'intra':'inter';renderInvoiceTotals();}
$('invoiceParty')?.addEventListener('change',()=>{const c=customers.find(x=>x.id===$('invoiceParty').value);if(c){$('invoicePartyAddress').value=c.address||'';$('invoicePartyGSTIN').value=c.gstin||'';const state=stateFromGSTIN(c.gstin);$('invoiceBuyerState').value=state.name;$('invoiceBuyerStateCode').value=state.code;setInvoiceTaxTypeFromState();}});
$('invoicePartyGSTIN')?.addEventListener('input',()=>{const state=stateFromGSTIN($('invoicePartyGSTIN').value);if(state.code){$('invoiceBuyerState').value=state.name;$('invoiceBuyerStateCode').value=state.code;setInvoiceTaxTypeFromState();}});
$('invoiceBuyerStateCode')?.addEventListener('input',setInvoiceTaxTypeFromState);
$('invoiceTaxType')?.addEventListener('change',renderInvoiceTotals);
$('invoicePaid')?.addEventListener('input',renderInvoiceTotals);
/* ===== SUPABASE SQL DATABASE CONNECTION =====
   app_records stores one JSON array per module. This is a migration-friendly bridge
   for the existing app. For simultaneous edits by many users, move to row-per-record
   tables/operations before relying on concurrent editing. */
const SUPABASE_COLLECTIONS = () => [
  { key: KEY, collection: 'laptops' },
  { key: CUSTOMER_KEY, collection: 'customers' },
  { key: EMP_KEY, collection: 'employees' },
  { key: EMP_LAPTOP_KEY, collection: 'employee_laptops' },
  { key: COURIER_KEY, collection: 'couriers' },
  { key: PAYROLL_KEY, collection: 'payrolls' },
  { key: QUOTE_KEY, collection: 'quotations' },
  { key: INVOICE_KEY, collection: 'invoices' },
  { key: REPLACEMENT_KEY, collection: 'replacements' },
  { key: 'dosElectronicsDeliveryChallans_v1', collection: 'delivery_challans' }
];
function showDatabaseMessage(message, isError=false){
  const el=$('dbSyncStatus');
  if(el){el.textContent=message;el.style.color=isError?'#b42318':'#08784e';}
  if(isError)console.error(message);
}
async function getCurrentUserRole(user){
  const {data,error}=await supabaseClient.from('user_roles').select('role,active').eq('user_id',user.id).maybeSingle();
  if(error)throw new Error('Cannot read user role. Check the user_roles table and RLS policies: '+error.message);
  if(!data||data.active!==true||!['admin','employee'].includes(data.role))throw new Error('Your account has no active Dos Electronics role. Ask the administrator to add your email in public.user_roles.');
  return data.role;
}
function safeReadArray(key){try{const v=JSON.parse(localStorage.getItem(key)||'null');return Array.isArray(v)?v:[]}catch{return []}}
function normalizeEmployeeLaptopRecords(records){
  return (Array.isArray(records)?records:[]).map(x=>({
    ...x,
    id:x.id||x.record_id||makeId('EL'),
    branch:String(x.branch||x.branchName||x.branch_name||x.location||x.client||x.customer||'Unassigned').trim(),
    employee:String(x.employee||x.employeeName||x.employee_name||x.staffName||x.staff_name||x.name||x.user||'Unassigned').trim(),
    brand:String(x.brand||x.brandModel||x.brand_model||x.model||x.laptop||x.device||x.product||''),
    serial:String(x.serial||x.serialNumber||x.serial_number||x.serviceTag||x.service_tag||x.assetSerial||'').trim().toUpperCase(),
    shippingDate:x.shippingDate||x.shipping_date||x.dispatchDate||x.dispatch_date||x.issuedDate||x.issued_date||'',
    returnDate:x.returnDate||x.return_date||x.returnReceivedDate||x.return_received_date||x.receivedDate||x.received_date||'',
    phone:String(x.phone||x.phoneNumber||x.phone_number||x.mobile||x.mobileNumber||''),
    courierCharges:x.courierCharges??x.courier_charges??x.shippingCharges??'',
    address:String(x.address||x.employeeAddress||x.employee_address||x.courierLocation||x.courier_location||'')
  }));
}

function laptopRecordTimestamp(record){
  const candidates=[
    record?.updatedAt,record?.updated_at,record?.modifiedAt,record?.modified_at,
    record?.lastUpdated,record?.last_updated,
    ...(Array.isArray(record?.history)?record.history.map(h=>h?.createdAt||h?.created_at||h?.date):[]),
    record?.createdAt,record?.created_at
  ];
  for(const value of candidates){
    if(!value)continue;
    const time=Date.parse(value);
    if(Number.isFinite(time))return time;
  }
  return 0;
}
function dedupeLaptopRecordsKeepLatest(records){
  const chosen=new Map();
  const quality=x=>Object.values(x||{}).filter(v=>v!==null&&v!==undefined&&String(v).trim()!=='').length;
  (Array.isArray(records)?records:[]).forEach((record,index)=>{
    if(!record||typeof record!=='object')return;
    const serial=String(record.serial||record.serialNumber||'').trim().toUpperCase();
    if(!serial)return;
    const candidate={...record,serial};
    const previous=chosen.get(serial);
    if(!previous){chosen.set(serial,{record:candidate,index});return;}
    const newTime=laptopRecordTimestamp(candidate),oldTime=laptopRecordTimestamp(previous.record);
    const newer=newTime>oldTime ||
      (newTime===oldTime && ( (candidate.history?.length||0)>(previous.record.history?.length||0) ||
       ((candidate.history?.length||0)===(previous.record.history?.length||0)&&quality(candidate)>=quality(previous.record))));
    if(newer)chosen.set(serial,{record:candidate,index});
  });
  return [...chosen.values()].sort((a,b)=>a.index-b.index).map(x=>x.record);
}

async function loadCollectionsFromDatabase(){
  const defs=SUPABASE_COLLECTIONS();
  const {data:rows,error}=await supabaseClient
    .from('app_records')
    .select('collection,record_id,data')
    .eq('record_id','all');
  if(error)throw new Error('Could not read app_records. Check SQL policies: '+error.message);
  const byName=new Map((rows||[]).map(r=>[r.collection,r]));

  for(const def of defs){
    const local=safeReadArray(def.key);
    const canonicalRow=byName.get(def.collection);

    // Laptop Register: Supabase is the only source of truth.
    if(def.collection==='laptops'){
      const remote=canonicalRow&&Array.isArray(canonicalRow.data)?canonicalRow.data:[];
      const cleaned=dedupeLaptopRecordsKeepLatest(remote);
      if(remote.length!==cleaned.length){
        const removed=remote.length-cleaned.length;
        laptops=remote;
        // Download a backup before any permanent cleanup.
        if(currentRole==='admin')backupJSON();
        localStorage.setItem(def.key,JSON.stringify(cleaned));
        laptops=cleaned;
        if(currentRole==='admin'&&confirm(
          `Laptop Register contains ${remote.length} records but only ${cleaned.length} unique serial numbers.\\n`+
          `${removed} duplicate record(s) were found.\\n\\n`+
          `A backup download has been started. Keep the latest available record for each serial number and save the cleaned register to Supabase?`
        )){
          await upsertCollection('laptops',cleaned);
          showDatabaseMessage(`Laptop Register cleaned: ${cleaned.length} unique serials; ${removed} duplicates removed.`);
        }else{
          showDatabaseMessage(`Showing ${cleaned.length} unique serials locally. Supabase still has ${remote.length} records; admin confirmation is needed to save cleanup.`,true);
        }
      }else{
        localStorage.setItem(def.key,JSON.stringify(cleaned));
        laptops=cleaned;
      }
      localStorage.removeItem('officeLaptopStock_v1');
      localStorage.removeItem('officeLaptopStock');
      continue;
    }

    const legacyNames=def.collection==='employee_laptops'
      ? ['employelaptops','employeelaptops','employeeLaptops','employee_laptops']
      : def.collection==='employees' ? ['employee','employeelist'] : [];
    const legacyRow=legacyNames.map(n=>byName.get(n)).find(r=>Array.isArray(r?.data)&&r.data.length);
    const row=(canonicalRow&&Array.isArray(canonicalRow.data)&&canonicalRow.data.length)
      ? canonicalRow : (legacyRow||canonicalRow);

    if(row){
      const remote=Array.isArray(row.data)?row.data:[];
      let merged=remote;
      if(!remote.length&&local.length)merged=local;
      else if(remote.length&&local.length){
        const keyOf=x=>String(x?.id||x?.serial||x?.number||x?.reference||
          [x?.branch,x?.employee,x?.brand,x?.shippingDate,x?.returnDate].join('|')||JSON.stringify(x));
        const seen=new Set(remote.map(keyOf));
        merged=[...remote,...local.filter(x=>{const k=keyOf(x);if(seen.has(k))return false;seen.add(k);return true;})];
      }
      localStorage.setItem(def.key,JSON.stringify(merged));
      if(currentRole==='admin'&&merged.length>remote.length)await upsertCollection(def.collection,merged);
    }else{
      if(local.length&&currentRole==='admin')await upsertCollection(def.collection,local);
      else if(currentRole==='employee'||!local.length)localStorage.setItem(def.key,'[]');
    }
  }

  laptops=loadData();
  employees=readStore(EMP_KEY,[]);
  couriers=readStore(COURIER_KEY,[]);
  payrolls=readStore(PAYROLL_KEY,[]);
  customers=loadCustomers();
  employeeLaptops=normalizeEmployeeLaptopRecords(readStore(EMP_LAPTOP_KEY,[]));
  if(currentRole==='admin'&&employeeLaptops.length)writeStore(EMP_LAPTOP_KEY,employeeLaptops);
  quotations=readStore(QUOTE_KEY,[]);
  invoices=readStore(INVOICE_KEY,[]);
  replacements=readStore(REPLACEMENT_KEY,[]);
}

async function refreshApplicationData(){
  const button=$('refreshAppButton');
  if(button){button.disabled=true;button.textContent='Refreshing…';}
  const wasSyncEnabled=remoteSyncEnabled;
  try{
    if(!supabaseClient||!currentRole)throw new Error('Please sign in to the shared database first.');
    remoteSyncEnabled=false;
    await loadCollectionsFromDatabase();
    remoteSyncEnabled=wasSyncEnabled;
    renderAll();
    if(typeof renderDashboardTracking==='function')renderDashboardTracking();
    renderCustomers();
    refreshChallanLaptopOptions();
    refreshCustomerDropdown();
    renderReplacementModule();
    if(typeof renderQuotationRegister==='function')renderQuotationRegister();
    if(typeof renderQuotationTable==='function')renderQuotationTable();
    if(typeof renderChallanTable==='function')renderChallanTable();
    showDatabaseMessage('Refresh complete — latest shared records loaded.');
  }catch(err){
    remoteSyncEnabled=wasSyncEnabled;
    console.error('Manual refresh failed:',err);
    showDatabaseMessage('Refresh failed: '+(err.message||err),true);
    alert('Could not refresh records from Supabase. '+(err.message||err));
  }finally{
    if(button){button.disabled=false;button.textContent='↻ Refresh Data';}
  }
}
async function upsertCollection(collection,data){
  if(!supabaseClient)throw new Error('Supabase is not configured.');
  if(currentRole!=='admin')throw new Error('Only an admin can upload or modify shared records.');
  const previous=remoteSyncQueues[collection]||Promise.resolve();
  const next=previous.catch(()=>{}).then(async()=>{
    const {error}=await supabaseClient.from('app_records').upsert(
      {collection,record_id:'all',data,updated_at:new Date().toISOString()},
      {onConflict:'collection,record_id'}
    );
    if(error)throw error;
  });
  remoteSyncQueues[collection]=next;
  await next;
}
function installStorageSync(){
  if(storageSyncInstalled)return;
  storageSyncInstalled=true;
  const originalSet=Storage.prototype.setItem;
  Storage.prototype.setItem=function(key,value){
    originalSet.call(this,key,value);
    if(this!==window.localStorage||!remoteSyncEnabled||currentRole!=='admin')return;
    const def=SUPABASE_COLLECTIONS().find(x=>x.key===key);
    if(!def)return;
    try{
      const data=JSON.parse(value);
      if(!Array.isArray(data))return;
      upsertCollection(def.collection,data)
        .then(()=>showDatabaseMessage('Saved to Supabase: '+def.collection))
        .catch(err=>showDatabaseMessage('Database save failed for '+def.collection+': '+(err.message||err),true));
    }catch(err){showDatabaseMessage('Could not sync '+def.collection+': '+err.message,true);}
  };
}
async function uploadAllLocalCollections(){
  if(currentRole!=='admin'){alert('Only an admin can sync records to the database.');return;}
  if(!supabaseClient){alert('Supabase is not configured in app.js.');return;}
  if(!confirm('Upload this browser’s current records to Supabase? Existing records in each matching module will be replaced by this browser’s data. Download a backup first.'))return;
  try{
    remoteSyncEnabled=false;
    for(const def of SUPABASE_COLLECTIONS())await upsertCollection(def.collection,safeReadArray(def.key));
    remoteSyncEnabled=true;
    showDatabaseMessage('All current browser records uploaded to Supabase.');
    alert('Upload complete. Check Table Editor → app_records.');
  }catch(err){
    remoteSyncEnabled=true;
    showDatabaseMessage('Upload failed: '+(err.message||err),true);
    alert('Upload failed: '+(err.message||err));
  }
}
async function finishSupabaseLogin(user){
  currentRole=await getCurrentUserRole(user);
  remoteSyncEnabled=false;
  await loadCollectionsFromDatabase();
  installStorageSync();
  remoteSyncEnabled=true;
  $('loginMessage').textContent='';
  $('loginPage').classList.add('hidden');
  $('appShell').classList.remove('hidden');
  $('userBadge').textContent=`Signed in: ${currentRole} (${user.email||''})`;
  document.querySelectorAll('.nav').forEach(b=>b.classList.toggle('hidden',currentRole==='employee'&&b.dataset.view!=='customerFinder'));
  document.querySelectorAll('.admin-only').forEach(el=>el.classList.toggle('hidden',currentRole!=='admin'));
  showView(currentRole==='employee'?'customerFinder':'dashboard');
  renderAll();
  renderDashboardTracking();
  renderCustomers();
  refreshCustomerDropdown();
  renderReplacementModule();
  if(typeof renderQuotationRegister==='function')renderQuotationRegister();
  if(typeof renderChallanTable==='function')renderChallanTable();
  showDatabaseMessage('Connected to Supabase.');
}
async function initializeSupabaseSession(){
  if(!supabaseClient){
    $('loginMessage').textContent='Setup required: add your Supabase Project URL and Publishable key in app.js.';
    return;
  }
  const {data,error}=await supabaseClient.auth.getSession();
  if(error){$('loginMessage').textContent='Could not check Supabase session: '+error.message;return;}
  if(data.session){
    try{await finishSupabaseLogin(data.session.user);}
    catch(err){
      console.error(err);
      $('loginMessage').textContent=err.message||'Could not load your shared database records.';
      await supabaseClient.auth.signOut();
    }
  }
}
/* ===== DOS ELECTRONICS TALLY PRIME INTEGRATION =====
   Uses the existing invoice records. Posting is deliberately manual and admin-only.
   The local Node connector is required on the Windows PC running TallyPrime.
*/
const TALLY_BRIDGE_DEFAULT='http://127.0.0.1:8765';
function tallyBridgeConfig(){return {url:($('tallyBridgeUrl')?.value||TALLY_BRIDGE_DEFAULT).trim().replace(/\/$/,''),token:($('tallyBridgeToken')?.value||'').trim(),company:($('tallyCompanyName')?.value||'').trim()};}


/* ===== PER-LAPTOP MOVEMENT & CUSTOMER HISTORY =====
   Movement entries are stored inside each laptop record (history[]) and therefore
   remain part of the existing laptops collection and its existing Supabase sync.
*/
function allLaptopHistoryRows(){
  const rows=[];
  (laptops||[]).forEach(laptop=>{
    (Array.isArray(laptop.history)?laptop.history:[]).forEach(event=>{
      rows.push({
        ...event,
        laptopId:laptop.id,serial:laptop.serial||'',
        brand:laptop.brand||'',model:laptop.model||'',
        customer:event.party||laptop.holder||'',
        search:[event.action,event.date,event.party,event.reference,event.detail,event.source,laptop.serial,laptop.brand,laptop.model,laptop.supplier].join(' ').toLowerCase()
      });
    });
  });
  return rows.sort((a,b)=>String(b.createdAt||b.date).localeCompare(String(a.createdAt||a.date)));
}
function historyTableHTML(rows){
  if(!rows.length)return '<div class="empty">No movement history found. New stock and status changes will appear here automatically.</div>';
  return '<div class="tablewrap"><table><thead><tr><th>Date</th><th>Activity</th><th>Serial Number</th><th>Brand / Model</th><th>Customer / Supplier</th><th>Document Reference</th><th>From → To</th><th>Details</th></tr></thead><tbody>'+
    rows.map(x=>`<tr><td>${esc(x.date||'—')}</td><td><strong>${esc(x.action||'Movement')}</strong></td><td>${esc(x.serial||'—')}</td><td>${esc([x.brand,x.model].filter(Boolean).join(' ')||'—')}</td><td>${esc(x.customer||'—')}</td><td>${esc(x.reference||'—')}</td><td>${esc([x.fromStatus,x.toStatus].filter(Boolean).join(' → ')||'—')}</td><td style="white-space:normal;min-width:200px">${esc(x.detail||'—')}</td></tr>`).join('')+
    '</tbody></table></div>';
}
function renderLaptopHistory(){
  const host=$('laptopHistoryTable');if(!host)return;
  const q=($('laptopHistorySearch')?.value||'').trim().toLowerCase();
  const type=$('laptopHistoryType')?.value||'';
  const all=allLaptopHistoryRows();
  const rows=all.filter(x=>(!type||x.action===type)&&(!q||x.search.includes(q)));
  const counts=['Stock In','Dispatched','Issued','Sold','Returned to Stock','Sent for Repair','Replacement Sent','Replacement Received'];
  const summary=$('laptopHistorySummary');
  if(summary)summary.innerHTML=counts.map(action=>`<div class="stat"><div class="label">${esc(action)}</div><div class="num">${all.filter(x=>x.action===action).length}</div></div>`).join('');
  host.innerHTML=historyTableHTML(rows);
  renderCustomerLaptopHistory();
  renderSerialLaptopHistory();
}
function renderCustomerLaptopHistory(){
  const host=$('customerLaptopHistoryTable');if(!host)return;
  const q=($('customerHistorySearch')?.value||'').trim().toLowerCase();
  if(!q){host.innerHTML='<div class="empty">Enter a customer or company name to view their laptop history.</div>';return;}
  const rows=allLaptopHistoryRows().filter(x=>String(x.customer||'').toLowerCase().includes(q));
  host.innerHTML=historyTableHTML(rows);
}
function renderSerialLaptopHistory(){
  const host=$('serialLaptopHistoryTable');if(!host)return;
  const q=($('serialHistorySearch')?.value||'').trim().toUpperCase();
  if(!q){host.innerHTML='<div class="empty">Enter a laptop serial number to view its complete timeline.</div>';return;}
  const laptop=laptops.find(x=>String(x.serial||'').toUpperCase()===q);
  if(!laptop){host.innerHTML='<div class="empty">No laptop found with this serial number.</div>';return;}
  const rows=(Array.isArray(laptop.history)?laptop.history:[]).map(event=>({...event,serial:laptop.serial,brand:laptop.brand,model:laptop.model,customer:event.party||laptop.holder||''}));
  host.innerHTML=`<div class="notice"><strong>${esc(laptop.serial)}</strong> · ${esc([laptop.brand,laptop.model].filter(Boolean).join(' '))} · Current status: ${esc(laptop.status||'Unknown')} · Current holder: ${esc(laptop.holder||'—')}</div>`+historyTableHTML(rows);
}

/* ===== CROSS-MODULE TRANSACTION TRACKING =====
   Read-only ledger built from existing module records. No duplicate business records. */
function transactionFlowRecords(){
  const rows=[];
  const challans=readStore('dosElectronicsDeliveryChallans_v1',[]);
  const add=(stage,date,ref,party,serial,detail,amount,status,searchExtra='')=>rows.push({stage,date:date||'',ref:ref||'—',party:party||'—',serial:serial||'—',detail:detail||'',amount:Number(amount)||0,status:status||'Recorded',search:[stage,date,ref,party,serial,detail,status,searchExtra].join(' ').toLowerCase()});
  (invoices||[]).filter(x=>x.type==='purchase').forEach(x=>add('Purchase',x.date,x.number,x.partyName,(x.items||[]).map(i=>i.serial||'').filter(Boolean).join(', '),`Purchase invoice · ${x.items?.length||0} line(s)`,x.amounts?.total,x.tallyStatus||'Tally pending',x.reference));
  (laptops||[]).forEach(x=>{
    (Array.isArray(x.history)?x.history:[]).forEach(h=>add('Laptop Movement',h.date,h.reference||h.action,h.party||x.holder,x.serial,h.detail||h.action,0,h.toStatus||h.action,[x.id,x.brand,x.model,h.source].join(' ')));
    const purchase=(invoices||[]).find(i=>i.type==='purchase'&&String(i.number||'').toLowerCase()===String(x.invoice||'').toLowerCase());
    add('Stock In',x.purchaseDate,x.invoice||'Stock record',x.supplier,x.serial,[x.id,x.brand,x.model,x.specs].filter(Boolean).join(' · '),x.purchasePrice,x.status||'In Stock',purchase?.number||'');
  });
  (quotations||[]).forEach(x=>add('Quotation',x.date,x.number,x.customerName,'',(x.items||[]).map(i=>i.description).join(', '),x.amounts?.total,'Quotation only · stock unchanged',x.customerId));
  challans.forEach(x=>add('Delivery Challan',x.date,x.number,x.customer,x.serial,[x.description,x.shipment,x.status].filter(Boolean).join(' · '),x.amount,x.status||'Dispatched',[x.laptopId,x.customerId].join(' ')));
  (invoices||[]).filter(x=>x.type==='sales').forEach(x=>add('Sales Invoice',x.date,x.number,x.partyName,'',(x.items||[]).map(i=>i.description).join(', '),x.amounts?.total,`Payment ${x.status||'Unpaid'} · Tally ${x.tallyStatus||'pending'}`,x.reference+' '+x.deliveryNote+' '+x.partyId));
  (invoices||[]).filter(x=>Number(x.paid)>0).forEach(x=>add('Payment',x.date,x.number,x.partyName,'',`Amount received / paid against ${x.type} invoice`,x.paid,`${x.status||'Partially Paid'} · Balance ${Number(x.balance||0).toFixed(2)}`,x.reference));
  (couriers||[]).forEach(x=>add('Courier',x.dispatchDate,x.tracking,x.recipient,'',[x.company,x.status,x.notes].filter(Boolean).join(' · '),0,x.status||'Booked'));
  return rows.sort((a,b)=>String(b.date).localeCompare(String(a.date)));
}
function renderTransactionFlow(){
  const host=$('transactionFlowTable');if(!host)return;
  const q=($('transactionSearch')?.value||'').trim().toLowerCase(),type=$('transactionTypeFilter')?.value||'';
  const all=transactionFlowRecords(),rows=all.filter(x=>(!type||x.stage===type)&&(!q||x.search.includes(q)));
  const stages=['Purchase','Stock In','Quotation','Delivery Challan','Sales Invoice','Payment','Courier'];
  $('transactionFlowSummary').innerHTML=stages.map(stage=>`<div class="stat"><div class="label">${stage}</div><div class="num">${all.filter(x=>x.stage===stage).length}</div></div>`).join('');
  host.innerHTML=rows.length?'<div class="tablewrap"><table><thead><tr><th>Stage</th><th>Date</th><th>Document / Reference</th><th>Party</th><th>Serial / Item</th><th>Details</th><th>Amount (₹)</th><th>Status</th></tr></thead><tbody>'+rows.map(x=>`<tr><td><b>${esc(x.stage)}</b></td><td>${esc(x.date||'—')}</td><td>${esc(x.ref)}</td><td>${esc(x.party)}</td><td>${esc(x.serial)}</td><td style="white-space:normal;min-width:190px">${esc(x.detail)}</td><td>${money(x.amount)}</td><td>${esc(x.status)}</td></tr>`).join('')+'</tbody></table></div>':'<div class="empty">No transactions match this search. Create records in the existing modules first.</div>';
}
function refreshInvoiceReferenceOptions(){
  const list=$('invoiceReferenceOptions');if(!list)return;
  const refs=[...(quotations||[]).map(x=>x.number),...readStore('dosElectronicsDeliveryChallans_v1',[]).map(x=>x.number),...(invoices||[]).filter(x=>x.type==='purchase').map(x=>x.number)];
  list.innerHTML=[...new Set(refs.filter(Boolean))].map(x=>`<option value="${escAttr(x)}"></option>`).join('');
}
function refreshInvoiceLaptopOptions(){const el=$('invoiceLaptopPicker');if(!el)return;const old=el.value;const available=(laptops||[]).filter(x=>['In Stock','Dispatched','Issued'].includes(String(x.status||'').trim()));el.innerHTML='<option value="">Select laptop by serial number</option>'+available.map(x=>`<option value="${escAttr(x.id)}">${esc(x.serial||'No Serial')} · ${esc([x.brand,x.model].filter(Boolean).join(' '))} · ${esc(x.status||'')}</option>`).join('');if(available.some(x=>x.id===old))el.value=old;}
function addSelectedLaptopToInvoice(){const id=$('invoiceLaptopPicker')?.value;if(!id){alert('Select a laptop from the Laptop Register first.');return;}const laptop=laptops.find(x=>x.id===id);if(!laptop)return;const serial=String(laptop.serial||'').trim();if(serial&&invoiceItems.some(x=>String(x.details||'').includes(serial))){alert('This laptop serial number is already added to the invoice.');return;}invoiceItems.push({description:[laptop.brand,laptop.model,laptop.generation].filter(Boolean).join(' ')||'Laptop',details:[serial?'Serial No.: '+serial:'',laptop.specs||''].filter(Boolean).join(' · '),hsn:'',qty:1,unit:'nos',rate:Number(laptop.sellingPrice)||0,gstRate:18});renderInvoiceItems();$('invoiceLaptopPicker').value='';}
function loadInvoiceFromQuotation(){if($('invoiceType').value!=='sales'){alert('Quotation details can be loaded into a Sales Invoice.');return;}const ref=$('invoiceReference').value.trim();if(!ref){alert('Enter or select a quotation number in Reference No. first.');return;}const q=(quotations||[]).find(x=>String(x.number||'').toLowerCase()===ref.toLowerCase());if(!q){alert('No saved quotation was found with number '+ref+'.');return;}const c=customers.find(x=>x.id===q.customerId)||customers.find(x=>String(x.name||'').toLowerCase()===String(q.customerName||'').toLowerCase());if(c){$('invoiceParty').value=c.id;$('invoicePartyAddress').value=q.customerAddress||c.address||'';$('invoicePartyGSTIN').value=q.customerGSTIN||c.gstin||'';const st=stateFromGSTIN($('invoicePartyGSTIN').value);$('invoiceBuyerState').value=st.name;$('invoiceBuyerStateCode').value=st.code;if(st.code)setInvoiceTaxTypeFromState();}else{$('invoicePartyAddress').value=q.customerAddress||'';$('invoicePartyGSTIN').value=q.customerGSTIN||'';}if(q.taxType)$('invoiceTaxType').value=q.taxType;invoiceItems=(q.items||[]).map(v=>({description:v.description||'',details:'',hsn:'',qty:Number(v.qty)||1,unit:'nos',rate:Number(v.rate)||0,gstRate:18}));if(!invoiceItems.length)invoiceItems=[{description:'',details:'',hsn:'',qty:1,unit:'nos',rate:0,gstRate:18}];$('invoiceReference').value=q.number||ref;$('invoiceReferenceDate').value=q.date||'';renderInvoiceItems();alert('Quotation details loaded. Verify HSN/SAC, GST rates and final prices before saving the tax invoice.');}
function loadInvoiceFromDeliveryChallan(){
  if($('invoiceType').value!=='sales'){alert('Delivery Challan details can be loaded into a Sales Invoice.');return;}
  const ref=$('invoiceReference').value.trim();if(!ref){alert('Enter or select a Delivery Challan number in Reference No. first.');return;}
  const rows=readStore('dosElectronicsDeliveryChallans_v1',[]),dc=rows.find(x=>String(x.number||'').toLowerCase()===ref.toLowerCase());
  if(!dc){alert('No saved Delivery Challan was found with number '+ref+'. The reference may be a quotation number instead.');return;}
  const customer=customers.find(c=>c.id===dc.customerId)||customers.find(c=>String(c.name||'').toLowerCase()===String(dc.customer||'').toLowerCase());
  if(customer){$('invoiceParty').value=customer.id;$('invoicePartyAddress').value=dc.address||customer.address||'';$('invoicePartyGSTIN').value=customer.gstin||'';const st=stateFromGSTIN(customer.gstin);$('invoiceBuyerState').value=st.name;$('invoiceBuyerStateCode').value=st.code;setInvoiceTaxTypeFromState();}
  else{$('invoicePartyAddress').value=dc.address||'';}
  $('invoiceReference').value=dc.number||ref;$('invoiceReferenceDate').value=dc.date||'';$('invoiceDeliveryNote').value=dc.number||'';$('invoiceDeliveryNoteDate').value=dc.date||'';$('invoiceDestination').value=dc.shipTo||'';$('invoiceDispatchedThrough').value=dc.shipment||'';
  invoiceItems=[{description:dc.description||'Laptop / Computer',details:dc.serial?'Serial No.: '+dc.serial:'',hsn:'',qty:Number(dc.quantity)||1,unit:'nos',rate:Number(dc.rate)||0,gstRate:18}];renderInvoiceItems();alert('Delivery Challan details loaded. Verify HSN/SAC, rate and GST rate before saving the invoice.');
}

document.querySelectorAll('.nav[data-view="invoices"]').forEach(b=>b.addEventListener('click',refreshInvoiceReferenceOptions));

function tallyStatusLabel(x){const s=String(x.tallyStatus||'pending').toLowerCase();return s==='synced'?'Synced':s==='failed'?'Failed':'Pending';}
function tallyEsc(v){return String(v??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&apos;'}[c]));}
function renderTallyCentre(){
  if(!$('tallyTransactionTable'))return;
  const type=$('tallyTypeFilter')?.value||'',status=$('tallyStatusFilter')?.value||'';
  const rows=invoices.filter(x=>(!type||x.type===type)&&(!status||String(x.tallyStatus||'pending').toLowerCase()===status));
  const pending=invoices.filter(x=>!x.tallyStatus||x.tallyStatus==='pending').length;
  const synced=invoices.filter(x=>x.tallyStatus==='synced').length;
  const failed=invoices.filter(x=>x.tallyStatus==='failed').length;
  $('tallyPendingCount').textContent=pending;$('tallySyncedCount').textContent=synced;$('tallyFailedCount').textContent=failed;
  $('tallyTransactionTable').innerHTML=rows.length?'<div class="tablewrap"><table><thead><tr><th>Date</th><th>Type</th><th>Invoice No.</th><th>Party</th><th>Total (₹)</th><th>Status</th><th>Tally Voucher</th><th>Message</th><th>Action</th></tr></thead><tbody>'+rows.map(x=>{
    const st=tallyStatusLabel(x),canSend=st!=='Synced';
    return `<tr><td>${esc(x.date||'')}</td><td>${esc(x.type==='sales'?'Sales':'Purchase')}</td><td>${esc(x.number||'')}</td><td>${esc(x.partyName||'')}</td><td>${money(x.amounts?.total||0)}</td><td><b style="color:${st==='Synced'?'#08784e':st==='Failed'?'#b42318':'#9a6700'}">${st}</b></td><td>${esc(x.tallyVoucherNo||'—')}</td><td style="white-space:normal;min-width:180px">${esc(x.tallyMessage||'')}</td><td><button class="${canSend?'primary':'light'}" ${canSend?'':'disabled'} type="button" onclick="sendInvoiceToTally('${escAttr(x.id)}')">${st==='Failed'?'Retry':'Send to Tally'}</button></td></tr>`;
  }).join('')+'</tbody></table></div>':'<div class="empty">No invoices match this filter. Create a purchase or sales invoice first.</div>';
}
async function testTallyConnector(){
  const c=tallyBridgeConfig(),msg=$('tallyConnectionMessage');
  if(!c.token){msg.textContent='Enter the connector token from tally-bridge/.env first.';return;}
  msg.textContent='Checking local connector and TallyPrime...';
  try{const r=await fetch(c.url+'/api/health',{headers:{'x-bridge-token':c.token}});const d=await r.json();if(!r.ok||!d.ok)throw new Error(d.error||'Connector is not ready');
    $('tallyConnectorState').textContent=d.tally==='connected'?'Connected':'Connector ready';
    msg.textContent=d.tally==='connected'?'Connector is running and TallyPrime responded. Company: '+(d.company||'Not reported'):'Connector is running, but TallyPrime did not respond. Open TallyPrime and enable HTTP server on port 9000.';
  }catch(e){$('tallyConnectorState').textContent='Offline';msg.textContent='Connection failed: '+e.message+'. Start the local connector and make sure TallyPrime is open.';}
}
async function sendInvoiceToTally(id){
  if(currentRole!=='admin'){alert('Only an admin can post vouchers to Tally.');return;}
  const x=invoices.find(v=>v.id===id);if(!x)return;
  if(x.tallyStatus==='synced'){alert('This invoice is already marked as synced. Duplicate posting is blocked.');return;}
  if(!confirm(`Send ${x.type.toUpperCase()} invoice ${x.number} for ₹${Number(x.amounts?.total||0).toFixed(2)} to TallyPrime?\n\nEnsure the company and ledger masters are correct.`))return;
  const c=tallyBridgeConfig();if(!c.token||!c.company){alert('Enter connector token and exact Tally company name, then test the connection.');return;}
  x.tallyStatus='pending';x.tallyMessage='Sending to local Tally connector...';writeStore(INVOICE_KEY,invoices);renderTallyCentre();
  try{
    const r=await fetch(c.url+'/api/import-invoice',{method:'POST',headers:{'Content-Type':'application/json','x-bridge-token':c.token},body:JSON.stringify({company:c.company,invoice:x})});
    const d=await r.json();if(!r.ok||!d.ok)throw new Error(d.error||'Tally import failed');
    x.tallyStatus='synced';x.tallyVoucherNo=d.voucherNo||x.number;x.tallyMessage=d.message||'Imported successfully';x.tallySyncedAt=new Date().toISOString();
    writeStore(INVOICE_KEY,invoices);showDatabaseMessage('Tally voucher imported: '+x.number);alert('Tally import successful for '+x.number+'. Verify the voucher in Tally Day Book before proceeding.');
  }catch(e){x.tallyStatus='failed';x.tallyMessage=e.message||String(e);x.tallyFailedAt=new Date().toISOString();writeStore(INVOICE_KEY,invoices);alert('Tally import failed: '+x.tallyMessage+'\n\nCorrect the connector, company or ledger configuration and retry.');}
  renderTallyCentre();
}
function openTallyCentre(){if(currentRole!=='admin')return;renderTallyCentre();}
document.querySelectorAll('.nav[data-view="tally"]').forEach(b=>b.addEventListener('click',openTallyCentre));

initializeSupabaseSession();

// Initialize invoice module on first load.
if($('invoiceType')){refreshInvoicePartyOptions();resetInvoiceForm();renderInvoices();renderDashboardTracking();refreshInvoiceReferenceOptions();}
