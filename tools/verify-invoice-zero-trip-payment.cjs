'use strict';
const fs=require('node:fs'),vm=require('node:vm'),assert=require('node:assert/strict'),path=require('node:path');
const fields=new Map(),writes=[],outputs=[],timers=[],storage=new Map();let saves=0;
const vendor='android/app/src/main/assets/vendor/jspdf.umd.min.js';
const libPath=process.env.INVOICE_TEST_JSPDF || (fs.existsSync(vendor)?path.resolve(vendor):'');
const library=libPath?require(libPath):null;
const context=vm.createContext({console,TextEncoder,setTimeout:fn=>timers.push(fn),clearTimeout,confirm:()=>true,
 document:{addEventListener(){},getElementById:id=>fields.get(id)||null,querySelectorAll(){return[];}},
 window:{location:{},addEventListener(){},open:()=>({close(){}}),jspdf:{jsPDF:function(options){if(!library)return {setCharSpace(){},setFont(){},setFontSize(s){this.size=s;},getTextWidth(v){return String(v).length*this.size/3/2.835;}};const doc=new library.jsPDF(options);doc.save=name=>outputs.push({name,bytes:Buffer.from(doc.output('arraybuffer')),doc});return doc;}}},
 localStorage:{getItem:k=>storage.get(k)||null,setItem:(k,v)=>storage.set(k,v),removeItem:k=>storage.delete(k)}});
const run=s=>vm.runInContext(s,context);
for(const f of ['app','sale-invoice','trip-receipt','credit-receipt'])run(fs.readFileSync('organized/js/'+f+'.js','utf8'));
const state=run('AppState'),renderer=run('SaleInvoice.thermalDocument'),tripReceipt=run('TripReceipt'),credit=run('CreditReceipt');
Object.assign(state.config,{company_name:'PRUEBA',company_slogan:'',company_logo:'',company_phone:'',company_rfc:''});
run('showToast=()=>{};closeModal=()=>{};renderPage=()=>{};loadExactPdfFontFiles=async()=>null;');
state.saveUserData=async()=>{saves++;};
const invoice={type:'invoice',__backendId:'inv-zero',sale_id:'sale-zero',invoice_number:'PRUEBA-0',client_name:'Cliente de prueba',payment_type:'credito',payment_status:'pendiente',sale_total:0,subtotal:0,tax:0,date:'2026-12-29T12:00:00Z',items:[{material_name:'Arena',quantity:1,price:0,subtotal:0}]};
const sale={...invoice,type:'sale',__backendId:'sale-zero',invoice_id:'inv-zero'};
const trip={type:'direct_trip',__backendId:'trip-zero',invoice_number:'V-0',date:invoice.date,source_company:'Compañía prueba',driver_name:'Chofer prueba',vehicle_plate:'PRUEBA',meters:6,destination_client:'Cliente prueba',trip_amount:0,amount_paid:0,payment_status:'pendiente'};
const paidZero={...trip,payment_status:'pagado'};
state.data=[invoice,sale,trip];const baseline=JSON.stringify(state.data);
const capture=(builder,mode)=>builder(mode==='thermal_58'?58:80,(v,s)=>String(v).length*s*.5).blocks.flatMap(b=>b.commands).filter(c=>c.type==='text').map(c=>c.value).join('\n');
const originalPDF=renderer.pdfBatch,originalBytes=renderer.bluetoothBytes;
renderer.pdfBatch=async(builders,mode)=>{outputs.push({mode,contents:builders.map(b=>capture(b,mode))});};
renderer.bluetoothBytes=async builder=>{outputs.push({mode:state.config.bluetooth_print_mode,contents:[capture(builder,state.config.bluetooth_print_mode)]});return new Uint8Array([29,86,66,0]);};
context.captureWrite=bytes=>writes.push(bytes);run('BluetoothPrinter.writeBytes=async bytes=>captureWrite(bytes);BluetoothPrinter.printText=async()=>{throw new Error("El formato antiguo no debe usarse");};');
(async()=>{
  for(const mode of ['standard','thermal_58','thermal_80']){
    const html=await run('SaleInvoice').html(invoice,mode);
    assert(html.includes('PAGO A CRÉDITO - PENDIENTE'));assert(!html.includes('PAGO COMPLETADO'));assert(!html.includes('GRACIAS POR SU PAGO'));
    const htmlPaid=await run('SaleInvoice').html({...invoice,payment_status:'pagada'},mode);assert(htmlPaid.includes('PAGO COMPLETADO'));
  }
  assert.equal(credit.invoiceModels([invoice],true)[0].kind,'invoices');assert.equal(tripReceipt.money(trip).status,'PENDIENTE');assert.equal(tripReceipt.money(paidZero).status,'PAGADO');
  for(const mode of ['thermal_58','thermal_80']){
    state.config.printer_type=mode;await context.printDirectTripInvoice(trip.__backendId);assert(outputs.at(-1).contents[0].includes('ESTADO: PENDIENTE'));
    await credit.downloadInvoices([invoice],true,mode);assert(outputs.at(-1).contents[0].includes('ESTADO: PENDIENTE'));assert(!outputs.at(-1).contents[0].includes('DEUDA LIQUIDADA'));
  }
  assert.equal(JSON.stringify(state.data),baseline);
  for(const mode of ['thermal_58','thermal_80']) for(const bluetooth of [false,true]) for(const method of ['cheque','transferencia','deposito','efectivo']){
    const paidTrip={...trip,__backendId:'trip-paid',invoice_number:'V-PAGO',trip_amount:1000,amount_paid:200,payments:[{date:'2026-12-28T12:00:00Z',amount:200,method:'efectivo',notes:'Caja'}]};
    state.data=[paidTrip];state.config.printer_type=bluetooth?'bluetooth':mode;state.config.bluetooth_print_mode=mode;
    for(const [id,value] of Object.entries({paymentAmount:'800',paymentMethod:method,paymentNotes:'Banco prueba'}))fields.set(id,{value});
    const beforeSaves=saves,beforeWrites=writes.length,beforeOutputs=outputs.length;
    await context.saveDirectTripPayment({preventDefault(){}},paidTrip.__backendId);assert.equal(saves,beforeSaves+1);assert.equal(paidTrip.amount_paid,1000);assert.equal(paidTrip.payment_status,'pagado');assert.equal(timers.length,1);
    await timers.shift()();await Promise.resolve();await Promise.resolve();
    assert.equal(outputs.length,beforeOutputs+1,'Debe mandar exactamente un diseño nuevo');
    assert.equal(writes.length-beforeWrites,bluetooth?1:0);
    const contents=outputs.at(-1).contents[0];for(const value of ['FACTURA VIAJE DIRECTO','V-PAGO','ESTADO: PAGADO','Pago recibido:','800.00',method.toUpperCase(),'Banco prueba','CONFIRMACIÓN DE ENTREGA'])assert(contents.includes(value),value);
    assert(!contents.includes('Método: EFECTIVO /'));assert.equal(paidTrip.payments.length,2);
  }
  // Partial payment, exact amount collected and balance.
  const partial={...trip,__backendId:'partial',invoice_number:'V-PARCIAL',trip_amount:1000,amount_paid:300,payments:[{date:invoice.date,amount:300,method:'cheque',notes:'Banco prueba'}]};
  state.data=[partial];state.config.printer_type='thermal_58';await context.printDirectTripPaymentReceipt(partial,300,'cheque','Banco prueba');const content=outputs.at(-1).contents[0];for(const value of ['ESTADO: PAGO PARCIAL','300.00','700.00','CHEQUE'])assert(content.includes(value),value);
  renderer.pdfBatch=originalPDF;renderer.bluetoothBytes=originalBytes;
  if(library){
    for(const mode of ['thermal_58','thermal_80']){
      state.config.printer_type=mode;await context.printDirectTripPaymentReceipt(partial,300,'cheque','Banco prueba');const output=outputs.at(-1);assert(output.doc);assert.equal(output.doc.getNumberOfPages(),1);assert(Math.abs(output.doc.internal.pageSize.getWidth()-(mode==='thermal_58'?58:80))<.1);
      if(process.env.INVOICE_TEST_OUTPUT){fs.mkdirSync(process.env.INVOICE_TEST_OUTPUT,{recursive:true});fs.writeFileSync(path.join(process.env.INVOICE_TEST_OUTPUT,output.name),output.bytes);}
    }
  }
  console.log('Facturas de cero pendientes y pagos de Viaje Directo: diseño nuevo, métodos de pago, abonos, 58/80 mm y Bluetooth verificados.');
})().catch(error=>{console.error(error);process.exitCode=1;});
