/*
 * SPDX-FileCopyrightText: 2026 ElixirOffice contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */
(function (window) {
 'use strict';
 var script = document.currentScript.src, base = new URL('.', script).href;
 var formats = {docx:65,doc:66,odt:67,rtf:68,txt:69,docm:75,dotx:76,pptx:129,ppt:130,odp:131,ppsx:132,potx:135,xlsx:257,xls:258,ods:259,csv:260,xlsm:261,xltx:262,json:2056,doct:8193,xlst:8194,pptt:8195};
 function error(code,message) { var e=new Error(message); e.code=code; return e; }
 function passwordError(){return error('password-options','Invalid document password options');}
 function passwordOption(value){
  if(value===undefined)return;
  if(typeof value!=='string'||!value.length||value.length>255||/[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]/.test(value))throw passwordError();
  for(var i=0;i<value.length;i++){
   var code=value.charCodeAt(i);
   if(code>=0xd800&&code<=0xdbff){var next=value.charCodeAt(++i);if(!(next>=0xdc00&&next<=0xdfff))throw passwordError();}
   else if(code>=0xdc00&&code<=0xdfff)throw passwordError();
  }
 }
 function isOdfEnvelope(bytes) {
  if (bytes.length<4 || bytes[0]!==0x50 || bytes[1]!==0x4b || bytes[2]!==0x03 || bytes[3]!==0x04) return false;
  var floor=Math.max(0,bytes.length-65557),end=-1;
  for (var at=bytes.length-22;at>=floor;at--) {
   if (bytes[at]===0x50&&bytes[at+1]===0x4b&&bytes[at+2]===0x05&&bytes[at+3]===0x06&&at+22+(bytes[at+20]|bytes[at+21]<<8)===bytes.length) { end=at; break; }
  }
  if (end<0) return false;
  var count=bytes[end+10]|bytes[end+11]<<8,offset=bytes[end+16]|bytes[end+17]<<8|bytes[end+18]<<16|bytes[end+19]<<24;
  if (count!==3 || offset+ (bytes[end+12]|bytes[end+13]<<8|bytes[end+14]<<16|bytes[end+15]<<24) > end) return false;
  var names=[],at=offset;
  for (var i=0;i<count;i++) {
   if (at+46>bytes.length || bytes[at]!==0x50||bytes[at+1]!==0x4b||bytes[at+2]!==0x01||bytes[at+3]!==0x02) return false;
   var nl=bytes[at+28]|bytes[at+29]<<8;names.push(String.fromCharCode.apply(null,bytes.subarray(at+46,at+46+nl)));
   at+=46+nl+(bytes[at+30]|bytes[at+31]<<8)+(bytes[at+32]|bytes[at+33]<<8);
  }
  names.sort();
  return names[0]==='META-INF/manifest.xml'&&names[1]==='encrypted-package'&&names[2]==='mimetype';
 }
 async function convert(input,from,to,options) {
  options=options||{};
  passwordOption(options.openPassword);passwordOption(options.savePassword);
  if(options.savePassword!==undefined&&['docx','xlsx','pptx','odt','ods','odp'].indexOf(to)<0)throw passwordError();
  if (!formats[from] || !formats[to]) throw error('format','Unsupported conversion format');
  if (!(input instanceof Uint8Array) && !(input instanceof ArrayBuffer)) throw error('input','Expected document bytes');
  if (options.signal && options.signal.aborted) throw error('cancelled','Conversion cancelled');
  var runtime=new URL(options.runtime || 'runtime/f77735e26e75-ebce3cfc1c14-st/',base);
  if (!runtime.pathname.endsWith('/')) runtime.pathname += '/';
  if (runtime.origin !== window.location.origin) throw error('runtime','Conversion runtime must be same-origin');
  var bytes=new Uint8Array(input instanceof ArrayBuffer?input.slice(0):input.slice()),files=[];
  if (!bytes.length) throw error('input','Document is empty');
  if (['odt','ods','odp'].indexOf(from)>=0 && isOdfEnvelope(bytes)) {
   if (options.openPassword===undefined) throw error('password-required','This document is password-protected');
   var bridge=window.eoDesktop || (window.parent && window.parent.eoDesktop);
   if (!bridge || typeof bridge.odfEnvelope!=='function') throw error('unsupported-encryption','This document uses an encryption this build cannot open');
   try { bytes=new Uint8Array(await bridge.odfEnvelope(bytes,options.openPassword)); }
   catch(e) {
    var message=e && e.message ? String(e.message).replace(/^Error invoking remote method '[^']*':\s*(Error:\s*)?/,'') : '';
    if (e && (e.code==='password-incorrect' || /password is incorrect/i.test(message))) throw error('password-incorrect',message||'The password is incorrect');
    throw error('conversion',message||'The document could not be decrypted');
   }
   options=Object.assign({},options);delete options.openPassword;
  }
  var fonts=window.EOWasmFonts;
  if (!fonts) throw error('font','Shared font service is unavailable');
  var preparation=fonts.prepareFS({FS:{mkdirTree:function(){},writeFile:function(path,data){files.push({path:path,bytes:data.slice()});}}},options.fontNames||[]);
  var prepared=await new Promise(function(resolve,reject){
   function cancel(){cleanup();reject(error('cancelled','Conversion cancelled'));}
   function cleanup(){if(options.signal)options.signal.removeEventListener('abort',cancel);}
   if(options.signal)options.signal.addEventListener('abort',cancel,{once:true});
   preparation.then(function(result){cleanup();resolve(result);},function(e){cleanup();reject(e);});
  });
  if (options.signal && options.signal.aborted) throw error('cancelled','Conversion cancelled');
  return new Promise(function(resolve,reject){
   var worker=new Worker(new URL('worker.js',base)),done=false;
   function finish(err,result) {
    if(done)return;done=true;worker.terminate();
    if(options.signal)options.signal.removeEventListener('abort',cancel);
    err?reject(err):resolve(result);
   }
   function cancel(){finish(error('cancelled','Conversion cancelled'));}
   if(options.signal)options.signal.addEventListener('abort',cancel,{once:true});
   worker.onerror=function(e){finish(error('worker',e.message||'Conversion worker failed'));};
   worker.onmessage=function(e){
    var data=e.data;
    if(data.progress){try{if(options.onProgress)options.onProgress(data.progress);}catch(e){finish(error('progress',e.message));}return;}
    if(data.error){var failure=error(data.code||'conversion',data.error);failure.nativeStatus=data.nativeStatus;finish(failure);return;}
    var output=new Uint8Array(data.bytes);
    output.resources=data.resources;output.stats=Object.assign({},data.stats,{fontBytes:prepared.bytes,fontFiles:files.length-1});
    finish(null,output);
   };
   try{worker.postMessage({bytes:bytes,from:from,to:to,runtime:runtime.href,files:files,resources:options.resources||[],csv:options.csv,openPassword:options.openPassword,savePassword:options.savePassword},[bytes.buffer].concat(files.map(function(f){return f.bytes.buffer;})));}catch(e){finish(error('input','Conversion input cannot be sent to a worker'));}
  });
 }
 window.EOWasmConvert={convert:convert,formats:formats,validatePassword:passwordOption};
})(window);
