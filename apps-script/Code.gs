var C = {
  ID: '12-WGsFJjhQUCBc0QoYqaiKR-HTHvyukCUY45G10z1a8',
  V: 382852765, S: 1504182605, A: 1896578438,
  DIAS: 21, SEGUNDOS: 10, MAX_VEHICULOS: 50, PAQUETE_IMPRESIONES: 10000, PRECIO_PAQUETE_HNL: 2000
};

var H = {
  V: ['ID_PUBLICACION','TIPO_VEHICULO','MARCA','MODELO','AÑO','PRECIO_HNL','DESCRIPCION','FOTO_FRONTAL_URL','FOTO_TRASERA_URL','FOTO_LATERAL_IZQUIERDA_URL','FOTO_LATERAL_DERECHA_URL','FOTO_PRINCIPAL_URL','DEPARTAMENTO','MUNICIPIO','WHATSAPP','HASH_CONTRASENA','FECHA_PUBLICACION','FECHA_VENCIMIENTO','ESTADO','FECHA_ACTUALIZACION','OBSERVACIONES_ADMIN'],
  S: ['ID_SERVICIO','TIPO_SERVICIO','NOMBRE_COMERCIAL','DESCRIPCION','ESPECIALIDADES','DEPARTAMENTO','MUNICIPIO','DIRECCION_REFERENCIA','TELEFONO','WHATSAPP','HORARIOS','COBERTURA','FOTO_LOGO_URL','FOTOS_ADICIONALES_URLS','URL_DESTINO','PLAN_MEMBRESIA','FECHA_INICIO_MEMBRESIA','FECHA_FIN_MEMBRESIA','ESTADO','FECHA_REGISTRO','OBSERVACIONES_ADMIN'],
  A: ['ID_ANUNCIO','TIPO_ESPACIO','NOMBRE_ANUNCIO','CLIENTE','FORMATO','URL_IMAGEN_VIDEO','TEXTO_ANUNCIO','URL_DESTINO','FECHA_INICIO','FECHA_FINAL','MODALIDAD_PAQUETE','PRECIO_HNL','IMPRESIONES_CONTRATADAS','IMPRESIONES_VALIDAS','CLICS','POSICION_BOTONERA','ESTADO','ULTIMA_IMPRESION','OBSERVACIONES']
};

function out(x) { return ContentService.createTextOutput(JSON.stringify(x)).setMimeType(ContentService.MimeType.JSON); }
function db() { return SpreadsheetApp.openById(C.ID); }
function sh(gid) {
  var a=db().getSheets();
  for(var i=0;i<a.length;i++) if(a[i].getSheetId()==gid) return a[i];
  throw new Error('No se encontró la hoja '+gid);
}
function table(gid,headers) {
  var s=sh(gid), n=s.getLastColumn();
  if(!n) throw new Error('La hoja no tiene encabezados');
  var h=s.getRange(1,1,1,n).getDisplayValues()[0].map(function(x){return String(x).trim();}), p={};
  h.forEach(function(x,i){p[x]=i;});
  headers.forEach(function(x){if(p[x]===undefined) throw new Error('Falta columna: '+x);});
  var r=s.getLastRow()>1?s.getRange(2,1,s.getLastRow()-1,n).getValues():[];
  return {s:s,h:h,p:p,r:r};
}
function obj(row,p){var x={};Object.keys(p).forEach(function(k){x[k]=row[p[k]];});return x;}
function val(x){return String(x==null?'':x).trim();}
function norm(x){return val(x).normalize('NFD').replace(/[\u0300-\u036f]/g,'').toUpperCase();}
function active(x){return ['ACTIVO','ACTIVE','PUBLICADO','VIGENTE','DISPONIBLE','SI','1'].indexOf(norm(x))>=0;}
function date(x){if(x instanceof Date&&!isNaN(x.getTime()))return x;if(!x)return null;var d=new Date(x);return isNaN(d.getTime())?null:d;}
function cell(t,row,col,value){t.s.getRange(row,t.p[col]+1).setValue(value);}
function hash(password,salt){var b=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,salt+':'+password,Utilities.Charset.UTF_8);return salt+':'+b.map(function(x){return ('0'+((x+256)%256).toString(16)).slice(-2);}).join('');}
function checkPassword(password,saved){var a=val(saved).split(':');return a.length===2&&hash(password,a[0])===saved;}
function makeId(prefix,ids){var max=0;ids.forEach(function(x){var m=val(x).match(new RegExp('^'+prefix+'(\\d+)$'));if(m)max=Math.max(max,Number(m[1]));});return prefix+('000000'+(max+1)).slice(-6);}
function param(e,k,d){return e&&e.parameter&&e.parameter[k]?e.parameter[k]:d;}
function body(e){if(!e||!e.postData||!e.postData.contents)throw new Error('No se recibieron datos');return JSON.parse(e.postData.contents);}
function cleanVehicle(x){delete x.HASH_CONTRASENA;delete x.OBSERVACIONES_ADMIN;return x;}
function doGet(e){
  try{
    var a=param(e,'action','health');
    if(a==='health')return out({success:true,system:'MOTOR HN',status:'ONLINE'});
    if(a==='vehicles')return out(vehicles(e));
    if(a==='vehicle')return out(vehicle(e));
    if(a==='services')return out(services(e));
    if(a==='serviceDepartments')return out(serviceDepartments(e));
    if(a==='serviceMunicipalities')return out(serviceMunicipalities(e));
    if(a==='ads')return out(ads(e));
    if(a==='adNext')return out(adNext(e));
    if(a==='myVehicles')return out(myVehicles(e));
    return out({success:false,error:'Acción desconocida'});
  }catch(err){return out({success:false,error:err.message});}
}
function doPost(e){
  try{
    var d=body(e);
    if(d.action==='vehicleCreate')return out(createVehicle(d));
    if(d.action==='vehicleEdit')return out(editVehicle(d));
    if(d.action==='vehicleDelete')return out(deleteVehicle(d));
    if(d.action==='vehicleAdminDelete')return out(adminDeleteVehicle(d));
    if(d.action==='adComplete')return out(adComplete(d));
    return out({success:false,error:'Acción desconocida'});
  }catch(err){return out({success:false,error:err.message});}
}
function vehicles(e){
  var t=table(C.V,H.V),dep=norm(param(e,'department','')),type=norm(param(e,'type','')),now=Date.now(),list=[];
  t.r.forEach(function(r){var x=obj(r,t.p),end=date(x.FECHA_VENCIMIENTO);if(!active(x.ESTADO)||!end||end.getTime()<=now)return;if(dep&&norm(x.DEPARTAMENTO)!==dep)return;if(type&&norm(x.TIPO_VEHICULO)!==type)return;list.push(cleanVehicle(x));});
  list.sort(function(a,b){return (date(b.FECHA_PUBLICACION)||0)-(date(a.FECHA_PUBLICACION)||0);});
  return {success:true,total:list.length,vehicles:list};
}
function vehicle(e){
  var id=val(param(e,'id',''));if(!id)throw new Error('Falta el ID');
  var s=db().getSheetById(C.V);
  if(!s)throw new Error('No se encontró la hoja de vehículos');
  var n=s.getLastColumn(),last=s.getLastRow();
  if(!n||last<2)return {success:false,error:'No se encontró la publicación'};
  var h=s.getRange(1,1,1,n).getDisplayValues()[0].map(function(x){return String(x).trim();}),p={};
  h.forEach(function(x,i){p[x]=i;});
  H.V.forEach(function(x){if(p[x]===undefined)throw new Error('Falta columna: '+x);});
  var idCol=p.ID_PUBLICACION+1;
  var found=s.getRange(2,idCol,last-1,1).createTextFinder(id).matchEntireCell(true).findNext();
  if(!found)return {success:false,error:'No se encontró la publicación'};
  var row=s.getRange(found.getRow(),1,1,n).getValues()[0],x=obj(row,p),end=date(x.FECHA_VENCIMIENTO);
  if(!active(x.ESTADO)||!end||end.getTime()<=Date.now())return {success:false,error:'Publicación no disponible'};
  return {success:true,vehicle:cleanVehicle(x)};
}
function createVehicle(d){
  var fields=['tipo_vehiculo','marca','modelo','anio','descripcion','foto_frontal_url','departamento','municipio','whatsapp','password'];
  fields.forEach(function(k){if(val(d[k])==='')throw new Error('Falta el campo '+k);});
  if(d.acepta_30_dias!==true)throw new Error('Debes aceptar los 21 días de publicación');
  if(val(d.password).length<6)throw new Error('La contraseña debe tener al menos 6 caracteres');
  if(!/^https?:\/\//i.test(val(d.foto_frontal_url)))throw new Error('URL de foto inválida');
  var price=val(d.precio_hnl)===''?0:Number(d.precio_hnl),year=Number(d.anio);if(!isFinite(price)||price<0)throw new Error('Precio inválido');if(!isFinite(year)||year<1900||year>new Date().getFullYear()+1)throw new Error('Año inválido');
  var lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    var t=table(C.V,H.V),id=makeId('HN',t.r.map(function(r){return r[t.p.ID_PUBLICACION];})),now=new Date(),end=new Date(now.getTime()+C.DIAS*86400000),salt=Utilities.getUuid().replace(/-/g,'');
    var front=val(d.foto_frontal_url),rear=val(d.foto_trasera_url),left=val(d.foto_lateral_izquierda_url),right=val(d.foto_lateral_derecha_url);
    var rec={ID_PUBLICACION:id,TIPO_VEHICULO:val(d.tipo_vehiculo),MARCA:val(d.marca),MODELO:val(d.modelo),'AÑO':year,PRECIO_HNL:price,DESCRIPCION:val(d.descripcion),FOTO_FRONTAL_URL:front,FOTO_TRASERA_URL:rear,FOTO_LATERAL_IZQUIERDA_URL:left,FOTO_LATERAL_DERECHA_URL:right,FOTO_PRINCIPAL_URL:front||left||right||rear,DEPARTAMENTO:val(d.departamento),MUNICIPIO:val(d.municipio),WHATSAPP:val(d.whatsapp),HASH_CONTRASENA:hash(val(d.password),salt),FECHA_PUBLICACION:now,FECHA_VENCIMIENTO:end,ESTADO:'ACTIVO',FECHA_ACTUALIZACION:now,OBSERVACIONES_ADMIN:''};
    t.s.appendRow(t.h.map(function(k){return rec[k]===undefined?'':rec[k];}));
    return {success:true,id:id,fecha_publicacion:now.toISOString(),fecha_vencimiento:end.toISOString(),dias:C.DIAS};
  }finally{lock.releaseLock();}
}
function myVehicles(e){
  var password=val(param(e,'password',''));if(!password)throw new Error('Ingresa tu contraseña');
  var t=table(C.V,H.V),list=[];
  t.r.forEach(function(r){var x=obj(r,t.p),state=norm(x.ESTADO);if(checkPassword(password,val(x.HASH_CONTRASENA))&&state!=='ELIMINADO')list.push(cleanVehicle(x));});
  list.sort(function(a,b){return (date(b.FECHA_PUBLICACION)||0)-(date(a.FECHA_PUBLICACION)||0);});
  return {success:true,total:list.length,vehicles:list};
}
function editVehicle(d){
  var id=val(d.id),password=val(d.password);if(!id||!password)throw new Error('Falta publicación o contraseña');
  var allowed={TIPO_VEHICULO:'tipo_vehiculo',MARCA:'marca',MODELO:'modelo','AÑO':'anio',PRECIO_HNL:'precio_hnl',DESCRIPCION:'descripcion',DEPARTAMENTO:'departamento',MUNICIPIO:'municipio',WHATSAPP:'whatsapp'};
  var lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    var t=table(C.V,H.V);
    for(var i=0;i<t.r.length;i++){var x=obj(t.r[i],t.p);if(val(x.ID_PUBLICACION)!==id)continue;if(!checkPassword(password,val(x.HASH_CONTRASENA)))throw new Error('Contraseña incorrecta');if(!active(x.ESTADO))throw new Error('La publicación no está activa');
      Object.keys(allowed).forEach(function(col){var key=allowed[col];if(d[key]!==undefined){var value=val(d[key]);if(col==='AÑO'||col==='PRECIO_HNL'){var n=Number(value);if(!isFinite(n))throw new Error('Valor numérico inválido: '+key);value=n;}cell(t,i+2,col,value);}});
      cell(t,i+2,'FECHA_ACTUALIZACION',new Date());
      return {success:true,message:'Publicación actualizada',fecha_vencimiento:x.FECHA_VENCIMIENTO};
    }throw new Error('No se encontró la publicación');
  }finally{lock.releaseLock();}
}
function deleteVehicle(d){
  var id=val(d.id),password=val(d.password);if(!id||!password)throw new Error('Falta ID o contraseña');
  var lock=LockService.getScriptLock();lock.waitLock(30000);
  try{var t=table(C.V,H.V);for(var i=0;i<t.r.length;i++){var x=obj(t.r[i],t.p);if(val(x.ID_PUBLICACION)!==id)continue;if(!checkPassword(password,val(x.HASH_CONTRASENA)))throw new Error('Contraseña incorrecta');cell(t,i+2,'ESTADO','ELIMINANDO');cell(t,i+2,'FECHA_ACTUALIZACION',new Date());return removeVehicleImages_(t,i+2);}throw new Error('No se encontró la publicación');}
  finally{lock.releaseLock();}
}
function adminDeleteVehicle(d){
  var token=val(d.admin_token),saved=PropertiesService.getScriptProperties().getProperty('MOTOR_ADMIN_TOKEN');
  if(!saved||!token||token!==saved)throw new Error('No autorizado');
  var id=val(d.id);if(!id)throw new Error('Falta ID');
  var lock=LockService.getScriptLock();lock.waitLock(30000);
  try{var t=table(C.V,H.V);for(var i=0;i<t.r.length;i++){var x=obj(t.r[i],t.p);if(val(x.ID_PUBLICACION)!==id)continue;cell(t,i+2,'ESTADO','ELIMINANDO');cell(t,i+2,'FECHA_ACTUALIZACION',new Date());return removeVehicleImages_(t,i+2);}throw new Error('No se encontró la publicación');}
  finally{lock.releaseLock();}
}
function removeVehicleImages_(t,row){
  var names=['FOTO_PRINCIPAL_URL','FOTO_FRONTAL_URL','FOTO_TRASERA_URL','FOTO_LATERAL_IZQUIERDA_URL','FOTO_LATERAL_DERECHA_URL'],urls=[];
  names.forEach(function(k){var u=val(t.s.getRange(row,t.p[k]+1).getValue());if(u&&urls.indexOf(u)<0)urls.push(u);});
  var errors=[];
  urls.forEach(function(u){try{cloudinaryDelete_(u);}catch(e){errors.push(e.message);}});
  if(errors.length){cell(t,row,'OBSERVACIONES_ADMIN','Cloudinary pendiente: '+errors.join(' | '));return {success:false,status:'ELIMINANDO',error:'La publicación quedó retirada; hay imágenes pendientes de limpieza.'};}
  names.forEach(function(k){cell(t,row,k,'');});
  cell(t,row,'ESTADO','ELIMINADO');cell(t,row,'FECHA_ACTUALIZACION',new Date());cell(t,row,'OBSERVACIONES_ADMIN','');
  return {success:true,message:'Publicación eliminada e imágenes procesadas'};
}
function cloudinaryDelete_(url){
  var props=PropertiesService.getScriptProperties(),cloud=props.getProperty('CLOUDINARY_CLOUD_NAME')||'cpmi9siq',key=props.getProperty('CLOUDINARY_API_KEY'),secret=props.getProperty('CLOUDINARY_API_SECRET');
  if(!key||!secret)throw new Error('Faltan credenciales de Cloudinary en propiedades del Script');
  var m=String(url).match(/\/upload\/(?:v\d+\/)?(.+)\.[a-zA-Z0-9]+(?:\?.*)?$/);if(!m)throw new Error('No se pudo identificar la imagen Cloudinary');
  var publicId=decodeURIComponent(m[1]),timestamp=Math.floor(Date.now()/1000),toSign='public_id='+publicId+'&timestamp='+timestamp+secret;
  var sig=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_1,toSign,Utilities.Charset.UTF_8).map(function(b){return ('0'+((b+256)%256).toString(16)).slice(-2);}).join('');
  var response=UrlFetchApp.fetch('https://api.cloudinary.com/v1_1/'+cloud+'/image/destroy',{method:'post',payload:{public_id:publicId,timestamp:String(timestamp),api_key:key,signature:sig},muteHttpExceptions:true});
  var result=JSON.parse(response.getContentText());if(result.result!=='ok'&&result.result!=='not found')throw new Error('Cloudinary: '+(result.error&&result.error.message||result.result||response.getResponseCode()));
}
function serviceTypeKey(value){var key=norm(value);return key==='FLETE'?'FLETES':key;}
function serviceTable(){
  var cache=CacheService.getScriptCache(),key='MOTOR_SERVICES_TABLE_V2',meta=cache.get(key+'_META');
  if(meta){
    try{
      var count=Number(meta),parts=[];
      for(var i=0;i<count;i++){var part=cache.get(key+'_'+i);if(part===null)throw new Error('Cache incompleta');parts.push(part);}
      var bytes=Utilities.base64Decode(parts.join(''));
      var packed=Utilities.ungzip(Utilities.newBlob(bytes)).getDataAsString('UTF-8');
      return JSON.parse(packed);
    }catch(ignore){}
  }
  var t=table(C.S,H.S),snapshot={h:t.h,p:t.p,r:t.r};
  try{
    var zipped=Utilities.gzip(Utilities.newBlob(JSON.stringify(snapshot),'application/json'));
    var encoded=Utilities.base64Encode(zipped.getBytes()),chunkSize=80000,parts=[];
    for(var p=0;p<encoded.length;p+=chunkSize)parts.push(encoded.substring(p,p+chunkSize));
    if(parts.length&&parts.length<=10){
      for(var j=0;j<parts.length;j++)cache.put(key+'_'+j,parts[j],120);
      cache.put(key+'_META',String(parts.length),120);
    }
  }catch(ignore){}
  return snapshot;
}
function services(e){
  var t=serviceTable(),category=norm(param(e,'category','')),dep=norm(param(e,'department','')),mun=norm(param(e,'municipality','')),list=[];
  t.r.forEach(function(r){var x=obj(r,t.p);if(!active(x.ESTADO))return;var end=date(x.FECHA_FIN_MEMBRESIA);if(x.FECHA_FIN_MEMBRESIA&&(!end||end.getTime()<Date.now()))return;if(category&&serviceTypeKey(x.TIPO_SERVICIO)!==serviceTypeKey(category))return;
    var national=norm(x.COBERTURA)==='NACIONAL';
    var deps=norm(x.DEPARTAMENTO).split(',').map(function(z){return z.trim();}).filter(Boolean);
    if(dep&&!national&&deps.indexOf(dep)<0)return;
    if(mun&&!national&&norm(x.MUNICIPIO)!==mun)return;
    delete x.OBSERVACIONES_ADMIN;list.push(x);
  });
  list.sort(function(a,b){return (date(b.FECHA_REGISTRO)||0)-(date(a.FECHA_REGISTRO)||0);});
  return {success:true,total:list.length,services:list};
}
function serviceDepartments(e){
  var t=serviceTable(),category=norm(param(e,'category','')),set={};
  var all=['ATLANTIDA','CHOLUTECA','COLON','COMAYAGUA','COPAN','CORTES','EL PARAISO','FRANCISCO MORAZAN','GRACIAS A DIOS','INTIBUCA','ISLAS DE LA BAHIA','LA PAZ','LEMPIRA','OCOTEPEQUE','OLANCHO','SANTA BARBARA','VALLE','YORO'];
  t.r.forEach(function(r){var x=obj(r,t.p);if(!active(x.ESTADO)||(category&&serviceTypeKey(x.TIPO_SERVICIO)!==serviceTypeKey(category)))return;var end=date(x.FECHA_FIN_MEMBRESIA);if(x.FECHA_FIN_MEMBRESIA&&(!end||end.getTime()<Date.now()))return;
    if(norm(x.COBERTURA)==='NACIONAL'){all.forEach(function(d){set[d]=true;});return;}
    norm(x.DEPARTAMENTO).split(',').forEach(function(d){d=d.trim();if(d)set[d]=true;});
  });
  return {success:true,departments:Object.keys(set).sort()};
}
function serviceMunicipalities(e){
  var t=serviceTable(),category=norm(param(e,'category','')),dep=norm(param(e,'department','')),set={},national=false,direct=[];
  t.r.forEach(function(r){
    var x=obj(r,t.p);
    if(!active(x.ESTADO)||(category&&serviceTypeKey(x.TIPO_SERVICIO)!==serviceTypeKey(category)))return;
    var end=date(x.FECHA_FIN_MEMBRESIA);
    if(x.FECHA_FIN_MEMBRESIA&&(!end||end.getTime()<Date.now()))return;
    var isNational=norm(x.COBERTURA)==='NACIONAL';
    if(isNational){national=true;return;}
    var deps=norm(x.DEPARTAMENTO).split(',').map(function(z){return z.trim();}).filter(Boolean);
    if(dep&&deps.indexOf(dep)<0)return;
    if(deps.length>1){delete x.OBSERVACIONES_ADMIN;direct.push(x);return;}
    var m=val(x.MUNICIPIO);
    if(m)set[norm(m)]=m;
  });
  return {success:true,national:national,municipalities:Object.keys(set).sort().map(function(k){return set[k];}),directServices:direct};
}
function ads(e){
  var t=table(C.A,H.A),pos=norm(param(e,'position','')),list=[];
  t.r.forEach(function(r){var x=obj(r,t.p);if(!eligibleAd(x))return;if(pos&&norm(x.POSICION_BOTONERA)!==pos)return;delete x.OBSERVACIONES;list.push(x);});
  return {success:true,total:list.length,ads:list};
}
function eligibleAd(x){
  if(!active(x.ESTADO)||!val(x.URL_IMAGEN_VIDEO))return false;var start=date(x.FECHA_INICIO),end=date(x.FECHA_FINAL),now=Date.now();
  if(start&&start.getTime()>now)return false;if(end&&end.getTime()<now)return false;
  var total=Number(x.IMPRESIONES_CONTRATADAS||0),used=Number(x.IMPRESIONES_VALIDAS||0);if(total!==C.PAQUETE_IMPRESIONES||used>=total)return false;return true;
}
function interstitial(x){var s=norm(x.TIPO_ESPACIO+' '+x.FORMATO+' '+x.POSICION_BOTONERA);return s.indexOf('INTER')>=0||s.indexOf('VERTICAL')>=0;}
function adNext(e){
  var device=val(param(e,'device',''));if(!device)throw new Error('Falta identificador del dispositivo');var lock=LockService.getScriptLock();lock.waitLock(30000);
  try{var p=PropertiesService.getScriptProperties(),today=Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyy-MM-dd'),dh=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,device).map(function(b){return ('0'+((b+256)%256).toString(16)).slice(-2);}).join(''),devices=JSON.parse(p.getProperty('MOTOR_DEVICES')||'{}');
    if(devices[dh]===today)return {success:true,available:false,reason:'ALREADY_SEEN_TODAY'};
    var t=table(C.A,H.A),list=[];t.r.forEach(function(r,i){var x=obj(r,t.p);if(eligibleAd(x)&&interstitial(x))list.push({row:i+2,ad:x});});
    if(!list.length)return {success:true,available:false,reason:'NO_ADS_AVAILABLE'};
    var last=p.getProperty('MOTOR_LAST_AD')||'',index=0;for(var i=0;i<list.length;i++){if(val(list[i].ad.ID_ANUNCIO)===last){index=(i+1)%list.length;break;}}
    var chosen=list[index],token=Utilities.getUuid(),pending=JSON.parse(p.getProperty('MOTOR_PENDING')||'{}'),now=Date.now();
    Object.keys(pending).forEach(function(k){if(now-pending[k].time>86400000)delete pending[k];});
    pending[token]={row:chosen.row,id:chosen.ad.ID_ANUNCIO,time:now};devices[dh]=today;p.setProperty('MOTOR_PENDING',JSON.stringify(pending));p.setProperty('MOTOR_DEVICES',JSON.stringify(devices));p.setProperty('MOTOR_LAST_AD',val(chosen.ad.ID_ANUNCIO));delete chosen.ad.OBSERVACIONES;
    return {success:true,available:true,token:token,duration_seconds:C.SEGUNDOS,ad:chosen.ad};
  }finally{lock.releaseLock();}
}
function adComplete(d){
  var token=val(d.token);if(!token)throw new Error('Falta token');var lock=LockService.getScriptLock();lock.waitLock(30000);
  try{var p=PropertiesService.getScriptProperties(),pending=JSON.parse(p.getProperty('MOTOR_PENDING')||'{}'),item=pending[token];if(!item)throw new Error('Token inexistente o vencido');if(item.done)return {success:true,counted:false,reason:'ALREADY_COMPLETED'};
    var elapsed=Date.now()-item.time;if(elapsed<C.SEGUNDOS*1000)return {success:false,counted:false,reason:'TOO_EARLY',remaining_seconds:Math.ceil((C.SEGUNDOS*1000-elapsed)/1000)};
    var t=table(C.A,H.A),row=-1;for(var i=0;i<t.r.length;i++)if(val(t.r[i][t.p.ID_ANUNCIO])===val(item.id)){row=i+2;break;}if(row<2)throw new Error('Anuncio no encontrado');
    var x=obj(t.s.getRange(row,1,1,t.h.length).getValues()[0],t.p);if(!eligibleAd(x))throw new Error('Anuncio no disponible');
    var used=Number(x.IMPRESIONES_VALIDAS||0);cell(t,row,'IMPRESIONES_VALIDAS',used+1);cell(t,row,'ULTIMA_IMPRESION',new Date());item.done=true;pending[token]=item;p.setProperty('MOTOR_PENDING',JSON.stringify(pending));
    return {success:true,counted:true,ad_id:item.id,total_impresiones:used+1};
  }finally{lock.releaseLock();}
}
function expireVehicles(){
  var t=table(C.V,H.V),count=0,pending=0,now=Date.now();
  t.r.forEach(function(r,i){
    var x=obj(r,t.p),state=norm(x.ESTADO),end=date(x.FECHA_VENCIMIENTO);
    var expired=active(state)&&end&&end.getTime()<=now;
    if(!expired&&state!=='ELIMINANDO')return;
    if(expired){cell(t,i+2,'ESTADO','ELIMINANDO');cell(t,i+2,'FECHA_ACTUALIZACION',new Date());}
    try{
      var result=removeVehicleImages_(t,i+2);
      if(result&&result.success)count++;else pending++;
    }catch(e){cell(t,i+2,'OBSERVACIONES_ADMIN','Pendiente Cloudinary: '+e.message);pending++;}
  });
  return {success:true,expired:count,pending:pending};
}
function installMotorExpiryTrigger(){
  var triggers=ScriptApp.getProjectTriggers();
  triggers.forEach(function(trigger){if(trigger.getHandlerFunction()==='expireVehicles')ScriptApp.deleteTrigger(trigger);});
  ScriptApp.newTrigger('expireVehicles').timeBased().everyHours(1).create();
  return {success:true,message:'Limpieza automática de publicaciones vencidas configurada cada hora.'};
}
function setMotorSecrets(){
  var ui=SpreadsheetApp.getUi(),props=PropertiesService.getScriptProperties();
  var apiKey=ui.prompt('Cloudinary API Key','Introduce la API Key de Cloudinary',ui.ButtonSet.OK_CANCEL);if(apiKey.getSelectedButton()!==ui.Button.OK)return;
  var apiSecret=ui.prompt('Cloudinary API Secret','Introduce el API Secret de Cloudinary',ui.ButtonSet.OK_CANCEL);if(apiSecret.getSelectedButton()!==ui.Button.OK)return;
  var admin=ui.prompt('Clave administrativa','Crea una clave privada para autorizar eliminaciones desde el feed',ui.ButtonSet.OK_CANCEL);if(admin.getSelectedButton()!==ui.Button.OK)return;
  if(!val(apiKey.getResponseText())||!val(apiSecret.getResponseText())||!val(admin.getResponseText()))throw new Error('Los tres valores son obligatorios');
  props.setProperties({CLOUDINARY_CLOUD_NAME:'cpmi9siq',CLOUDINARY_API_KEY:val(apiKey.getResponseText()),CLOUDINARY_API_SECRET:val(apiSecret.getResponseText()),MOTOR_ADMIN_TOKEN:val(admin.getResponseText())},true);
  ui.alert('Configuración guardada en las propiedades privadas del proyecto.');
}
function testMotorHN(){
  var v=table(C.V,H.V),s=serviceTable(),a=table(C.A,H.A);
  var result={success:true,vehicles:v.r.length,services:s.r.length,ads:a.r.length,vehicleLimit:C.MAX_VEHICULOS,validityDays:C.DIAS};
  Logger.log(JSON.stringify(result));return result;
}