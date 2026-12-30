/* Portal Sipnology · guardia. El grupo Proveedores (personal del NOC y proveedores) solo puede usar Tickets NOC.
   Va incluido en sso.js; el Cotizador y el Funnel lo cargan aparte. Lee el grupo del token que firma Microsoft: para bloquear o liberar a alguien basta con meterlo o sacarlo de ese grupo en Entra.
   La información la protege SharePoint; esto cierra la puerta de cada aplicativo. */
(function(){
  'use strict';
  if(window.__sipGuardia)return;window.__sipGuardia=1;
  var G='8084d668-8d16-4336-b3e6-987791a42b35',R=location.pathname.split('/')[1].toLowerCase(),K='sip_guardia:'+R,PASE='sip_portal_sso',NUNCA=function(){return new Promise(function(){});};
  if(window.parent!==window||location.protocol==='file:'||R==='noc'||R==='portal')return;
  /* Funnel no tiene inicio de sesión propio: se entra desde el portal, que ya comprobó la cuenta con Microsoft */
  if(R==='funnel'){var p=null;try{p=JSON.parse(localStorage.getItem(PASE)||'null');}catch(e){}var ed=Date.now()-(+(p&&p.at)||0);if(!p||!/@sipnology\.com\.mx$/i.test(String(p.cuenta||''))||ed<0||ed>12*3600e3){document.documentElement.style.visibility='hidden';location.replace('/portal/');}return;}
  if(typeof msal==='undefined'||!msal.PublicClientApplication)return;
  var P=msal.PublicClientApplication.prototype,cerrado=false;
  /* grupo Administradores de plataformas: quién ve control de versiones y diagnóstico. Se cambia en Entra o en myaccount.microsoft.com/groups */
  var PLAT='cec11d9b-999b-425b-8181-f490c27956c8';
  function marca(a){try{var c=a&&a.idTokenClaims,u=String(a&&a.username||'').toLowerCase();if(!u||!c||!Array.isArray(c.groups))return;if(c.groups.indexOf(PLAT)>-1)localStorage.setItem('sip_plat',u);else if(localStorage.getItem('sip_plat')===u)localStorage.removeItem('sip_plat');}catch(e){}}
  function esNoc(c){return !!c&&Array.isArray(c.groups)&&c.groups.indexOf(G)>-1;}
  function E(t){var d=document.createElement('i');d.textContent=t;return d.innerHTML;}
  function cierra(app,cta){
    if(cerrado)return;cerrado=true;try{localStorage.removeItem(PASE);localStorage.removeItem(K);}catch(e){}
    var pinta=function(){var osc=document.documentElement.dataset.theme==='dark',d=document.createElement('div');d.id='sipg';d.setAttribute('role','alertdialog');d.setAttribute('aria-labelledby','sipgt');
      d.style.cssText='position:fixed;inset:0;z-index:2147483647;display:grid;place-items:center;padding:24px;font:15px/1.5 -apple-system,"Segoe UI",Roboto,Helvetica,Arial,sans-serif;background:'+(osc?'#0e131b;color:#e8edf5':'#f4f5f7;color:#1b2430');
      d.innerHTML='<div style="max-width:440px;width:100%;text-align:center;border-radius:16px;padding:32px 30px;background:'+(osc?'#161d28;border:1px solid #2b3647':'#fff;border:1px solid #dfe3ea')+'"><b style="color:#E8632A;font-size:24px;letter-spacing:.5px">SIPNOLOGY</b><h1 id="sipgt" style="font-size:20px;line-height:1.3;margin:18px 0 8px">Tu cuenta solo tiene acceso a Tickets NOC</h1><p style="margin:0 0 20px;overflow-wrap:anywhere">Entraste como '+E(String(cta&&cta.username||'').toLowerCase())+'. Si necesitas otro aplicativo, pídelo a tu jefe directo.</p><a href="/NOC/" style="display:block;border-radius:8px;background:#c04a16;color:#fff;font-weight:600;padding:13px;text-decoration:none">Ir a Tickets NOC</a><button type="button" id="sipgo" style="display:block;width:100%;margin-top:10px;border:1px solid '+(osc?'#2b3647':'#dfe3ea')+';border-radius:8px;background:none;color:inherit;font:inherit;font-weight:600;padding:12px;cursor:pointer">Usar otra cuenta</button></div>';
      document.body.textContent='';document.body.appendChild(d);new MutationObserver(function(){Array.prototype.forEach.call(document.body.children,function(x){if(x!==d)x.remove();});if(!d.isConnected)document.body.appendChild(d);}).observe(document.body,{childList:true});
      document.getElementById('sipgo').onclick=async function(){this.disabled=true;try{if(app.clearCache)await app.clearCache(cta?{account:cta}:undefined);}catch(e){}try{await app.loginRedirect({scopes:['openid','profile'],prompt:'select_account'});}catch(e){location.reload();}};};
    if(document.body)pinta();else document.addEventListener('DOMContentLoaded',pinta);
  }
  function revisa(app,r){var c=r&&(r.idTokenClaims||(r.account&&r.account.idTokenClaims));if(!esNoc(c)){marca(r&&r.account&&(r.idTokenClaims?{username:r.account.username,idTokenClaims:r.idTokenClaims}:r.account));return false;}cierra(app,r.account);return true;}
  ['handleRedirectPromise','acquireTokenSilent','acquireTokenPopup','loginPopup','ssoSilent'].forEach(function(n){var o=P[n];if(typeof o!=='function')return;P[n]=async function(){if(cerrado)return NUNCA();var r=await o.apply(this,arguments);return revisa(this,r)?NUNCA():r;};});
  var ini=P.initialize;if(typeof ini!=='function')return;
  P.initialize=async function(){
    var r=await ini.apply(this,arguments),l=this.getAllAccounts(),yo=this;
    for(var i=0;i<l.length;i++){if(esNoc(l[i].idTokenClaims)){cierra(yo,l[i]);return NUNCA();}marca(l[i]);}
    /* sesión guardada de antes: su token puede no decir el grupo. Se renueva una vez cada 8 horas por aplicativo */
    var a=l.filter(function(x){return x.idTokenClaims&&/@sipnology\.com\.mx$/i.test(x.username||'');})[0],m=null;try{m=JSON.parse(localStorage.getItem(K)||'null');}catch(e){}
    if(a&&navigator.onLine!==false&&!/[#&?](code|error)=/.test(location.hash)&&!(m&&m.c===a.username&&Date.now()-m.at<8*3600e3&&Date.now()>=m.at)){
      try{var t=await Promise.race([yo.acquireTokenSilent({scopes:['openid','profile'],account:a,forceRefresh:true}),new Promise(function(s){setTimeout(s,6000);})]);if(cerrado)return NUNCA();if(t&&t.account)localStorage.setItem(K,JSON.stringify({c:a.username,at:Date.now()}));}catch(e){}
    }
    return cerrado?NUNCA():r;};
})();
/* Portal Sipnology · SSO para los aplicativos. Se carga justo después de MSAL y antes del aplicativo.
   Si el empleado ya entró al portal, le pide a Microsoft confirmar su cuenta en silencio antes de que el aplicativo busque su sesión.
   Si algo falla, el aplicativo sigue funcionando exactamente como sin este archivo. */
(function(){
  'use strict';
  /* respuesta silenciosa dentro de un marco oculto: solo la lee la ventana principal; aquí no debe arrancar nada */
  if(window.parent!==window&&/[#&](code|error)=/.test(location.hash)){try{window.stop();}catch(e){}return;}
  if(typeof msal==='undefined'||!msal.PublicClientApplication)return;
  /* el control de un solo intento es por aplicativo: si se compartiera, abrir uno le gastaría el intento al siguiente */
  var MAX=12*3600e3,K='sip_portal_sso',T='sip_sso_intento:'+location.pathname.split('/')[1].toLowerCase(),P=msal.PublicClientApplication.prototype,ini=P.initialize;
  if(typeof ini!=='function')return;
  function pase(){try{var p=JSON.parse(localStorage.getItem(K)||'null'),c=String(p&&p.cuenta||'').trim().toLowerCase(),e=Date.now()-(+(p&&p.at)||0);return /@sipnology\.com\.mx$/.test(c)&&e>=0&&e<MAX?{c:c,e:e}:null;}catch(x){return null;}}
  function vuelta(){try{return /[#&?](code|error)=/.test(location.hash)&&!window.opener&&Date.now()-(+sessionStorage.getItem(T)||0)<3e5;}catch(x){return false;}}
  /* Safari nunca deja confirmar en silencio: si acaba de llegar del portal se va directo a Microsoft, sin esperar. 'sip_sso_prueba' reproduce ese caso */
  function prueba(){try{return !!sessionStorage.getItem('sip_sso_prueba');}catch(x){return false;}}
  function sinSilencio(){if(prueba())return true;var u=navigator.userAgent,p=pase();return !!p&&p.e<12e4&&(/Safari\//.test(u)||navigator.standalone===true)&&!/Chrom|CriOS|FxiOS|Edg|Android/.test(u);}
  async function entrar(app){
    if(vuelta()){var v=await app.handleRedirectPromise();if(v&&v.account&&app.setActiveAccount)app.setActiveAccount(v.account);try{sessionStorage.removeItem(T);}catch(x){}return;}
    var p=pase();if(!p||navigator.onLine===false||/[#&?](code|error)=/.test(location.hash))return;
    /* ya hay sesión guardada: si es de otra persona no se toca; si es la misma y acaba de llegar del portal, se comprueba que siga viva */
    var l=app.getAllAccounts();if(l.length&&(p.e>=12e4||l.some(function(a){return String(a.username||'').toLowerCase()!==p.c;})))return;
    var req={scopes:['openid','profile'],loginHint:p.c};
    try{var r=null,sin=sinSilencio();if(l.length&&!prueba())try{r=await app.acquireTokenSilent({scopes:req.scopes,account:l[0],forceRefresh:true});}catch(x){}
      if(!r&&sin)throw {errorCode:'sin_confirmacion_silenciosa'};
      if(!r)r=await app.ssoSilent(req);if(r&&r.account&&String(r.account.username).toLowerCase()===p.c){if(app.setActiveAccount)app.setActiveAccount(r.account);try{sessionStorage.removeItem(T);}catch(x){}}
      else if(r&&r.account&&app.clearCache)await app.clearCache({account:r.account});}
    catch(e){console.warn('SSO del portal:',e&&(e.errorCode||e.message));
      /* Safari bloquea la confirmación en silencio: si acaba de llegar del portal, va y regresa de Microsoft una sola vez */
      var ya=true;try{ya=Date.now()-(+sessionStorage.getItem(T)||0)<6e4;if(!ya)sessionStorage.setItem(T,String(Date.now()));}catch(x){}
      if(p.e<12e4&&!ya&&window.SIP_SSO_REDIR!==false){try{await app.loginRedirect(req);await new Promise(function(){});}catch(x){console.warn('SSO del portal:',x&&(x.errorCode||x.message));}}}
  }
  /* cerrar sesión en un aplicativo también retira el aviso: si no, volvería a entrar solo al recargar */
  ['logoutPopup','logoutRedirect','logout'].forEach(function(n){var o=P[n];if(typeof o==='function')P[n]=function(){try{localStorage.removeItem(K);}catch(x){}return o.apply(this,arguments);};});
  /* NOC: solo busca su sesión si la pestaña trae su propia marca de tiempo. Se le da cuando el aviso del portal es de la misma cuenta;
     si Microsoft no confirma, el NOC la borra y muestra su acceso de siempre. */
  (function(){if(!/^\/NOC\/?/i.test(location.pathname))return;try{var p=pase(),C='sip_tkt_auth_at';if(!p||+sessionStorage.getItem(C)>Date.now()-9e6||(/[#&?](code|error)=/.test(location.hash)&&!vuelta()))return;
    for(var i=0;i<sessionStorage.length;i++){var o=null;try{o=JSON.parse(sessionStorage.getItem(sessionStorage.key(i)));}catch(x){}if(o&&o.username&&String(o.username).toLowerCase()!==p.c)return;}
    sessionStorage.setItem(C,String(Date.now()));
    /* mientras se confirma, el acceso del NOC dice que está entrando en vez de mostrar el botón; si no se logra, vuelve a su estado normal */
    var g=document.getElementById('authGate'),m=document.getElementById('gateMsg'),b=document.getElementById('btnLogin');if(!g||!m||!b)return;
    var txt=m.innerHTML,ini0=Date.now();m.textContent='Entrando con tu sesión del portal…';m.setAttribute('role','status');b.style.display='none';
    var t=setInterval(function(){var dentro=g.classList.contains('hide'),marca=null;try{marca=sessionStorage.getItem(C);}catch(x){}
      if(!dentro&&marca&&Date.now()-ini0<2e4)return;clearInterval(t);b.style.display='';if(m.textContent.indexOf('Entrando con tu sesión')===0)m.innerHTML=txt;},200);
  }catch(x){}})();
  P.initialize=async function(){var r=await ini.apply(this,arguments);if(!this.__sso)this.__sso=entrar(this).catch(function(){});await this.__sso;return r;};
})();
