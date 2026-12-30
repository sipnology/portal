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
