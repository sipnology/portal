/* Portal Sipnology · SSO para los aplicativos. Se carga justo después de MSAL y antes del aplicativo.
   Si el empleado ya entró al portal, le pide a Microsoft confirmar su cuenta en silencio antes de que el aplicativo busque su sesión.
   Si algo falla, el aplicativo sigue funcionando exactamente como sin este archivo. */
(function(){
  'use strict';
  /* respuesta silenciosa dentro de un marco oculto: solo la lee la ventana principal; aquí no debe arrancar nada */
  if(window.parent!==window&&/[#&](code|error)=/.test(location.hash)){try{window.stop();}catch(e){}return;}
  if(typeof msal==='undefined'||!msal.PublicClientApplication)return;
  var MAX=12*3600e3,K='sip_portal_sso',T='sip_sso_intento',P=msal.PublicClientApplication.prototype,ini=P.initialize;
  if(typeof ini!=='function')return;
  function pase(){try{var p=JSON.parse(localStorage.getItem(K)||'null'),c=String(p&&p.cuenta||'').trim().toLowerCase(),e=Date.now()-(+(p&&p.at)||0);return /@sipnology\.com\.mx$/.test(c)&&e>=0&&e<MAX?{c:c,e:e}:null;}catch(x){return null;}}
  async function entrar(app){
    var p=pase();if(!p||navigator.onLine===false||/[#&?](code|error)=/.test(location.hash)||app.getAllAccounts().length)return;
    var req={scopes:['openid','profile'],loginHint:p.c};
    try{var r=await app.ssoSilent(req);if(r&&r.account&&String(r.account.username).toLowerCase()===p.c){if(app.setActiveAccount)app.setActiveAccount(r.account);try{sessionStorage.removeItem(T);}catch(x){}}
      else if(r&&r.account&&app.clearCache)await app.clearCache({account:r.account});}
    catch(e){console.warn('SSO del portal:',e&&(e.errorCode||e.message));
      /* Safari bloquea la confirmación en silencio: si acaba de llegar del portal, va y regresa de Microsoft una sola vez */
      var ya=true;try{ya=Date.now()-(+sessionStorage.getItem(T)||0)<6e4;if(!ya)sessionStorage.setItem(T,String(Date.now()));}catch(x){}
      if(p.e<12e4&&!ya&&window.SIP_SSO_REDIR!==false){try{await app.loginRedirect(req);await new Promise(function(){});}catch(x){console.warn('SSO del portal:',x&&(x.errorCode||x.message));}}}
  }
  P.initialize=async function(){var r=await ini.apply(this,arguments);if(!this.__sso)this.__sso=entrar(this).catch(function(){});await this.__sso;return r;};
})();
