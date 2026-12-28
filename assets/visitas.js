// matiasdiaz.cl · Medición de visitas con GoatCounter (sin cookies)
// Los resultados se ven solo en el panel privado: https://matiasdiaz.goatcounter.com
(function(){
  var CODIGO='matiasdiaz'; // código del sitio en GoatCounter. Vacío = no mide ni carga nada.
  if(!CODIGO||!/(^|\.)matiasdiaz\.cl$/.test(location.hostname))return; // no cuenta copias locales
  window.goatcounter={endpoint:'https://'+CODIGO+'.goatcounter.com/count'};
  var s=document.createElement('script');
  s.async=true;s.src='https://gc.zgo.at/count.js';
  document.body.appendChild(s);
})();
