
function provisionArteryQA() {
  provision_();
  const props=PropertiesService.getScriptProperties();
  props.setProperty('QA_ARTERY_ENABLED','yes');
  const ctx=context_(props.getProperty('QA_ADMIN_KEY'));
  const current=settings_(ctx);
  if(!current.settings){
    const routes=[...defaultRoutes_(),{store:'ローソン',method:'ゆうパケットプラス',qrBy:'admin',pack:true}];
    settingsUpdate(props.getProperty('QA_ADMIN_KEY'),current.version,
      {places:[...new Set(routes.map(r=>r.store))],methods:[...new Set(routes.map(r=>r.method))],routes});
  }
}
