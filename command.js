/* global Office, msal, ReceiptMail */
'use strict';
(() => {
  const tenant = '8a478237-b30d-41f2-8779-d323f168ac84';
  const client = '77bb518b-4453-4fc6-801f-f4ada463bde7';
  const users = new Set([
    'cd1aa88dbfefcae79c2211b0a6f725b4d810d46d045b49dcba3e29b6832064ba',
    'fa0c7c96506a4400a7f15c66d8afd469afbed7b604d0fbd6c9168b2032117f98'
  ]);
  const destination = 'b37d8123ff73067dd620016e1ab19dfaf54c40617104a11f88b27545536d43ac';
  const normalize = value => String(value || '').trim().toLowerCase();
  async function digest(value) {
    const bytes = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(value));
    return Array.from(new Uint8Array(bytes), x => x.toString(16).padStart(2, '0')).join('');
  }
  async function connect(mailbox, sender) {
    const target = 'buchhaltung' + '@' + sender.split('@')[1];
    if (await digest(target) !== destination) throw Error('account');
    if (!Office.context.requirements.isSetSupported('NestedAppAuth','1.1')) throw Error('naa');
    const app = await msal.createNestablePublicClientApplication({
      auth: { clientId: client, authority: 'https://login.microsoftonline.com/' + tenant },
      cache: { cacheLocation:'memoryStorage' }
    });
    const req = { scopes:['User.Read','Mail.ReadWrite','Mail.Send'],loginHint:sender };
    let auth;
    try {
      auth = await app.acquireTokenSilent(req);
    } catch (e) {
      if (!(e instanceof msal.InteractionRequiredAuthError) &&
          !['interaction_required','login_required','consent_required','no_account_error','user_cancelled_silently'].includes(e.errorCode)) throw e;
      auth = await app.acquireTokenPopup(req);
    }
    if (!auth.accessToken || normalize(auth.account?.tenantId || auth.tenantId) !== tenant) throw Error('account');
    const graph = ReceiptMail.client(auth.accessToken);
    const {me,folders}=await graph.bootstrap();
    const accountKey=await digest(normalize(me.id) + '|' + sender);
    if (normalize(me.mail || me.userPrincipalName) !== sender ||
        !users.has(accountKey) ||
        normalize(mailbox.userProfile.emailAddress) !== sender) throw Error('account');
    return {graph,folders,target,slot:[...users].indexOf(accountKey)+1};
  }
  async function notify(item, message, error = false, persistent = false) {
    if (!item?.notificationMessages) return;
    const value = error ? {type:'errorMessage', message} :
      {type:'informationalMessage',icon:'Icon16',message,persistent};
    await new Promise(resolve => {
      const t = setTimeout(resolve,750);
      try {
        item.notificationMessages.replaceAsync('receiptstatus',value,result=>{
          if (!error && persistent && result?.status==='failed') {
            item.notificationMessages.replaceAsync('receiptstatus',{type:'errorMessage', message},()=>{clearTimeout(t);resolve();});
          } else {clearTimeout(t);resolve();}
        });
      } catch { clearTimeout(t); resolve(); }
    });
  }
  // Bind the command to the original message before the first await. Selection
  // is consulted later only for display. It must never choose the Graph target.
  function capture(box) {
    const item=box.item, originalId=item?.itemId, mid=item?.internetMessageId;
    const sender=normalize(box.userProfile?.emailAddress);
    if (!originalId || !mid || !sender || item.itemType!==Office.MailboxEnums.ItemType.Message ||
        item.itemClass!=='IPM.Note') throw Error('item');
    const restId=box.convertToRestId(originalId, Office.MailboxEnums.RestVersion.v2_0);
    if(!restId) throw Error('item');
    return Object.freeze({item,originalId,mid,sender,restId});
  }
  function progress(item,message) {
    try {
      item.notificationMessages.replaceAsync('receiptstatus',{type:'progressIndicator',message},()=>{});
    } catch { /* The host also shows its own running indicator. */ }
  }
  async function releaseState(){
    const url=new URL('release.json',document.baseURI).href+'?v='+Math.floor(Date.now()/30000);
    const flag=await fetch(url,{cache:'no-store',credentials:'omit',referrerPolicy:'no-referrer',
      redirect:'error',signal:AbortSignal.timeout(8000)});
    if(!flag.ok) throw Object.assign(Error('release'),{status:flag.status});
    return flag.json();
  }
  const inFlight=new Map();
  const lanes=new Map();
  function serial(sender,work) {
    const previous=lanes.get(sender)||Promise.resolve();
    const next=previous.catch(()=>{}).then(work);
    lanes.set(sender,next);
    return next.finally(()=>{if(lanes.get(sender)===next) lanes.delete(sender);});
  }
  async function execute(box,job) {
    const {sender,restId,mid,item,originalId}=job;
    const boundAccount=()=>normalize(box.userProfile?.emailAddress)===sender;
    const visible=()=>{try{return boundAccount() && box.item?.itemId===originalId &&
      box.item?.internetMessageId===mid;}catch{return false;}};
    const report=(message,error=true)=>visible()?notify(item,message,error,true):Promise.resolve();
    let stage='Konfiguration nicht geladen. Nichts gesendet.';
    try {
      if(!boundAccount()) return await report('Postfach gewechselt. Nichts gesendet.');
      const [release,connection]=await Promise.all([releaseState(),connect(box,sender)]);
      const {graph,folders,target,slot}=connection;
      if(release.version!==8 || release.enabled!==true || !Array.isArray(release.accounts) || !release.accounts.includes(slot)){
        if(release.version===8 && release.enabled===false && release.diagnostics===true &&
            Array.isArray(release.accounts) && release.accounts.includes(slot)) {
          stage='Testmodus. Nachricht oder Anlagen nicht abrufbar. Nichts gesendet.';
          const result=await ReceiptMail.diagnose(graph,folders,restId,mid,sender,target);
          return await report(result);
        }
        return await report('Diese Version oder dieses Postfach ist nicht aktiv. Nichts gesendet.');
      }
      stage='Vorgang unterbrochen. Bitte vor einer manuellen Weiterleitung „Gesendet“ und „Entwürfe“ prüfen.';
      const input={graph,folders,restId,mid,sender,target,boundAccount};
      const currentItem=ReceiptMail.forward(input);
      const recovery=ReceiptMail.recover(input).catch(()=>{});
      const result=await currentItem;
      await recovery;
      await report(result.text,result.error);
    } catch(e) {
      const explanation=e.safeText || (e.message==='account'?'Anmeldung und ausgewähltes Firmenkonto stimmen nicht überein. Nichts gesendet.':
        e.message==='naa'?'Diese Outlook-Version unterstützt die Firmenanmeldung nicht.':
        e.message==='release'?stage:e.status===429?'Microsoft ist ausgelastet. Bitte den Status später prüfen.':
        stage.startsWith('Konfiguration')?'Verbindung zu Microsoft fehlgeschlagen. Nichts gesendet.':stage);
      const detail=[e.which,e.status,typeof e.code==='string' && /^[a-zA-Z0-9_]{1,34}$/.test(e.code)?e.code:null,
        e.message==='identity'?'ID':null].filter(Boolean).join(' ');
      await report((explanation+' (8'+(detail?' · '+detail:'')+')').slice(0,148));
    }
  }
  async function forwardReceipt(event) {
    let job,token,own;
    try {
      const box=Office.context.mailbox;
      try{job=capture(box);}catch{return await notify(box.item,'Wähle eine einzelne, ungeschützte E-Mail aus. Nichts gesendet.',true);}
      if(job.sender.split('@')[0]==='info') return await notify(job.item,'Der Buchhaltungsbutton ist für dieses Konto noch nicht freigegeben. Nichts gesendet.',true);
      token=JSON.stringify([job.sender,job.mid]);
      const first=inFlight.get(token);
      if(first) {
        progress(job.item,'Für diese Mail läuft bereits ein Auftrag. Kein zweiter Versand.');
        await first;
        return;
      }
      progress(job.item,lanes.has(job.sender)?
        'Übernommen. Diese Mail ist als Nächstes dran. Du kannst weiterarbeiten.':
        'Übernommen. Du kannst zur nächsten Mail wechseln. Die Ablage startet nach der kurzen Vorprüfung.');
      const run=async()=>{
        if(!navigator.locks?.request) return execute(box,job);
        // Keep duplicate clicks out across function runtimes, and bound Graph concurrency.
        const id=await digest(token), lane=await digest(job.sender);
        return navigator.locks.request('receipt-'+id,{ifAvailable:true},async lock=>{
          if(!lock) {
            if(box.item?.itemId===job.originalId && normalize(box.userProfile?.emailAddress)===job.sender)
              await notify(job.item,'Diese Mail wird schon bearbeitet. Kein zweiter Versand.',false,true);
            return;
          }
          return navigator.locks.request('receipt-account-'+lane,{mode:'exclusive'},()=>execute(box,job));
        });
      };
      own=serial(job.sender,run);
      inFlight.set(token,own);
      await own;
    } catch {
      const box=Office.context.mailbox;
      if(job && box.item?.itemId===job.originalId && normalize(box.userProfile?.emailAddress)===job.sender)
        await notify(job.item,'Status unklar. Bitte „Gesendet“ und „Entwürfe“ prüfen. Kein automatischer Neuversand.',true);
    } finally {
      if(own && inFlight.get(token)===own)inFlight.delete(token);
      // Ending early can tear down the Outlook command runtime before Graph is done.
      event.completed();
    }
  }
  window.forwardReceipt=forwardReceipt;
  Office.onReady(()=>{});
  Office.actions.associate('forwardReceipt',forwardReceipt);
})();
