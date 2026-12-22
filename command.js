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
    const me = await graph('GET','?$select=id,mail,userPrincipalName');
    const accountKey=await digest(normalize(me.id) + '|' + sender);
    if (normalize(me.mail || me.userPrincipalName) !== sender ||
        !users.has(accountKey) ||
        normalize(mailbox.userProfile.emailAddress) !== sender) throw Error('account');
    return {graph,target,slot:[...users].indexOf(accountKey)+1};
  }
  async function notify(item, message, error = false, persistent = false) {
    if (!item?.notificationMessages) return;
    const value = error ? {type:'errorMessage', message} :
      {type:'informationalMessage',icon:'Icon16',message,persistent};
    await new Promise(resolve => {
      const t = setTimeout(resolve,1500);
      try {
        item.notificationMessages.replaceAsync('receiptstatus',value,result=>{
          if (!error && persistent && result?.status==='failed') {
            item.notificationMessages.replaceAsync('receiptstatus',{type:'errorMessage', message},()=>{clearTimeout(t);resolve();});
          } else {clearTimeout(t);resolve();}
        });
      } catch { clearTimeout(t); resolve(); }
    });
  }
  let busy = false;
  async function forwardReceipt(event) {
    if (busy) {event.completed();return;}
    busy = true;
    let item;
    let stage = 'Anmeldung fehlgeschlagen. Prüfe das Microsoft-365-Konto und die App-Berechtigungen.';
    try {
      const box = Office.context.mailbox;
      item = box.item;
      const sender = normalize(box.userProfile.emailAddress);
      const originalId = item?.itemId;
      if (!originalId || item.itemType !== Office.MailboxEnums.ItemType.Message || item.itemClass !== 'IPM.Note') {
        return await notify(item,'Wähle eine einzelne, ungeschützte E-Mail aus.',true);
      }
      const restId = box.convertToRestId(originalId, Office.MailboxEnums.RestVersion.v2_0);
      const mid = item.internetMessageId;
      const stillSelected = () => box.item?.itemId === originalId && normalize(box.userProfile.emailAddress) === sender;
      stage = 'Konfiguration nicht geladen.';
      const flag = await fetch(new URL('release.json', document.baseURI).href+'?v=' + Math.floor(Date.now()/30000),
        {cache:'no-store',credentials:'omit',referrerPolicy:'no-referrer',redirect:'error',signal:AbortSignal.timeout(10000)});
      if (!flag.ok) throw Object.assign(Error('release'),{status:flag.status});
      const release = await flag.json();
      stage = 'Anmeldung fehlgeschlagen. Prüfe das Microsoft-365-Konto und die App-Berechtigungen.';
      const {graph, target,slot} = await connect(box, sender);
      stage = 'Ordnerprüfung fehlgeschlagen.';
      const folders = await ReceiptMail.folders(graph);
      if (release.version !== 6 || release.enabled !== true || !Array.isArray(release.accounts) || !release.accounts.includes(slot)) {
        stage = 'Nachricht oder Anlagen nicht abrufbar. Im Testmodus wurde nichts gesendet.';
        const result=await ReceiptMail.diagnose(graph,folders,restId,mid,sender,target);
        // A paused command must always leave a visible notice on Outlook for Mac.
        return await notify(item,result,true,true);
      }
      if (!stillSelected()) return await notify(item,'Die Auswahl wurde geändert. Nichts gesendet.',true);
      stage = 'Verarbeitung unterbrochen. Prüfe „Gesendet“ und „Entwürfe“ vor einer manuellen Weiterleitung.';
      const run = () => ReceiptMail.forward({graph,folders,restId,mid,sender,target,stillSelected});
      const result = navigator.locks?.request ?
        await navigator.locks.request('receipt-'+await digest(sender+'|'+restId),{ifAvailable:true},lock=>lock?run():null) : await run();
      if (stillSelected()) await notify(item,result?.text || 'Die Nachricht wird bereits verarbeitet.',result?.error || false,true);
    } catch(e) {
      const explanation = e.safeText || (e.message === 'account' ? 'Dieses Postfach ist nicht freigegeben oder die Anmeldung passt nicht zur ausgewählten E-Mail.' :
        e.message === 'naa' ? 'Diese Outlook-Version unterstützt die Firmenanmeldung für das Add-in nicht.' : stage);
      const detail=[e.which,e.status,e.code && typeof e.code==='string' && /^[a-zA-Z0-9_]{1,34}$/.test(e.code)?e.code:null,e.message==='identity'?'ID':null].filter(Boolean).join(' ');
      await notify(item,(explanation+' (6'+(detail?' · '+detail:'')+')').slice(0,148),true);
    } finally {busy=false;event.completed();}
  }
  window.forwardReceipt = forwardReceipt;
  Office.onReady(()=>{});
  Office.actions.associate('forwardReceipt',forwardReceipt);
})();
