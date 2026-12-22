'use strict';
// Dedicated, user-delegated /me requests. No message bodies. Compare file contents in memory when Outlook sizes differ or a draft is unlinked.
const ReceiptMail = (() => {
  // Open extensions can be created on an existing, received message.
  // Only fixed names for the reservation and its optional recovery, never a new name per click.
  const extensionName='io.github.daniel3432.ReceiptForward';
  const select='?$select=id,parentFolderId,isDraft,internetMessageId,changeKey,hasAttachments,isRead,conversationId,conversationIndex,subject,lastModifiedDateTime';
  const extended="&$expand=extensions($filter="+encodeURIComponent("id eq '"+extensionName+"'")+")";
  const envelope = '?$select=id,isDraft,from,sender,toRecipients,ccRecipients,bccRecipients,parentFolderId,sentDateTime,hasAttachments,conversationId,conversationIndex,subject,createdDateTime,lastModifiedDateTime';
  const path = id => '/messages/' + encodeURIComponent(id);
  const pause = n => new Promise(resolve => setTimeout(resolve, n));
  const ok = text => ({text,error:false});
  const stop = text => ({text,error:true});
  const uncertain = 'Versand noch nicht bestätigt. Ein weiterer Klick prüft nur den Status. Bitte nicht manuell doppelt senden.';
  const halt = text => {throw Object.assign(Error('stop'),{safeText:text});};
  function client(token) {
    return async (method, route, body, etag) => {
      if (!/^(?:\?\$select=|\/messages\/|\/mailFolders\/)/.test(route) && !(method==='GET' && route.startsWith('/messages?$filter=conversationId%20eq%20'))) throw Error('route');
      const raw=method==='GET' && /^\/messages\/[^/?]+\/attachments\/[^/?]+\/\$value$/.test(route);
      const headers = {Authorization:'Bearer '+token,Prefer:'IdType="ImmutableId"',Accept:raw?'*/*':'application/json'};
      if (body !== undefined) headers['Content-Type']='application/json';
      if (etag) headers['If-Match']=etag;
      const response=await fetch('https://graph.microsoft.com/v1.0/me'+route,{
        method,headers,body:body===undefined?undefined:JSON.stringify(body),
        credentials:'omit',cache:'no-store',redirect:'error',referrerPolicy:'no-referrer',signal:AbortSignal.timeout(15000)
      });
      if (!response.ok) {
        const problem=await response.json().catch(()=>({}));
        const code=String(problem?.error?.code||'').replace(/[^a-zA-Z0-9_]/g,'').slice(0,34);
        throw Object.assign(Error('http'),{status:response.status,code});
      }
      if (raw) {
        if(response.status!==200) throw Error('attachment');
        const bytes=await response.arrayBuffer();
        if (!bytes.byteLength) throw Error('attachment');
        return Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256',bytes))).join('.');
      }
      if (method==='POST' && route.endsWith('/send')) {
        if (response.status!==202) throw Error('unexpected status');
        return;
      }
      if (method==='PATCH' && response.status===204) return;
      return response.json();
    };
  }
  async function folders(graph) {
    const names = ['archive','sentitems','drafts','outbox','deleteditems','junkemail'];
    const result={};
    // Keep headroom under Exchange's limit of four in-flight requests per mailbox.
    for(let i=0;i<names.length;i+=2) {
      await Promise.all(names.slice(i,i+2).map(async name=>{
        try {
          const f=await graph('GET','/mailFolders/'+name+'?$select=id');
          if(!f.id) throw Error('folder');
          result[name]=f.id;
        }catch(e){ throw Object.assign(Error('folder'),{which:name,status:e.status,code:e.code}); }
      }));
    }
    return result;
  }
  function stateOf(message) {
    const marker=message.extensions?.find(p=>p.extensionName?.toLowerCase()===extensionName.toLowerCase() ||
      (p.id||'').toLowerCase().endsWith('.'+extensionName.toLowerCase()));
    if(!marker) return null;
    const val=marker.receiptStatus;
    if(typeof val!=='string') throw Error('state');
    const s=JSON.parse(val);
    if(!s?.key || !['reserved','prepared','sending','sent'].includes(s.step) ||
       (s.step!=='reserved' && !s.draft) || (s.step==='prepared' && !s.tag)) throw Error('state');
    return s;
  }
  function correctEnvelope(m,sender,target) {
    const address=r=>r?.emailAddress?.address?.trim().toLowerCase();
    return m.toRecipients?.length===1 && address(m.toRecipients[0])===target &&
      m.ccRecipients?.length===0 && m.bccRecipients?.length===0 &&
      (!address(m.from) || address(m.from)===sender) &&
      (!address(m.sender) || address(m.sender)===sender);
  }
  async function files(graph,m) {
    if(m.hasAttachments===false) return [];
    const result=await graph('GET',path(m.id)+'/attachments?$select=id,name,size,isInline&$top=100');
    if(!Array.isArray(result.value)||result['@odata.nextLink']) halt('Anlagen nicht vollständig prüfbar. Bitte den Entwurf manuell prüfen.');
    const list=result.value.filter(a=>a.isInline!==true).map(a=>{
      if(typeof a.name!=='string' || !a.name || !Number.isSafeInteger(a.size) || a.size<0) halt('Anlagen nicht eindeutig. Bitte den Entwurf manuell prüfen.');
      return {id:a.id,name:a.name,size:a.size,type:a['@odata.type']};
    });
    if(m.hasAttachments && !list.length) halt('Anlagen fehlen. Bitte die Nachricht und den Entwurf prüfen.');
    return list;
  }
  // A Graph attachment size includes Outlook metadata. Never use a byte tolerance.
  // Match multisets, including repeated file names. Only Microsoft receives requests.
  async function verifyFiles(graph,src,original,draft,strict=false) {
    const forwarded=await files(graph,draft);
    const wrong='Anlagen weichen ab. Nichts gesendet. Bitte Original und Entwurf prüfen.';
    const same=(a,b)=>a.length===b.length && a.every((v,i)=>v===b[i]);
    const names=xs=>xs.map(a=>a.name).sort();
    if(!same(names(original),names(forwarded)) || (strict && !original.length)) halt(wrong);
    const meta=xs=>xs.map(a=>JSON.stringify([a.name,a.size])).sort();
    if(!strict && same(meta(original),meta(forwarded))) return;
    const signatures=async (m,items)=>{
      const values=[];
      for(const a of items){
        if(!a.id || a.type!=='#microsoft.graph.fileAttachment') halt('Dateianlagen nicht eindeutig prüfbar. Nichts gesendet. Bitte Entwurf prüfen.');
        const digest=await graph('GET',path(m.id)+'/attachments/'+encodeURIComponent(a.id)+'/$value');
        if(typeof digest!=='string' || !digest) throw Error('attachment');
        values.push(JSON.stringify([a.name,digest]));
      }
      return values.sort();
    };
    const [a,b]=await Promise.all([signatures(src,original),signatures(draft,forwarded)]);
    if(!same(a,b)) halt(wrong);
  }

  // A v4 reservation did not save its draft id before verification. Never
  // create a replacement. Only offer a single direct, unchanged forward.
  async function findDraft(graph,src,f,sender,target) {
    const unclear='Kein eindeutiger Entwurf. Bitte „Entwürfe“ und „Gesendet“ prüfen. Kein erneuter Versand.';
    if(!src.conversationId || !src.subject || !src.conversationIndex || !src.hasAttachments) halt(unclear+' (Original)');
    const filter=encodeURIComponent("conversationId eq '"+src.conversationId.replaceAll("'","''")+"'");
    const list=await graph('GET','/messages?$filter='+filter+'&$select=id,parentFolderId,isDraft,internetMessageId,conversationIndex&$top=10');
    if(list['@odata.nextLink'] || !Array.isArray(list.value) || list.value.length!==2)
      halt(unclear+' (Verlauf '+(list.value?.length??'?')+(list['@odata.nextLink']?'+':'')+')');
    const original=list.value.find(x=>x.isDraft===false && x.internetMessageId===src.internetMessageId &&
      x.conversationIndex===src.conversationIndex && x.parentFolderId===src.parentFolderId);
    if(!original?.id) halt(unclear+' (Original im Verlauf)');
    if(original.id!==src.id) {
      // Lookup by a mutable id and listing with ImmutableId may yield different ids.
      // Prove it is the very same message via its private reservation and change key.
      const linked=await graph('GET',path(original.id)+select+extended);
      const state=stateOf(src);
      if(!src.changeKey || linked.changeKey!==src.changeKey || linked.internetMessageId!==src.internetMessageId ||
         !state?.key || stateOf(linked)?.key!==state.key) halt(unclear+' (Original-ID)');
    }
    const candidate=list.value.find(x=>x.id && x.id!==original.id);
    if(!candidate?.isDraft || candidate.parentFolderId!==f.drafts) halt(unclear+' (Ordner)');
    const d=await graph('GET',path(candidate.id)+envelope);
    if(!d.isDraft || d.id!==candidate.id || d.parentFolderId!==f.drafts || !d['@odata.etag'] ||
       d.conversationId!==src.conversationId || !correctEnvelope(d,sender,target) ||
       d.from?.emailAddress?.address?.trim().toLowerCase()!==sender ||
       !/^(?:fw|fwd|wg):\s*/i.test(d.subject||'') ||
       d.subject.replace(/^(?:fw|fwd|wg):\s*/i,'')!==src.subject ||
       !d.conversationIndex) halt(unclear+' (Empfänger oder Betreff)');
    const index=atob(src.conversationIndex), child=atob(d.conversationIndex);
    if(index.length<22 || !child.startsWith(index) || child.length!==index.length+5) halt(unclear+' (Zuordnung)');
    const created=Date.parse(d.createdDateTime), changed=Date.parse(d.lastModifiedDateTime);
    if(!Number.isFinite(created) || !Number.isFinite(changed) || Math.abs(created-changed)>5000) halt(unclear+' (Änderungszeit)');
    if(Date.now()-created<180000) halt('Die Weiterleitung wurde gerade begonnen. Prüfe den Status in drei Minuten erneut. Nichts erneut gesendet.');
    await verifyFiles(graph,src,await files(graph,src),d,true);
    return d;
  }
  // In test mode only, surface validation outcomes without showing identifiers or mail contents.
  async function diagnoseMatch(graph,m,f,sender,target) {
    const filter=encodeURIComponent("conversationId eq '"+m.conversationId.replaceAll("'","''")+"'");
    const list=await graph('GET','/messages?$filter='+filter+'&$select=id,parentFolderId,isDraft,internetMessageId,conversationIndex&$top=10');
    const rows=list.value || [];
    const originals=rows.filter(x=>x.internetMessageId===m.internetMessageId);
    const drafts=rows.filter(x=>x.isDraft);
    const info=['Verlauf '+rows.length,'Original '+originals.length,'ID '+Number(rows.some(x=>x.id===m.id)),'Entwurf '+drafts.length];
    if(drafts.length===1) {
      const d=await graph('GET',path(drafts[0].id)+envelope);
      info.push('Ziel '+Number(correctEnvelope(d,sender,target)),'Ordner '+Number(d.parentFolderId===f.drafts));
      const a=atob(m.conversationIndex||''),b=atob(d.conversationIndex||'');
      info.push('Index '+[a.length,b.length,Number(b.startsWith(a))].join('/'));
      info.push('Zeit '+Math.round(Math.abs(Date.parse(d.createdDateTime)-Date.parse(d.lastModifiedDateTime))/1000));
      try{await verifyFiles(graph,m,await files(graph,m),d,true);info.push('Dateien OK');}
      catch(e){info.push('Dateien '+(e.status||e.safeText?.slice(0,12)||'?'))}
    }
    return info.join(' · ');
  }
  async function diagnose(graph,f,restId,mid,sender,target) {
    const m=await graph('GET',path(restId)+select+extended);
    if(!m.id || !mid || m.internetMessageId!==mid || !m['@odata.etag']) throw Error('identity');
    const state=stateOf(m);
    if(state?.step==='reserved' || state?.step==='prepared') {
      let match;
      try {match=await findDraft(graph,m,f,sender,target);}
      catch(error) {
        if(error.safeText && !error.safeText.startsWith('Anlagen weichen ab')) {
          const info=await diagnoseMatch(graph,m,f,sender,target);
          halt('Nur Test (5.1) · '+info);
        }
        throw error;
      }
      if(state.draft && (match.id!==state.draft || match['@odata.etag']!==state.tag)) halt('Entwurf wurde geändert. Nichts gesendet.');
      return 'Entwurf, Empfänger und Dateiinhalte stimmen überein. Testmodus, nichts gesendet. (5)';
    }
    const count=(await files(graph,m)).length;
    return 'Konto, Archiv und E-Mail geprüft. Anlagen gefunden – '+count+'. Testmodus, nichts gesendet. (5)';
  }
  async function checkSelected(graph,restId,mid) {
    const m=await graph('GET',path(restId)+select+extended);
    if(!m.id || !mid || m.internetMessageId!==mid || !m['@odata.etag']) throw Error('identity');
    stateOf(m);
    const attachments=await files(graph,m);
    return attachments.length;
  }
  async function forward({graph,folders:f,restId,mid,sender,target,stillSelected,sleep=pause}) {
    let fail = 'Prüfung fehlgeschlagen. Es wurde keine Weiterleitung gestartet.';
    const current=()=>{if(!stillSelected()) halt('Die Auswahl hat sich geändert. Es wurde nichts gesendet. Gegebenenfalls den Entwurf prüfen.');};
    try {
      if(!restId || !mid || !sender || !target || sender===target) return stop('Die Originalnachricht ist nicht eindeutig. Keine Weiterleitung.');
      current();
      const load = id=>graph('GET',path(id)+select+extended);
      let src=await load(restId);
      const srcId=src.id;
      const guard = m => {
        if(!srcId || m.id!==srcId || m.isDraft!==false || m.internetMessageId!==mid || !m.parentFolderId ||
           [f.drafts,f.sentitems,f.deleteditems,f.outbox,f.junkemail].includes(m.parentFolderId))
          halt('Bitte eine empfangene E-Mail aus einem regulären Ordner auswählen.');
      };
      guard(src);
      let state=stateOf(src);
      const save = async value => {
        const marker={ '@odata.type':'microsoft.graph.openTypeExtension',extensionName,
          receiptStatus:JSON.stringify(value) };
        if(!state) {
          if(value.step!=='reserved') throw Error('reservation');
          // POST creates this name once. Never replace a reservation on conflict.
          await graph('POST',path(srcId)+'/extensions',marker);
        } else {
          if(value.key!==state.key) throw Error('reservation');
          await graph('PATCH',path(srcId)+'/extensions/'+extensionName,marker);
        }
        src=await load(srcId);
        guard(src);
        const actual=stateOf(src);
        if(actual?.key!==value.key || actual.step!==value.step || actual.draft!==value.draft || actual.tag!==value.tag) throw Error('reservation');
        state=actual;
      };
      const refresh = async () => {
        src=await load(srcId);guard(src);
        const previous=stateOf(src);
        if(previous?.key!==state.key || previous.step!==state.step || previous.draft!==state.draft || previous.tag!==state.tag) throw Error('reservation');
      };
      if(state?.step==='sent' && src.parentFolderId===f.archive && src.isRead===true) return ok('Diese E-Mail wurde bereits weitergeleitet und archiviert.');
      let resume;
      if(state?.step==='reserved' || state?.step==='prepared') {
        fail='Vorhandene Weiterleitung nicht eindeutig prüfbar. Kein erneuter Versand. Bitte „Entwürfe“ und „Gesendet“ prüfen.';
        const d=await findDraft(graph,src,f,sender,target);
        await refresh();
        current();
        if(state.step==='reserved') {
          // A separate click explicitly confirms the exact draft shown by this check.
          await save({step:'prepared',key:state.key,draft:d.id,tag:d['@odata.etag']});
          return stop('Entwurf und Anlagen geprüft. Zum einmaligen Senden dieses Entwurfs erneut auf „Buchhaltung“ klicken. Noch nicht gesendet.');
        }
        if(state.draft!==d.id || state.tag!==d['@odata.etag']) return stop('Der Entwurf hat sich geändert. Nichts gesendet. Bitte manuell prüfen.');
        // One cross-device claim for this recovery. A conflict never retries a submission.
        await graph('POST',path(srcId)+'/extensions',{'@odata.type':'microsoft.graph.openTypeExtension',
          extensionName:extensionName+'.Resume',reservation:state.key});
        await refresh();
        current();
        resume=d;
      }
      if(!state || resume) {
        const attachments=resume?null:await files(graph,src);
        current();
        const key=resume?state.key:crypto.randomUUID();
        if(!resume) {
          fail='Bearbeitung bereits gestartet oder Nachricht geändert. Bitte „Entwürfe“ und „Gesendet“ prüfen.';
          await save({step:'reserved',key});
        }
        current();
        fail='Die Weiterleitung wurde nicht gesendet. Bitte „Entwürfe“ prüfen. Eine erneute automatische Sendung ist gesperrt.';
        const draft=resume || await graph('POST',path(srcId)+'/createForward',{
          message:{toRecipients:[{emailAddress:{address:target}}]},comment:''
        });
        if(!draft.id || draft.id===srcId) throw Error('draft');
        const ready=await graph('GET',path(draft.id)+envelope);
        if(ready.id!==draft.id || !ready.isDraft || ready.parentFolderId!==f.drafts ||
           !correctEnvelope(ready,sender,target)) halt('Absender oder Empfänger im Entwurf weicht ab. Nichts gesendet. Bitte „Entwürfe“ prüfen.');
        if(!ready['@odata.etag'] || (resume && ready['@odata.etag']!==resume['@odata.etag']))
          halt('Entwurf geändert. Nichts gesendet. Bitte „Entwürfe“ prüfen.');
        if(!resume) {
          fail='Anlagen nicht vollständig prüfbar. Nichts gesendet. Bitte „Entwürfe“ prüfen.';
          await verifyFiles(graph,src,attachments,ready);
        }
        await refresh();
        current();
        fail='Versand nicht gestartet. Status konnte nicht sicher gespeichert werden. Bitte „Entwürfe“ prüfen.';
        await save({step:'sending',key,draft:draft.id});
        // Only the creator or the exclusive recovery claim may submit this draft.
        const checked=await graph('GET',path(draft.id)+envelope);
        if (checked.id!==draft.id || !checked.isDraft || checked.parentFolderId!==f.drafts || !checked['@odata.etag'] ||
            checked['@odata.etag']!==ready['@odata.etag'] || !correctEnvelope(checked,sender,target))
          halt('Entwurf wurde geändert. Es wurde nichts gesendet. Bitte manuell prüfen.');
        current();
        fail=uncertain;
        await graph('POST',path(draft.id)+'/send',undefined,checked['@odata.etag']);
      }
      fail=uncertain;
      if(state.step==='sending') {
        let confirmed=false;
        for(const delay of [0,500,900,1500,2500,4000,5000]) {
          if(delay) await sleep(delay);
          try {
            const sent=await graph('GET',path(state.draft)+envelope);
            if(sent.id===state.draft && sent.isDraft===false && sent.parentFolderId===f.sentitems &&
               sent.sentDateTime && sent.from?.emailAddress?.address?.toLowerCase()===sender &&
               correctEnvelope(sent,sender,target)) {confirmed=true;break;}
          } catch(e) {if(e.status!==404) throw e;}
        }
        if(!confirmed) return stop(uncertain);
        fail='Weitergeleitet. Die Ablage ist noch offen. Nochmals klicken, um nur die Ablage zu wiederholen.';
        await refresh();
        await save({...state,step:'sent'});
      }
      fail='Bereits gesendet. Archivierung fehlgeschlagen. Erneut klicken, um nur die Ablage nachzuholen.';
      if(state.step!=='sent') throw Error('unconfirmed');
      if(src.isRead!==true) {
        if(!src['@odata.etag']) throw Error('missing tag');
        await graph('PATCH',path(srcId),{isRead:true},src['@odata.etag']);
        await refresh();
        if(src.isRead!==true) throw Error('read');
      }
      if(src.parentFolderId!==f.archive) {
        const moved=await graph('POST',path(srcId)+'/move',{destinationId:f.archive});
        if(moved.parentFolderId!==f.archive || moved.isRead!==true) return stop('Gesendet. Bitte Ablage und Lesestatus im Archiv prüfen.');
      }
      return ok('An die Buchhaltung weitergeleitet und archiviert.');
    } catch(e) {
      const code=typeof e.code==='string' && /^[a-zA-Z0-9_]{1,34}$/.test(e.code)?e.code:e.status;
      return stop((e.safeText || (fail+(code?' ('+code+')':''))).slice(0,148));
    }
  }
  return {client,folders,checkSelected,diagnose,forward};
})();
if(typeof module!=='undefined' && module.exports) module.exports=ReceiptMail;
