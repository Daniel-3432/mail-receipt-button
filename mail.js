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
  const folderNames=['inbox','archive','sentitems','drafts','outbox','deleteditems','junkemail'];
  const profileRoute='?$select=id,mail,userPrincipalName';
  const folderRoute=name=>'/mailFolders/'+name+'?$select=id';
  const transient=status=>[429,502,503,504].includes(status);
  function retryDelay(raw,attempt) {
    const seconds=Number(raw);
    if(raw && !Number.isFinite(seconds)) {
      const ms=Date.parse(raw)-Date.now();
      if(Number.isFinite(ms)) return Math.max(250,ms);
    }
    return raw && seconds>0 ? Math.ceil(seconds*1000) : 400*(2**attempt);
  }
  async function readRetry(request) {
    for(let i=0;;i++) {
      try { return await request(); }
      catch(e) {
        if(i>=2 || !(transient(e.status)||e.name==='TimeoutError'||e.name==='TypeError')) throw e;
        const wait=retryDelay(e.retryAfter,i);
        if(wait>12000) throw e;
        await pause(wait);
      }
    }
  }
  function client(token) {
    const options={credentials:'omit',cache:'no-store',redirect:'error',referrerPolicy:'no-referrer'};
    const immutable='IdType="ImmutableId"';
    const base='https://graph.microsoft.com/v1.0';
    const send=async(method,route,body,etag)=>{
      const raw=method==='GET' && /^\/messages\/[^/?]+\/attachments\/[^/?]+\/\$value$/.test(route);
      const headers = {Authorization:'Bearer '+token,Prefer:immutable,Accept:raw?'*/*':'application/json'};
      if (body !== undefined) headers['Content-Type']='application/json';
      if (etag) headers['If-Match']=etag;
      const response=await fetch(base+'/me'+route,{
        method,headers,body:body===undefined?undefined:JSON.stringify(body),...options,signal:AbortSignal.timeout(route.startsWith('/mailFolders/archive/messages?')?3000:12000)
      });
      if (!response.ok) {
        const problem=await response.json().catch(()=>({}));
        const code=String(problem?.error?.code||'').replace(/[^a-zA-Z0-9_]/g,'').slice(0,34);
        throw Object.assign(Error('http'),{status:response.status,code,retryAfter:response.headers?.get?.('Retry-After')});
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
    const graph=async(method,route,body,etag)=>{
      if (!/^(?:\?\$select=|\/messages\/|\/mailFolders\/)/.test(route) && !(method==='GET' && route.startsWith('/messages?$filter=conversationId%20eq%20'))) throw Error('route');
      // Only reads can retry. In particular never repeat a submission on a timeout.
      // Optional recovery lookup must not stall normal forwarding or the next click.
      if(method==='GET' && route.startsWith('/mailFolders/archive/messages?')) return send(method,route);
      return method==='GET'?readRetry(()=>send(method,route)):send(method,route,body,etag);
    };
    // Fixed, read-only bootstrap. A single round trip instead of eight separate calls.
    graph.bootstrap=async()=>{
      const routes=[profileRoute,...folderNames.map(folderRoute)];
      const requests=routes.map((r,i)=>({id:String(i+1),method:'GET',url:'/me'+r,headers:{Prefer:immutable}}));
      const batch=async()=>{
        const r=await fetch(base+'/$batch',{...options,method:'POST',
          headers:{Authorization:'Bearer '+token,'Content-Type':'application/json',Accept:'application/json'},
          body:JSON.stringify({requests}),signal:AbortSignal.timeout(10000)});
        if(!r.ok) throw Object.assign(Error('bootstrap'),{status:r.status,retryAfter:r.headers?.get?.('Retry-After')});
        const data=await r.json();
        if(!Array.isArray(data.responses)) throw Error('bootstrap');
        const map=new Map(data.responses.map(row=>[row.id,row]));
        const rows=requests.map(q=>map.get(q.id));
        const bad=rows.find(row=>!row || row.status!==200 || !row.body?.id);
        if(rows.some(row=>!row)||map.size!==routes.length||data.responses.length!==routes.length) throw Error('bootstrap');
        if(bad) throw Object.assign(Error('bootstrap'),{status:bad.status,retryAfter:bad.headers?.['Retry-After']??bad.headers?.['retry-after']});
        const f={};folderNames.forEach((name,i)=>{f[name]=rows[i+1].body.id});
        if(new Set(Object.values(f)).size!==folderNames.length) throw Error('folder');
        return {me:rows[0].body,folders:f};
      };
      try {return await readRetry(batch);}
      catch(e) {
        if(transient(e.status)||[401,403].includes(e.status)||e.message==='folder') throw e;
        const me=await graph('GET',profileRoute);
        return {me,folders:await folders(graph)};
      }
    };
    return graph;
  }
  async function folders(graph) {
    const names = folderNames;
    const result={};
    // Keep headroom under Exchange's limit of four in-flight requests per mailbox.
    for(let i=0;i<names.length;i+=2) {
      await Promise.all(names.slice(i,i+2).map(async name=>{
        try {
          const f=await graph('GET',folderRoute(name));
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
  async function verifyFiles(graph,src,original,draft,strict=false,preloaded) {
    const forwarded=preloaded??await files(graph,draft);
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

  // A manual forward can coexist with an abandoned automatic draft. Check
  // the existing conversation before creating or reopening anything.
  async function history(graph,src,target) {
    if(!src.conversationId || !target) halt('Verlauf nicht eindeutig. Nichts gesendet. Bitte „Gesendet“ und „Entwürfe“ prüfen.');
    const filter=encodeURIComponent("conversationId eq '"+src.conversationId.replaceAll("'","''")+"'");
    const list=await graph('GET','/messages?$filter='+filter+
      '&$select=id,parentFolderId,isDraft,internetMessageId,conversationIndex,toRecipients,ccRecipients,bccRecipients&$top=50');
    if(!Array.isArray(list.value) || list['@odata.nextLink']) halt('Verlauf nicht vollständig prüfbar. Nichts gesendet.');
    const original=x=>x.id===src.id || (x.internetMessageId===src.internetMessageId && !x.isDraft);
    if(!list.value.some(original)) halt('Original im Verlauf noch nicht bestätigt. Bitte später prüfen. Nichts gesendet.');
    const related=list.value.filter(x=>{
      if(original(x)) return false;
      const addresses=[...(x.toRecipients||[]),...(x.ccRecipients||[]),...(x.bccRecipients||[])];
      if(!addresses.some(r=>r.emailAddress?.address?.trim().toLowerCase()===target)) return false;
      if(!src.conversationIndex || !x.conversationIndex) return true;
      // Independent branches in long threads can contain different invoices.
      try {
        const a=atob(src.conversationIndex),b=atob(x.conversationIndex);
        if(a.length>=22 && b.length>=22 && a.slice(0,22)===b.slice(0,22)) return b.startsWith(a);
      }catch{}
      return true;
    });
    return {list,existing:related.some(x=>x.isDraft!==true),drafts:related.filter(x=>x.isDraft)};
  }
  const duplicate='Es gibt schon eine Weiterleitung an die Buchhaltung. Nichts erneut gesendet. Bitte „Gesendet“ prüfen.';
  const draftNotice='Es gibt schon einen Entwurf an die Buchhaltung. Nichts gesendet. Bitte „Entwürfe“ prüfen.';
  // A v4 reservation did not save its draft id before verification. Never
  // create a replacement. Only offer a single direct, unchanged forward.
  async function findDraft(graph,src,f,sender,target,previous) {
    const unclear='Kein eindeutiger Entwurf. Bitte „Entwürfe“ und „Gesendet“ prüfen. Kein erneuter Versand.';
    if(!src.conversationId || !src.subject || !src.conversationIndex || !src.hasAttachments) halt(unclear+' (Original)');
    const review=previous || await history(graph,src,target);
    if(review.existing) halt(duplicate);
    const list=review.list;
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
  async function diagnose(graph,f,restId,mid,sender,target) {
    const m=await graph('GET',path(restId)+select+extended);
    if(!m.id || !mid || m.internetMessageId!==mid || !m['@odata.etag']) throw Error('identity');
    const state=stateOf(m);
    const h=await history(graph,m,target);
    if(h.existing || state?.step==='sent') return 'Testmodus · Weiterleitung erkannt. Status '+(state?.step||'ohne Markierung')+', Entwürfe '+h.drafts.length+'. Nichts gesendet. (8)';
    if(state?.step==='reserved' || state?.step==='prepared') {
      const match=await findDraft(graph,m,f,sender,target,h);
      if(state.draft && (match.id!==state.draft || match['@odata.etag']!==state.tag)) halt('Entwurf wurde geändert. Nichts gesendet.');
      return 'Entwurf, Empfänger und Dateiinhalte stimmen überein. Testmodus, nichts gesendet. (8)';
    }
    const count=(await files(graph,m)).length;
    return 'Konto, Archiv und E-Mail geprüft. Anlagen gefunden – '+count+'. Testmodus, nichts gesendet. (8)';
  }
  async function checkSelected(graph,restId,mid) {
    const m=await graph('GET',path(restId)+select+extended);
    if(!m.id || !mid || m.internetMessageId!==mid || !m['@odata.etag']) throw Error('identity');
    stateOf(m);
    const attachments=await files(graph,m);
    return attachments.length;
  }
  // One fixed Outlook property. A pending value belongs to one item in this
  // mailbox only. No local queue, message contents or credentials are stored.
  const ticketId='String {d85cd2a7-2cb3-4b9b-a29f-fb2c1f5a0ec0} Name ReceiptPending';
  const prefix='pending8|', grace=6*60*1000;
  const ticketFields='?$select=id,parentFolderId,isRead,isDraft,internetMessageId,hasAttachments,conversationId,conversationIndex,changeKey,lastModifiedDateTime'+
    '&$expand=singleValueExtendedProperties($filter='+encodeURIComponent("id eq '"+ticketId+"'")+')';
  const ticketData=value=>[{id:ticketId,value}];
  const ticketOf=m=>m.singleValueExtendedProperties?.find(p=>p.id?.toLowerCase()===ticketId.toLowerCase())?.value;
  const getTicket=(graph,id)=>graph('GET',path(id)+ticketFields);
  const sameOriginal=(m,t)=>m.id===t.id && m.internetMessageId===t.mid && m.isDraft===false;
  const owns=(m,t)=>sameOriginal(m,t) && ticketOf(m)===t.value;
  const routeIn=(folder,id)=>'/mailFolders/'+folder+path(id)+'/move';
  function sentProof(sent,id,f,sender,target) {
    return sent.id===id && sent.isDraft===false && sent.parentFolderId===f.sentitems &&
      Boolean(sent.sentDateTime) && sent.from?.emailAddress?.address?.toLowerCase()===sender &&
      correctEnvelope(sent,sender,target);
  }
  // Resolve the original immutable ID from the conversation. Some lookups by
  // an old REST ID echo that ID even with the ImmutableId preference.
  function stableId(src,review) {
    const matches=review.list.value.filter(x=>x.id && x.isDraft===false &&
      x.internetMessageId===src.internetMessageId && x.parentFolderId===src.parentFolderId &&
      (!src.conversationIndex || x.conversationIndex===src.conversationIndex));
    const exact=matches.find(x=>x.id===src.id);
    return exact?.id || (matches.length===1 && src.conversationIndex && src.changeKey ? matches[0].id : null);
  }
  async function park(graph,f,src,review,t,current) {
    const id=stableId(src,review);
    if(!id || !src['@odata.etag']) halt('Posteingang nicht eindeutig. Nichts gesendet. Bitte die Mail noch einmal öffnen.');
    if(id!==src.id) {
      const byId=await graph('GET',path(id)+select+extended);
      if(byId.id!==id || byId.changeKey!==src.changeKey || byId.internetMessageId!==src.internetMessageId ||
         byId.parentFolderId!==f.inbox || byId.isDraft!==false || stateOf(byId) || !byId['@odata.etag']) throw Error('identity');
      src=byId;
    }
    const value=prefix+Date.now()+'|'+crypto.randomUUID()+'|'+id;
    current();
    // Only the matching revision is eligible. Keep unfinished work unread.
    const marked=await graph('PATCH',path(id),{isRead:false,singleValueExtendedProperties:ticketData(value)},src['@odata.etag']);
    Object.assign(t,{id,mid:src.internetMessageId,value});
    // A PATCH response may omit extended properties. Never move an item
    // without first verifying its own recoverable ticket.
    const queued=marked && owns(marked,t) && marked['@odata.etag'] ? marked : await getTicket(graph,id);
    if(!owns(queued,t) || queued.parentFolderId!==f.inbox || queued.isRead!==false || !queued['@odata.etag']) throw Error('mark');
    current();
    await graph('POST',routeIn('inbox',id),{destinationId:f.archive},queued['@odata.etag']);
    const archived=await getTicket(graph,id);
    if(!owns(archived,t) || archived.parentFolderId!==f.archive || archived.isRead!==false) throw Error('archive');
    return archived;
  }
  // Return only our own original, never a draft, copy or manually moved item.
  async function settle(graph,f,t,confirmed,boundAccount) {
    if(!boundAccount()) return false;
    let m=await getTicket(graph,t.id);
    if(!owns(m,t) || !m['@odata.etag']) return false;
    if(confirmed && m.parentFolderId!==f.archive) return false;
    if(!confirmed && m.parentFolderId===f.archive) {
      if(!boundAccount()) return false;
      await graph('POST',routeIn('archive',m.id),{destinationId:f.inbox},m['@odata.etag']);
      m=await getTicket(graph,t.id);
    }
    if(!owns(m,t) || m.parentFolderId!==(confirmed?f.archive:f.inbox) || !m['@odata.etag'] || !boundAccount()) return false;
    await graph('PATCH',path(m.id),{isRead:confirmed,singleValueExtendedProperties:ticketData('closed')},m['@odata.etag']);
    const after=await getTicket(graph,t.id);
    return sameOriginal(after,t) && after.parentFolderId===m.parentFolderId && after.isRead===confirmed &&
      ticketOf(after)==='closed';
  }
  // Recover interrupted moves on a subsequent authorized click. This routine
  // cannot create or send a forward. Ignore current, recent and unrelated mail.
  function staleTicket(m,f) {
    const value=ticketOf(m),parts=(value||'').split('|');
    return m.parentFolderId===f.archive && m.isDraft===false && m.internetMessageId &&
      Date.now()-Date.parse(m.lastModifiedDateTime)>grace && parts.length===4 &&
      parts[0]==='pending8' && /^\d{13}$/.test(parts[1]) && Date.now()-Number(parts[1])>grace &&
      /^[a-f0-9-]{36}$/.test(parts[2]) && parts[3]===m.id;
  }
  async function recover({graph,folders:f,mid,sender,target,boundAccount}) {
    if(!f.inbox || !f.archive || !boundAccount()) return;
    const filter="singleValueExtendedProperties/any(p:p/id eq '"+ticketId+"' and startswith(p/value,'"+prefix+"'))";
    const list=await graph('GET','/mailFolders/archive/messages?$filter='+encodeURIComponent(filter)+
      '&$select=id,parentFolderId,internetMessageId,isDraft,lastModifiedDateTime&$top=6');
    const old=m=>m.isDraft===false && m.parentFolderId===f.archive && m.id && m.internetMessageId &&
      m.internetMessageId!==mid && Date.now()-Date.parse(m.lastModifiedDateTime)>grace;
    for(const row of (list.value||[]).filter(old).slice(0,3)) {
      if(!boundAccount()) break;
      try {
        const m=await getTicket(graph,row.id);
        const value=ticketOf(m);
        if(!staleTicket(m,f) || row.id!==m.id || m.internetMessageId!==row.internetMessageId) continue;
        const original=await graph('GET',path(m.id)+select+extended);
        if(!old(original) || original.id!==m.id || original.internetMessageId!==m.internetMessageId ||
          original.changeKey!==m.changeKey) continue;
        const state=stateOf(original);
        let confirmed=state?.step==='sent';
        if(state?.step==='sending') {
          try { confirmed=sentProof(await graph('GET',path(state.draft)+envelope),state.draft,f,sender,target); }
          catch(e) { if(e.status!==404) throw e; }
        }
        await settle(graph,f,{id:m.id,mid:m.internetMessageId,value},confirmed,boundAccount);
      } catch { /* Leave the pending property intact if the service is offline. */ }
    }
  }

  async function forward(input) {
    const {graph,folders:f,boundAccount}=input;
    const t={};
    const result=await processItem(input,t);
    if(!t.id) return result;
    // Every early return, including attachment mismatches and timeouts, lands here.
    try {
      if(await settle(graph,f,t,Boolean(t.confirmed),boundAccount))
        return t.confirmed?ok('An die Buchhaltung weitergeleitet und archiviert.'):result;
    } catch { /* An interrupted action stays identifiable in the mailbox. */ }
    return stop('Ablage offen. Bitte Archiv, Posteingang und „Gesendet“ prüfen. Kein automatischer Neuversand.');
  }
  async function processItem({graph,folders:f,restId,mid,sender,target,boundAccount,sleep=pause},t) {
    let fail = 'Prüfung fehlgeschlagen. Es wurde keine Weiterleitung gestartet.';
    const current=()=>{if(!boundAccount()) halt('Das Geschäftskonto hat sich geändert. Nichts gesendet. Bitte „Entwürfe“ prüfen.');};
    try {
      if(!restId || !mid || !sender || !target || sender===target) return stop('Die Originalnachricht ist nicht eindeutig. Keine Weiterleitung.');
      current();
      const load = id=>graph('GET',path(id)+select+extended);
      let src=await load(restId);
      let srcId=src.id;
      const guard = m => {
        if(t.id && m.parentFolderId!==f.archive) halt('Das Original wurde verschoben. Bitte „Gesendet“ und „Entwürfe“ prüfen.');
        if(!srcId || m.id!==srcId || m.isDraft!==false || m.internetMessageId!==mid || !m.parentFolderId ||
           [f.drafts,f.sentitems,f.deleteditems,f.outbox,f.junkemail].includes(m.parentFolderId))
          halt('Bitte eine empfangene E-Mail aus einem regulären Ordner auswählen.');
      };
      guard(src);
      let state=stateOf(src);
      const save = async (value,verifyDraft) => {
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
        const [fresh,checked]=await Promise.all([load(srcId),verifyDraft?graph('GET',path(verifyDraft)+envelope):null]);
        src=fresh;
        guard(src);
        const actual=stateOf(src);
        if(actual?.key!==value.key || actual.step!==value.step || actual.draft!==value.draft || actual.tag!==value.tag) throw Error('reservation');
        state=actual;
        return checked;
      };
      const refresh = async () => {
        src=await load(srcId);guard(src);
        const previous=stateOf(src);
        if(previous?.key!==state.key || previous.step!==state.step || previous.draft!==state.draft || previous.tag!==state.tag) throw Error('reservation');
      };
      if(src.parentFolderId===f.archive && (!state || state.step!=='sent' || !src.isRead)) {
        const parked=await getTicket(graph,srcId);
        if(ticketOf(parked)?.startsWith(prefix)) {
          if(staleTicket(parked,f) && parked.internetMessageId===mid && parked.id===srcId && parked.changeKey===src.changeKey) {
            Object.assign(t,{id:srcId,mid,value:ticketOf(parked),confirmed:state?.step==='sent'});
            if(!['sent','sending'].includes(state?.step))
              return stop('Unterbrochene Mail zurück im Posteingang. Bitte „Gesendet“ und „Entwürfe“ prüfen. Nichts erneut gesendet.');
          } else if(!['sent','sending'].includes(state?.step)) {
            return stop('Die Mail ist noch in Bearbeitung. Bitte „Gesendet“ und „Entwürfe“ prüfen. Kein neuer Versand.');
          }
        }
      }
      if(state?.step==='sent' && src.parentFolderId===f.archive && src.isRead===true) return ok('Diese E-Mail wurde bereits weitergeleitet und archiviert.');
      let resume;
      if(state?.step==='reserved' || state?.step==='prepared') {
        fail='Vorhandene Weiterleitung nicht eindeutig prüfbar. Kein erneuter Versand. Bitte „Entwürfe“ und „Gesendet“ prüfen.';
        const d=await findDraft(graph,src,f,sender,target);
        await refresh();
        current();
        if(state.draft && (state.draft!==d.id || state.tag!==d['@odata.etag']))
          return stop('Der Entwurf hat sich geändert. Nichts gesendet. Bitte manuell prüfen.');
        if(state.step==='reserved') {
          // A separate click explicitly confirms the exact draft shown by this check.
          await save({step:'prepared',key:state.key,draft:d.id,tag:d['@odata.etag']});
          return stop('Entwurf und Anlagen geprüft. Zum einmaligen Senden dieses Entwurfs erneut auf „Buchhaltung“ klicken. Noch nicht gesendet.');
        }
        // One cross-device claim for this recovery. A conflict never retries a submission.
        await graph('POST',path(srcId)+'/extensions',{'@odata.type':'microsoft.graph.openTypeExtension',
          extensionName:extensionName+'.Resume',reservation:state.key});
        await refresh();
        current();
        resume=d;
      }
      if(!state || resume) {
        const review=resume?null:await history(graph,src,target);
        if(review?.existing) return stop(duplicate);
        if(review?.drafts.length) return stop(draftNotice);
        current();
        if(!resume && f.inbox && f.inbox!==f.archive && src.parentFolderId===f.inbox) {
          fail='Die frühe Archivierung konnte nicht bestätigt werden. Nichts gesendet. Bitte Posteingang und Archiv prüfen.';
          src=await park(graph,f,src,review,t,current);
          srcId=t.id;
          guard(src);
        }
        fail='Anlagen nicht abrufbar. Nichts gesendet.';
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
        const [ready,copied]=await Promise.all([graph('GET',path(draft.id)+envelope),
          !resume && attachments.length ? files(graph,{id:draft.id,hasAttachments:true}) : null]);
        if(ready.id!==draft.id || !ready.isDraft || ready.parentFolderId!==f.drafts ||
           !correctEnvelope(ready,sender,target)) halt('Absender oder Empfänger im Entwurf weicht ab. Nichts gesendet. Bitte „Entwürfe“ prüfen.');
        if(!ready['@odata.etag'] || (resume && ready['@odata.etag']!==resume['@odata.etag']))
          halt('Entwurf geändert. Nichts gesendet. Bitte „Entwürfe“ prüfen.');
        if(!resume) {
          fail='Anlagen nicht vollständig prüfbar. Nichts gesendet. Bitte „Entwürfe“ prüfen.';
          try {
            if(copied && ready.hasAttachments!==true) halt('Anlagen nicht bestätigt. Bitte „Entwürfe“ prüfen.');
            await verifyFiles(graph,src,attachments,ready,false,copied);
          }
          catch (issue) {
            // Keep the exact id and tag if a comparison is interrupted. Never recreate the draft.
            await refresh();
            await save({step:'reserved',key,draft:ready.id,tag:ready['@odata.etag']});
            throw issue;
          }
        }
        // Recheck manual forwards immediately before the single submission.
        const [,latest]=await Promise.all([refresh(),history(graph,src,target)]);
        if(latest.existing) return stop(duplicate);
        if(latest.drafts.some(d=>d.id!==draft.id)) return stop(draftNotice);
        current();
        fail='Versand nicht gestartet. Status konnte nicht sicher gespeichert werden. Bitte „Entwürfe“ prüfen.';
        const checked=await save({step:'sending',key,draft:draft.id},draft.id);
        // Only the creator or the exclusive recovery claim may submit this draft.
        if (checked.id!==draft.id || !checked.isDraft || checked.parentFolderId!==f.drafts || !checked['@odata.etag'] ||
            checked['@odata.etag']!==ready['@odata.etag'] || !correctEnvelope(checked,sender,target))
          halt('Entwurf wurde geändert. Es wurde nichts gesendet. Bitte manuell prüfen.');
        current();
        fail=uncertain;
        try {
          await graph('POST',path(draft.id)+'/send',undefined,checked['@odata.etag']);
        } catch(e) {
          // A lost response does not imply failure. Check the same immutable
          // ID below without ever submitting a second time.
          if(e.status && !transient(e.status) && ![408,500].includes(e.status)) throw e;
          if(e.status===429) throw e;
        }
      }
      fail=uncertain;
      if(state.step==='sending') {
        let confirmed=false;
        for(const delay of [0,500,900,1500,2500,4000,5000]) {
          if(delay) await sleep(delay);
          try {
            const sent=await graph('GET',path(state.draft)+envelope);
            if(sentProof(sent,state.draft,f,sender,target)) {confirmed=true;break;}
          } catch(e) {if(e.status!==404) throw e;}
        }
        if(!confirmed) return stop(uncertain);
        t.confirmed=true;
        fail='Weitergeleitet. Die Ablage ist noch offen. Nochmals klicken, um nur die Ablage zu wiederholen.';
        await refresh();
        await save({...state,step:'sent'});
      }
      fail='Bereits gesendet. Archivierung fehlgeschlagen. Erneut klicken, um nur die Ablage nachzuholen.';
      if(state.step!=='sent') throw Error('unconfirmed');
      if(t.id) return ok('An die Buchhaltung weitergeleitet und archiviert.');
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
  return {client,folders,checkSelected,diagnose,forward,recover};
})();
if(typeof module!=='undefined' && module.exports) module.exports=ReceiptMail;
