    /**
     * سامانه ثبت و کنترل ضايعات - Google Apps Script backend
     * نصب: در يک پروژه Apps Script متصل به Google Sheet قرار دهيد.
     * شناسه شيت و رمز مدير اوليه از Script Properties خوانده مي‌شوند.
     */
    const SPREADSHEET_ID_PROPERTY = 'SPREADSHEET_ID';
    const BOOTSTRAP_ADMIN_PASSWORD_PROPERTY = 'BOOTSTRAP_ADMIN_PASSWORD';
    const BOOTSTRAP_ADMIN_USERNAME = 'admin';
    const USERS_SHEET = 'Users';
    const ARCHIVE_SHEET = 'Deleted_Archive';
    const TOKEN_TTL_SECONDS = 21600; // 6 ساعت
    const HASH_ROUNDS = 12000;

    function setupOnce() {
      const ss = ss_();
      let sh = ss.getSheetByName(USERS_SHEET);
      if (!sh) {
        sh = ss.insertSheet(USERS_SHEET);
        sh.appendRow(['username','salt','passwordHash','role','active','createdAt','permissions']);
      }
      if (sh.getLastColumn() < 7) sh.getRange(1,7).setValue('permissions');
      const values = sh.getDataRange().getValues();
      const exists = values.slice(1).some(r => String(r[0]).toLowerCase() === BOOTSTRAP_ADMIN_USERNAME.toLowerCase());
      if (!exists) {
        const bootstrapPassword=String(PropertiesService.getScriptProperties().getProperty(BOOTSTRAP_ADMIN_PASSWORD_PROPERTY)||'');
        if (bootstrapPassword.length < 12) throw new Error('ابتدا Script Property با نام BOOTSTRAP_ADMIN_PASSWORD و يک رمز تصادفي حداقل 12 کاراکتري تنظيم کنيد.');
        const salt = Utilities.getUuid();
        sh.appendRow([BOOTSTRAP_ADMIN_USERNAME, salt, passwordHash_(bootstrapPassword, salt), 'admin', true, new Date(), JSON.stringify(['entry','records','reports','master']),1]);
      }
      return 'راه‌اندازي اوليه انجام شد. رمز مدير را در جاي امن نگهداري کنيد.';
    }

    function doGet(e) {
  // بررسی سلامت API با افزودن ?health=1 به آدرس
  if (e && e.parameter && e.parameter.health === '1') {
    try {
      const ss = ss_();
      const admin = ss.getSheetByName('admin');
      const users = ss.getSheetByName(USERS_SHEET);

      if (!admin || !users) {
        throw new Error('شیت admin یا Users پیدا نشد.');
      }

      return json_({
        ok: true,
        data: {
          service: 'Waste Management API',
          status: 'ready',
          spreadsheetAccessible: true,
          adminSheetFound: true,
          usersSheetFound: true,
        }
      });
    } catch (err) {
      return json_({
        ok: false,
        error: String(err && err.message ? err.message : err)
      });
    }
  }

  // نمایش صفحه اصلی برنامه
  return HtmlService
    .createHtmlOutputFromFile('index')
    .setTitle('سامانه ثبت و کنترل ضایعات')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
    function doPost(e) {
      try {
        const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
        const action = String(body.action || '');
        let data;
        if (action === 'loginUsers') {
          data = {users:userRows_().filter(u=>u.active).map(u=>({username:u.username}))};
        } else if (action === 'login') data = login_(body);
        else {
          const session = requireSession_(body.token);
          switch (action) {
            case 'sync': requirePage_(session,'entry'); data = sync_(session, body.operations || []); break;
            case 'listEditWorkflow': requireAnyPage_(session,['entry','records']); data = listWasteEditWorkflow_(session); break;
            case 'requestRecordEdit': requirePage_(session,'entry'); data = requestWasteRecordEdit_(session,body.id,body.reason); break;
            case 'reviewRecordEdit': requireAdmin_(session); data = reviewWasteRecordEdit_(session,body.requestId,body.decision,body.note); break;
            case 'listRecords': requirePage_(session,'records'); data = listRecords_(session); break; // سوابق عادي: کاربر فقط رکوردهاي خودش، مدير همه
            case 'listDashboardRecords': requirePage_(session,'reports'); data = listDashboardRecords_(session); break;
            case 'listSharedRecords': requirePage_(session,'records'); data = listDashboardRecords_(session); break; // داشبورد فقط‌خواندني مشترک براي همه کاربران واردشده
            case 'getMasterData': requireAnyPage_(session,['entry','reports','master']); data = getMasterData_(); break;
            case 'saveMasterData': requireAdmin_(session); data = saveMasterData_(body.master); break;
            case 'listDeletedRecords': requireAdmin_(session); data = listDeletedRecords_(); break;
            case 'restoreDeletedRecord': requireAdmin_(session); data = restoreDeletedRecord_(body); appendWasteEditAudit_({recordId:body.id,username:session.username,role:session.role,type:'بازیابی رکورد',description:'رکورد از بایگانی بازیابی شد.'}); break;
            case 'deleteArchivedRecord': requireAdmin_(session); data = deleteArchivedRecord_(body); appendWasteEditAudit_({recordId:body.id,username:session.username,role:session.role,type:'حذف دائمی از بایگانی',description:'رکورد به‌صورت دائمی از بایگانی حذف شد.'}); break;
            case 'resetAllRecords': requireAdmin_(session); data = resetAllRecords_(); break;
            case 'listUsers': requireAdmin_(session); data = listUsers_(); break;
            case 'createUser': requireAdmin_(session); data = createUser_(body); break;
            case 'updateUser': requireAdmin_(session); data = updateUser_(body, session); break;
            case 'setUserActive': requireAdmin_(session); data = setUserActive_(body); break;
            case 'resetPassword': requireAdmin_(session); data = resetPassword_(body); break;
            case 'setUserPermissions': requireAdmin_(session); data = setUserPermissions_(body); break;
            default: throw new Error('درخواست ناشناخته است.');
          }
        }
        return json_({ok:true,data:data});
      } catch (err) {
        return json_({ok:false,error:String(err && err.message ? err.message : err)});
      }
    }
    function json_(o) {
      return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
    }
    function spreadsheetId_(){
      const props=PropertiesService.getScriptProperties();
      let id=String(props.getProperty(SPREADSHEET_ID_PROPERTY)||'').trim();
      if(!id){const active=SpreadsheetApp.getActiveSpreadsheet();if(active){id=active.getId();props.setProperty(SPREADSHEET_ID_PROPERTY,id);}}
      if(!id)throw new Error('شناسه Google Sheets در Script Properties تنظیم نشده است.');
      return id;
    }
    function ss_(){ return SpreadsheetApp.openById(spreadsheetId_()); }
    function users_(){ const sh=ss_().getSheetByName(USERS_SHEET); if(!sh) throw new Error('ابتدا setupOnce را اجرا کنيد.'); return sh; }
    function userRows_(){
      const sh=users_();
      if(sh.getLastColumn()<7) sh.getRange(1,7).setValue('permissions');
      if(sh.getLastColumn()<8) sh.getRange(1,8).setValue('authVersion');
      const v=sh.getDataRange().getValues();
      return v.slice(1).filter(r=>r[0]).map((r,i)=>{
        let permissions=[];
        try { if(r[6]!=='' && r[6]!==null && r[6]!==undefined) { const parsed=JSON.parse(String(r[6])); permissions=Array.isArray(parsed)?parsed.filter(p=>['entry','records','reports','master'].indexOf(p)>=0):[]; } } catch(e) { permissions=[]; }
        if(String(r[3])==='admin') permissions=['entry','records','reports','master'];
        return {row:i+2,username:String(r[0]),salt:String(r[1]),hash:String(r[2]),role:String(r[3]),active:r[4]===true || String(r[4])==='TRUE',permissions:permissions,authVersion:Math.max(1,Number(r[7])||1)};
      });
    }
    function bumpUserAuthVersion_(row){
      const sh=users_();
      if(sh.getLastColumn()<8)sh.getRange(1,8).setValue('authVersion');
      const current=Math.max(1,Number(sh.getRange(row,8).getValue())||1);
      sh.getRange(row,8).setValue(current+1);
      return current+1;
    }
    function passwordHash_(password,salt){
      let bytes=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt+'|'+password, Utilities.Charset.UTF_8);
      let out=Utilities.base64EncodeWebSafe(bytes);
      for(let i=1;i<HASH_ROUNDS;i++){
        bytes=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, out+'|'+salt+'|'+password, Utilities.Charset.UTF_8);
        out=Utilities.base64EncodeWebSafe(bytes);
      }
      return out;
    }
    function login_(b){
      const username=String(b.username||'').trim().replace(/[\s\u00A0]+/g,' '), password=String(b.password||'');
      const cache=CacheService.getScriptCache();
      const lockKey='login_fail_'+Utilities.base64EncodeWebSafe(username.toLowerCase()).slice(0,80);
      const attempts=Number(cache.get(lockKey)||0);
      if(attempts>=5) throw new Error('به‌دليل پنج تلاش ناموفق، ورود اين حساب تا 15 دقيقه محدود شده است.');
      const u=userRows_().find(x=>x.username.toLowerCase()===username.toLowerCase());
      if(!u || !u.active || passwordHash_(password,u.salt)!==u.hash){
        const next=attempts+1; cache.put(lockKey,String(next),900);
        throw new Error('نام کاربري يا رمز عبور صحيح نيست.'+(next>=5?' ورود تا 15 دقيقه محدود شد.':''));
      }
      cache.remove(lockKey);
      const token=Utilities.getUuid().replace(/-/g,'')+Utilities.getUuid().replace(/-/g,'');
      cache.put('sess_'+token,JSON.stringify({username:u.username,role:u.role,authVersion:u.authVersion}),TOKEN_TTL_SECONDS);
      return {username:u.username,role:u.role,permissions:u.permissions,token:token};
    }
    function requireSession_(token){
      if(!token) throw new Error('نشست معتبر نيست؛ دوباره وارد شويد.');
      const raw=CacheService.getScriptCache().get('sess_'+token);
      if(!raw) throw new Error('نشست منقضي شده است؛ دوباره وارد شويد.');
      const s=JSON.parse(raw);
      const u=userRows_().find(x=>x.username===s.username && x.active);
      if(!u) throw new Error('حساب کاربري غيرفعال است.');
      if(Number(s.authVersion||1)!==Number(u.authVersion||1)){CacheService.getScriptCache().remove('sess_'+token);throw new Error('اطلاعات حساب تغییر کرده است؛ لطفاً دوباره وارد شوید.');}
      return {username:u.username,role:u.role,permissions:u.permissions};
    }
    function requireAdmin_(s){ if(s.role!=='admin') throw new Error('دسترسي مدير لازم است.'); }
    function requirePage_(s,page){ if(s.role!=='admin' && (s.permissions||[]).indexOf(page)<0) throw new Error('شما به اين بخش دسترسي نداريد.'); }
    function requireAnyPage_(s,pages){ if(s.role!=='admin' && !pages.some(p=>(s.permissions||[]).indexOf(p)>=0)) throw new Error('شما به اين بخش دسترسي نداريد.'); }
    function safeSheetName_(username){
      let n=String(username).replace(/[^A-Za-z0-9_\u0600-\u06FF-]/g,'_').slice(0,90);
      // Keep the reserved account index sheet name distinct.
      if(n.toLowerCase()==='users') n='U_'+n;
      return n || ('U_'+Utilities.getUuid().slice(0,8));
    }
    // Convert a Persian-calendar date (Jalali) to a real Gregorian ISO date.
    // A Jalali year such as 1405 must never be passed through as Gregorian 1405,
    // otherwise the browser displays the Persian year around 784.
    function jalaliToGregorianISO_(jy,jm,jd){
      jy=Number(jy); jm=Number(jm); jd=Number(jd);
      if(!Number.isInteger(jy)||!Number.isInteger(jm)||!Number.isInteger(jd)||jy<1200||jy>1600||jm<1||jm>12||jd<1||jd>31) return '';
      const start=new Date(Date.UTC(jy+621,2,19,12));
      let first=null;
      for(let i=0;i<9;i++){
        const candidate=new Date(start.getTime()+i*86400000);
        const p=new Intl.DateTimeFormat('en-US-u-ca-persian',{year:'numeric',month:'numeric',day:'numeric',timeZone:'UTC'}).formatToParts(candidate);
        const o={}; p.forEach(x=>{if(x.type==='year'||x.type==='month'||x.type==='day')o[x.type]=Number(x.value);});
        if(o.year===jy&&o.month===1&&o.day===1){first=candidate;break;}
      }
      if(!first) return '';
      const offset=jm<=6?(jm-1)*31+jd-1:186+(jm-7)*30+jd-1;
      const result=new Date(first.getTime()+offset*86400000);
      const check=new Intl.DateTimeFormat('en-US-u-ca-persian',{year:'numeric',month:'numeric',day:'numeric',timeZone:'UTC'}).formatToParts(result);
      const q={}; check.forEach(x=>{if(x.type==='year'||x.type==='month'||x.type==='day')q[x.type]=Number(x.value);});
      if(q.year!==jy||q.month!==jm||q.day!==jd) return '';
      return Utilities.formatDate(result,'UTC','yyyy-MM-dd');
    }
    function normalizeDateISO_(input){
      if(input===null||input===undefined||input==='')return '';
      if(input instanceof Date){
        if(isNaN(input.getTime()))return '';
        // Google Sheets may coerce a Jalali-looking value such as 1405/09/03
        // into a real Date in Gregorian year 1405. Treat that narrow year range
        // as a coerced Jalali date, not as Gregorian 1405 (which maps to 0784).
        const sheetDate=Utilities.formatDate(input,Session.getScriptTimeZone(),'yyyy-MM-dd');
        const parts=sheetDate.match(/^(\d{4})-(\d{2})-(\d{2})$/);
        if(parts && Number(parts[1])>=1200 && Number(parts[1])<=1600){
          const converted=jalaliToGregorianISO_(Number(parts[1]),Number(parts[2]),Number(parts[3]));
          if(converted)return converted;
        }
        return sheetDate;
      }
      const raw=String(input).trim()
        .replace(/[۰-۹]/g,d=>'۰۱۲۳۴۵۶۷۸۹'.indexOf(d))
        .replace(/[٠-٩]/g,d=>'٠١٢٣٤٥٦٧٨٩'.indexOf(d));
      const dateParts=raw.match(/^(\d{3,4})\s*[\/\-]\s*(\d{1,2})\s*[\/\-]\s*(\d{1,2})$/);
      if(dateParts){
        const year=Number(dateParts[1]), month=Number(dateParts[2]), day=Number(dateParts[3]);
        // Jalali years in operational records are 1200..1600. Convert them
        // to Gregorian ISO; do not misread them as Gregorian years.
        if(year>=1200&&year<=1600){
          const converted=jalaliToGregorianISO_(year,month,day);
          if(converted)return converted;
          throw new Error('تاریخ شمسی نامعتبر است: '+raw);
        }
        if(year>=1700&&year<=9999) return String(year).padStart(4,'0')+'-'+String(month).padStart(2,'0')+'-'+String(day).padStart(2,'0');
        // Keep unusual legacy values unchanged for audit; never silently turn
        // a three-digit year into a different date.
        return raw;
      }
      const iso=raw.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
      if(iso){
        const year=Number(iso[1]), month=Number(iso[2]), day=Number(iso[3]);
        if(year>=1200&&year<=1600){
          const converted=jalaliToGregorianISO_(year,month,day);
          if(converted)return converted;
          throw new Error('تاریخ شمسی نامعتبر است: '+raw);
        }
        if(year>=1700&&month>=1&&month<=12&&day>=1&&day<=31) return String(year).padStart(4,'0')+'-'+String(month).padStart(2,'0')+'-'+String(day).padStart(2,'0');
      }
      const parsed=new Date(raw);
      if(!isNaN(parsed.getTime()))return Utilities.formatDate(parsed,Session.getScriptTimeZone(),'yyyy-MM-dd');
      return raw;
    }

    // One-time, narrow migration for legacy rows whose dateISO column contains
    // Jalali years (for example 1405-05-20) instead of Gregorian ISO dates.
    // Only dateISO cells are changed; the Jalali display column, weights, IDs,
    // notes, archive contents, and the preserved admin backup are left intact.
    function repairJalaliDateISOFields(){
      const lock=LockService.getScriptLock(); lock.waitLock(20000);
      try{
        const ss=ss_(); let repaired=0, skipped=0;
        ss.getSheets().forEach(sh=>{
          const name=sh.getName();
          if(name==='Users'||name==='MasterData'||name==='Permanent_Delete_Audit'||/^admin_BACKUP_/i.test(name)) return;
          if(sh.getLastRow()<2||sh.getLastColumn()<1) return;
          const headers=recordHeaders_(sh);
          const isoIndex=headerIndex_(headers,['dateISO']);
          const jalaliIndex=headerIndex_(headers,['تاريخ شمسي','تاریخ شمسی','تاریخ ثبت']);
          if(isoIndex<0) return;
          const count=sh.getLastRow()-1;
          const isoRange=sh.getRange(2,isoIndex+1,count,1);
          const isoValues=isoRange.getValues();
          const jalaliValues=jalaliIndex>=0?sh.getRange(2,jalaliIndex+1,count,1).getValues():[];
          let changed=false;
          for(let i=0;i<count;i++){
            let raw=isoValues[i][0];
            if((raw===null||raw==='')&&jalaliIndex>=0) raw=jalaliValues[i][0];
            if(raw instanceof Date||raw===null||raw==='') continue;
            const text=String(raw).trim().replace(/[۰-۹]/g,d=>'۰۱۲۳۴۵۶۷۸۹'.indexOf(d)).replace(/[٠-٩]/g,d=>'٠١٢٣٤٥٦٧٨٩'.indexOf(d));
            const m=text.match(/^(\d{3,4})\s*[\/\-]\s*(\d{1,2})\s*[\/\-]\s*(\d{1,2})$/);
            if(!m||Number(m[1])<1200||Number(m[1])>1600) continue;
            const converted=jalaliToGregorianISO_(m[1],m[2],m[3]);
            if(!converted){skipped++;continue;}
            if(String(isoValues[i][0]||'')!==converted){isoValues[i][0]=converted;changed=true;repaired++;}
          }
          if(changed) isoRange.setNumberFormat('@').setValues(isoValues);
        });
        return {repaired:repaired,skipped:skipped,message:'اصلاح تاریخ‌های dateISO انجام شد؛ نسخه پشتیبان admin دست‌نخورده باقی ماند.'};
      } finally {lock.releaseLock();}
    }

    function jalaliDate_(input){
      if(input===null || input===undefined || input==='') return '';
      const jalaliText=String(input).trim().match(/^(\d{3,4})\s*[\/\-]\s*(\d{1,2})\s*[\/\-]\s*(\d{1,2})$/);
      if(jalaliText && Number(jalaliText[1])<1700) return jalaliText[1]+'/'+String(Number(jalaliText[2])).padStart(2,'0')+'/'+String(Number(jalaliText[3])).padStart(2,'0');
      let d=null;
      if(input instanceof Date){
        if(isNaN(input.getTime())) return '';
        const sheetDate=Utilities.formatDate(input,Session.getScriptTimeZone(),'yyyy-MM-dd');
        const accidentalJalali=sheetDate.match(/^(\d{4})-(\d{2})-(\d{2})$/);
        if(accidentalJalali && Number(accidentalJalali[1])>=1200 && Number(accidentalJalali[1])<=1600){
          return accidentalJalali[1]+'/'+accidentalJalali[2]+'/'+accidentalJalali[3];
        }
        d=new Date(input.getTime());
      } else {
        const raw=String(input).trim();
        const jalaliParts=raw.match(/^(\d{3,4})\s*[\/\-]\s*(\d{1,2})\s*[\/\-]\s*(\d{1,2})$/);
        if(jalaliParts && Number(jalaliParts[1])<1700) return jalaliParts[1]+'/'+String(Number(jalaliParts[2])).padStart(2,'0')+'/'+String(Number(jalaliParts[3])).padStart(2,'0');
        // Prefer a strict ISO date parse to avoid timezone day shifts.
        const m=raw.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
        if(m) d=new Date(Date.UTC(Number(m[1]),Number(m[2])-1,Number(m[3]),12));
        else { const parsed=new Date(raw); if(!isNaN(parsed.getTime())) d=new Date(Date.UTC(parsed.getFullYear(),parsed.getMonth(),parsed.getDate(),12)); }
      }
      if(!d || isNaN(d.getTime())) return String(input);
      const parts=new Intl.DateTimeFormat('en-US-u-ca-persian',{year:'numeric',month:'2-digit',day:'2-digit',timeZone:'UTC'}).formatToParts(d);
      const o={}; parts.forEach(x=>{if(x.type==='year'||x.type==='month'||x.type==='day')o[x.type]=x.value;});
      return o.year+'/'+o.month+'/'+o.day;
    }
    const RECORD_BASE_HEADERS=['رديف','تاريخ شمسي','کد اپراتور','نام اپراتور','ايستگاه','کد دستگاه','قطعه / شبکه','نام محصول','تعداد ضايعات'];
    const RECORD_TAIL_HEADERS=['جمع کل ضايعات (گرم)','توضيحات','recordId','dateISO','updatedAt','deleted','deletedAt','deletedBy','ثبت‌کننده','شیفت کاری'];
    const ADMIN_RECORD_BASE_HEADERS=['رديف','تاريخ شمسي','شیفت کاری'].concat(RECORD_BASE_HEADERS.slice(2));
    const WASTE_EDIT_REQUEST_SHEET='درخواست‌های ویرایش';
    const WASTE_EDIT_AUDIT_SHEET='تاریخچه ویرایش';
    const WASTE_EDIT_REQUEST_HEADERS=['شناسه درخواست','شناسه رکورد','نام کاربری درخواست‌کننده','نام ثبت‌کننده','زمان درخواست','دلیل درخواست','وضعیت','بررسی‌کننده','زمان بررسی','یادداشت مدیر','مهلت مجوز ویرایش','زمان مصرف مجوز'];
    const WASTE_EDIT_AUDIT_HEADERS=['زمان رویداد','شناسه رکورد','شناسه درخواست','نام کاربری','نقش','نوع رویداد','شرح','اطلاعات قبل','اطلاعات بعد'];
    // ترتيب ثابت علت‌ها در تمام شيت‌هاي کاربر و آرشيو
    const STANDARD_CAUSES=['SETUP','تنظيمات','خرابي دستگاه','مواد اوليه','اپراتور','پرتي برش','دم قيچي','ساير'];
    function normalizeCauseName_(name){
      let n=String(name||'').trim().replace(/^وزن\s*:\s*/,'').replace(/\s+/g,' ')
        .replace(/[يى]/g,'ی').replace(/ك/g,'ک');
      // Normalize spelling variants to the canonical cause labels used by the app.
      if(n.toUpperCase()==='ETUP') return 'SETUP';
      const key=normalizeHeaderKey_(n);
      for(const canonical of STANDARD_CAUSES){
        if(normalizeHeaderKey_(canonical)===key) return canonical;
      }
      return n;
    }
    // Read the complete, user-configured cause list from MasterData.
    // The eight legacy causes remain in their original K:R positions; all
    // additional causes are kept together immediately before the total column.
    function configuredCauseNames_(){
      const sh=ss_().getSheetByName(MASTER_DATA_SHEET);
      if(!sh || sh.getLastRow()<2) return STANDARD_CAUSES.slice();
      const master=readMasterTable_(sh);
      const names=STANDARD_CAUSES.concat(master.causes||[]).map(normalizeCauseName_).filter(Boolean);
      return names.filter((name,i)=>names.findIndex(x=>normalizeHeaderKey_(x)===normalizeHeaderKey_(name))===i);
    }
    function appendDynamicCauseHeaders_(sh,causes){
      let headers=recordHeaders_(sh);
      const seen=new Set();
      headers.forEach(h=>{
        const raw=String(h||'').trim();
        if(/^وزن\s*:\s*/.test(raw)){
          const key=normalizeHeaderKey_(normalizeCauseName_(raw.replace(/^وزن\s*:\s*/,'')));
          if(seen.has(key)) throw new Error('عنوان ستون علت وزن تکراری است: '+raw+'؛ برای جلوگیری از جابه‌جایی یا دوباره‌شماری، عملیات متوقف شد.');
          seen.add(key);
        }
      });

      // Keep custom cause columns in the weight block, immediately before the
      // total column. moveColumns preserves each existing column's cells and formatting.
      const ordered=[];
      (causes||[]).forEach(c=>{
        const name=normalizeCauseName_(c);
        if(!name) return;
        const key=normalizeHeaderKey_(name);
        if(!ordered.some(x=>x.key===key)) ordered.push({name:name,key:key});
      });

      ordered.forEach(item=>{
        headers=recordHeaders_(sh);
        const causeIndex=headers.findIndex(h=>normalizeHeaderKey_(h)===normalizeHeaderKey_('وزن: '+item.name));
        const totalIndex=headerIndex_(headers,['جمع کل ضايعات (گرم)','جمع کل ضایعات (گرم)']);
        if(totalIndex<0) throw new Error('ستون «جمع کل ضایعات (گرم)» در شیت '+sh.getName()+' پیدا نشد؛ برای جلوگیری از تغییر اشتباه ساختار، عملیات متوقف شد.');

        if(causeIndex<0){
          // Insert the new cause directly before total, after all existing causes.
          sh.insertColumnBefore(totalIndex+1);
          sh.getRange(1,totalIndex+1).setValue('وزن: '+item.name);
          sh.getRange(1,totalIndex+1,Math.max(sh.getMaxRows(),2),1).setNumberFormat('0.##');
        } else if(causeIndex>totalIndex){
          // Relocate a previously misplaced dynamic cause without rewriting its data.
          sh.moveColumns(sh.getRange(1,causeIndex+1,sh.getMaxRows(),1),totalIndex+1);
        }
      });
      return recordHeaders_(sh);
    }
    function reorderCauseColumns_(sh,metaHeaders){
      throw new Error('بازچيني خودکار ستون‌ها غيرفعال است؛ براي حفظ اطلاعات، هيچ ستوني جابه‌جا يا بازنويسي نمي‌شود.');
    }
    function renumberSheetRows_(sh){
      if(!sh || sh.getLastRow()<2) return;
      const headers=recordHeaders_(sh), index=headerIndex_(headers,['ردیف','رديف']);
      if(index<0) return;
      const col=index+1, count=sh.getLastRow()-1;
      sh.getRange(2,col,count,1).setValues(Array.from({length:count},(_,i)=>[i+1]));
      sh.getRange(1,col,Math.max(sh.getLastRow(),2),1).setNumberFormat('0');
    }
    function recordHeaders_(sh){ return sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0].map(String); }
    // Header lookup tolerant to Persian/Arabic ی/ک variants and whitespace.
    function normalizeHeaderKey_(value){
      return String(value==null?'':value).replace(/[يى]/g,'ی').replace(/ك/g,'ک').replace(/[\u200c\s]+/g,' ').trim();
    }
    function headerIndex_(headers, names){
      const wanted=(Array.isArray(names)?names:[names]).map(normalizeHeaderKey_);
      for(let i=0;i<headers.length;i++) if(wanted.indexOf(normalizeHeaderKey_(headers[i]))>=0) return i;
      return -1;
    }
    // Merge duplicate shift columns without losing values, then retain one canonical column.
    // If two duplicate cells contain different non-empty values, stop for manual review.
    function dedupeAdminShiftColumns_(sh){
      const headers=recordHeaders_(sh), key=normalizeHeaderKey_('شیفت کاری');
      const cols=[];
      headers.forEach((h,i)=>{if(normalizeHeaderKey_(h)===key||normalizeHeaderKey_(h)===normalizeHeaderKey_('شیفت'))cols.push(i+1);});
      if(cols.length<=1)return cols[0]||-1;
      const keep=cols[0], lastRow=sh.getLastRow();
      const merged=lastRow>1?sh.getRange(2,keep,lastRow-1,1).getValues().map(r=>r[0]):[];
      for(let c=1;c<cols.length;c++){
        const duplicate=lastRow>1?sh.getRange(2,cols[c],lastRow-1,1).getValues().map(r=>r[0]):[];
        for(let i=0;i<merged.length;i++){
          const a=String(merged[i]===null?'':merged[i]).trim(), b=String(duplicate[i]===null?'':duplicate[i]).trim();
          if(a&&b&&a!==b)throw new Error('دو ستون شیفت کاری در ردیف '+(i+2)+' مقادیر متفاوت دارند؛ برای جلوگیری از حذف اطلاعات، اصلاح متوقف شد.');
          if(!a&&b)merged[i]=duplicate[i];
        }
      }
      if(merged.length)sh.getRange(2,keep,merged.length,1).setValues(merged.map(v=>[v]));
      cols.slice(1).sort((a,b)=>b-a).forEach(col=>sh.deleteColumn(col));
      SpreadsheetApp.flush();
      return keep;
    }
    // Run manually from Apps Script. Duplicate shift columns are merged into the first
    // one; conflicting non-empty values cause a safe stop. Existing report rows are preserved.
    function repairAdminShiftColumnOnce(){
      const ss=ss_(), sh=ss.getSheetByName('admin');
      if(!sh)throw new Error('شیت admin در فایل متصل به برنامه پیدا نشد.');
      let col=dedupeAdminShiftColumns_(sh);
      if(col<0){
        col=sh.getLastColumn()+1;
        if(sh.getMaxColumns()<col)sh.insertColumnAfter(sh.getMaxColumns());
        sh.getRange(1,col).setValue('شیفت کاری').setFontWeight('bold').setWrap(true);
      }
      col=moveAdminShiftColumnAfterDate_(sh);
      sh.setRightToLeft(true); SpreadsheetApp.flush();
      return 'اصلاح ستون شیفت کاری انجام شد. فقط یک ستون باقی ماند و اکنون بلافاصله بعد از تاریخ (ستون '+col+') قرار دارد. داده‌های شیفت حفظ شدند. فایل: '+ss.getUrl();
    }

    function recordSheet_(username,create){
      // All users share one authoritative record table. User identity is stored
      // in the owner/creator columns, never in a separate worksheet.
      const ss=ss_(), name='admin';
      let sh=ss.getSheetByName(name);
      if(!sh && create){
        sh=ss.insertSheet(name);
        sh.getRange(1,1,1,ADMIN_CANONICAL_HEADERS.length).setValues([ADMIN_CANONICAL_HEADERS]);
        sh.setFrozenRows(1); sh.setRightToLeft(true);
      }
      if(!sh) return null;
      if(sh.getLastRow()===0){
        sh.getRange(1,1,1,ADMIN_CANONICAL_HEADERS.length).setValues([ADMIN_CANONICAL_HEADERS]);
        sh.setFrozenRows(1); sh.setRightToLeft(true);
      }
      dedupeAdminShiftColumns_(sh);
      moveAdminShiftColumnAfterDate_(sh);
      let headers=recordHeaders_(sh);
      if(headers.indexOf('recordJSON')>=0 || headers.indexOf('json')>=0)
        throw new Error('ساختار قدیمی JSON در شیت admin شناسایی شد؛ همگام‌سازی متوقف شد.');
      const isLegacyFlat=headers.indexOf('کد')>=0 || headers.indexOf('قطعه /شبکه')>=0 || headers.indexOf('جمع کل')>=0;
      if(isLegacyFlat && headers.indexOf('recordId')>=0)
        throw new Error('ساختار قدیمی ستون‌ها در شیت admin شناسایی شد؛ اصلاح خودکار انجام نشد.');
      ['deleted','deletedAt','deletedBy'].forEach(h=>{
        if(headerIndex_(headers,[h])<0){const col=Math.max(sh.getLastColumn(),1)+1;sh.getRange(1,col).setValue(h);headers=recordHeaders_(sh);}
      });
      ensureAdminFixedHeaders_(sh);
      ensureAdminOwnerColumnsPresent_(sh);
      sh.setRightToLeft(true);
      return sh;
    }
    function moveAdminShiftColumnAfterDate_(sh){
      const headers=recordHeaders_(sh), shiftIndex=headerIndex_(headers,['شیفت کاری','شیفت']);
      if(shiftIndex<0){
        sh.insertColumnBefore(3);
        sh.getRange(1,3).setValue('شیفت کاری').setFontWeight('bold').setWrap(true);
      }else if(shiftIndex!==2){
        sh.moveColumns(sh.getRange(1,shiftIndex+1,sh.getMaxRows(),1),3);
      }
      SpreadsheetApp.flush();
      return 3;
    }
    function ensureCauseColumns_(sh,causes){
      let headers=recordHeaders_(sh);
      const isAdmin=String(sh.getName()).toLowerCase()==='admin';
      // Admin has a fixed, authoritative weight schema in K:R. Do not scan
      // unrelated trailing columns for legacy/stray weight labels: those
      // columns are not part of the aggregate record layout and must not block
      // a valid write. recordSheet_ has already validated these eight cells.
      if(isAdmin){
        const expected=STANDARD_CAUSES.map(c=>'وزن: '+c);
        for(let i=0;i<expected.length;i++){
          const actual=String(headers[10+i]||'').trim();
          if(normalizeHeaderKey_(actual)!==normalizeHeaderKey_(expected[i])){
            throw new Error('عنوان ستون وزن '+(11+i)+' در شيت admin معتبر نيست؛ براي حفظ اطلاعات، همگام‌سازي متوقف شد.');
          }
        }
        // Keep the legacy eight columns in K:R and place every custom cause
        // immediately before the total column, preserving existing column data.
        return appendDynamicCauseHeaders_(sh,configuredCauseNames_().concat(causes||[]));
      }
      const seen=new Set();
      headers.forEach(h=>{
        const raw=String(h||'').trim();
        if(/^وزن\s*:\s*/.test(raw)){
          const key=normalizeHeaderKey_(normalizeCauseName_(raw.replace(/^وزن\s*:\s*/,'')));
          if(seen.has(key)) throw new Error('عنوان علت وزن تکراری است: '+raw+'؛ براي جلوگيري از دوباره‌شماري وزن‌ها، همگام‌سازي متوقف شد.');
          seen.add(key);
        }
      });
      (causes||[]).forEach(c=>{
        const h='وزن: '+normalizeCauseName_(c);
        if(headerIndex_(headers,[h])<0){
          if(isAdmin) throw new Error('علت «'+normalizeCauseName_(c)+'» در هشت ستون ثابت شيت admin وجود ندارد؛ افزودن ستون خودکار مجاز نيست. ابتدا ساختار علت‌ها بايد جداگانه و با حفظ داده‌ها اصلاح شود.');
          const tailStart=headerIndex_(headers,['جمع کل ضايعات (گرم)','جمع کل ضایعات (گرم)']);
          const at=tailStart>=0?tailStart+1:sh.getLastColumn()+1;
          sh.insertColumnBefore(at);
          sh.getRange(1,at).setNumberFormat('0.##');
          sh.getRange(1,at).setValue(h);
          sh.getRange(1,at,Math.max(sh.getLastRow()+1,2),1).setNumberFormat('0.##');
          headers=recordHeaders_(sh);
        }
      });
      return headers;
    }
    function writeLiteralRecordDates_(sh,rowNumber,headers,rec){
      const jalaliCol=headerIndex_(headers,['تاريخ شمسي','تاریخ شمسی']);
      const isoCol=headerIndex_(headers,['dateISO']);
      const jalali=String(jalaliDate_(rec.date)||'');
      const iso=String(normalizeDateISO_(rec.date)||'');
      [[jalaliCol,jalali,'تاریخ شمسی'],[isoCol,iso,'dateISO']].forEach(item=>{
        const col=item[0], value=item[1], label=item[2];
        if(col<0)return;
        const cell=sh.getRange(rowNumber,col+1);
        cell.setNumberFormat('@');
        // Explicit text-entry escape prevents Sheets locale parsing.
        cell.setValue(value ? "'"+value : '');
        const displayed=cell.getDisplayValue();
        if(value && displayed!==value)
          throw new Error('ثبت متنی '+label+' در شیت '+sh.getName()+' تأیید نشد: '+displayed);
      });
    }
    function writeRecordRow_(sh,rec){
      const causes=Array.isArray(rec.causes)?rec.causes:[];
      let headers=ensureCauseColumns_(sh,causes);
      const idCol=headerIndex_(headers,['recordId']), ownerCol=headerIndex_(headers,['نام کاربري مالک','نام کاربری مالک']);
      const existingRows=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,headers.length).getValues():[];
      const idx=existingRows.findIndex(r=>String(r[idCol]||'')===String(rec.id) && (ownerCol<0 || String(r[ownerCol]||'admin')===String(rec.owner||'admin')));
      const oldRow=idx>=0?existingRows[idx]:null;
      const creatorIndex=headerIndex_(headers,['نام کاربري ثبت‌کننده','نام کاربری ثبت‌کننده','ثبت‌کننده','ثبت کننده']);
      const preservedCreator=oldRow&&creatorIndex>=0?String(oldRow[creatorIndex]||''):'';
      const creator=String(rec.createdBy||preservedCreator||'');
      const values={
        'رديف':idx>=0?idx+1:Math.max(sh.getLastRow(),1),'تاريخ شمسي':jalaliDate_(rec.date),'شیفت کاری':String(rec.shift||''),'کد اپراتور':String(rec.personCode||''),'نام اپراتور':String(rec.personName||''),
        'ايستگاه':String(rec.station||''),'کد دستگاه':String(rec.machine||''),'قطعه / شبکه':String(rec.part||''),'نام محصول':String(rec.product||''),
        'تعداد ضايعات':Number(rec.quantity||0),'جمع کل ضايعات (گرم)':0,'توضيحات':String(rec.notes||''),'recordId':String(rec.id||''),
        'dateISO':normalizeDateISO_(rec.date),'updatedAt':new Date().toISOString(),'createdAt':(old&&headerIndex_(headers,['createdAt'])>=0&&old[headerIndex_(headers,['createdAt'])])?old[headerIndex_(headers,['createdAt'])]:(rec._serverCreatedAt||new Date()),'deleted':!!rec._deleted,'deletedAt':'','deletedBy':'',
        'ثبت‌کننده':creator,'نام کاربري ثبت‌کننده':creator,'نام کاربري مالک':String(rec.owner||'')
      };
      const valueMap={}; Object.keys(values).forEach(k=>valueMap[normalizeHeaderKey_(k)]=values[k]);
      const incoming={};
      causes.forEach((c,i)=>{
        const key=normalizeHeaderKey_('وزن: '+normalizeCauseName_(c)), value=Number((rec.weights||[])[i]||0);
        const oldIndex=headers.findIndex(h=>normalizeHeaderKey_(h)===key);
        const previous=oldRow&&oldIndex>=0?Number(oldRow[oldIndex]||0):0;
        incoming[key]=(oldRow && rec.causeWeightsExplicit!==true && value===0 && previous>0)?previous:value;
      });
      headers.forEach((h,i)=>{
        const col=i+1;
        if(['تاريخ شمسي','dateISO','updatedAt','recordId'].includes(h)) sh.getRange(1,col,Math.max(sh.getLastRow()+1,2),1).setNumberFormat('@');
        else if(normalizeHeaderKey_(h).startsWith(normalizeHeaderKey_('وزن: ')) || normalizeHeaderKey_(h)===normalizeHeaderKey_('جمع کل ضايعات (گرم)') || normalizeHeaderKey_(h)===normalizeHeaderKey_('تعداد ضايعات')) sh.getRange(1,col,Math.max(sh.getLastRow()+1,2),1).setNumberFormat('0.##');
      });
      const row=headers.map((h,i)=>{
        const key=normalizeHeaderKey_(h);
        if(Object.prototype.hasOwnProperty.call(valueMap,key) && headerIndex_(headers,[h])===i) return valueMap[key];
        if(key.startsWith(normalizeHeaderKey_('وزن: '))){
          const causeKey=normalizeHeaderKey_('وزن: '+normalizeCauseName_(String(h).replace(/^وزن\s*:\s*/,'')));
          if(Object.prototype.hasOwnProperty.call(incoming,causeKey)) return incoming[causeKey];
        }
        return oldRow?oldRow[i]:'';
      });
      const total= headers.reduce((sum,h,i)=>normalizeHeaderKey_(h).startsWith(normalizeHeaderKey_('وزن: '))?sum+Number(row[i]||0):sum,0);
      const totalCol=headerIndex_(headers,['جمع کل ضايعات (گرم)','جمع کل ضایعات (گرم)']);
      if(totalCol>=0) row[totalCol]=total;
      const targetRow=idx>=0?idx+2:sh.getLastRow()+1;
      if(idx>=0) sh.getRange(targetRow,1,1,headers.length).setValues([row]); else sh.getRange(targetRow,1,1,headers.length).setValues([row]);
      writeLiteralRecordDates_(sh,targetRow,headers,rec);
    }
    function ensureAdminFixedHeaders_(sh){
      // Validate the admin sheet by semantic header names, never by fixed column
      // numbers. The live sheet may place recordId immediately after توضیحات.
      // No existing header or data cell is renamed, moved, cleared, or rewritten.
      const headers=recordHeaders_(sh);
      const required=[
        {names:['recordId'], label:'recordId'},
        {names:['توضيحات','توضیحات'], label:'توضیحات'},
        {names:['dateISO'], label:'dateISO'},
        {names:['updatedAt'], label:'updatedAt'}
      ];
      const missing=required.filter(x=>headerIndex_(headers,x.names)<0);
      if(missing.length){
        throw new Error('سرستون ضروری در شیت admin پیدا نشد: '+missing.map(x=>x.label).join('، ')+'. هیچ ستونی تغییر نکرد.');
      }
      // Weight columns are still validated independently by their own names.
      return ensureAdminCauseHeaders_(sh);
    }
    function ensureAdminCauseHeaders_(sh){
      // Columns K:R are the eight fixed cause-weight columns.
      const causes=STANDARD_CAUSES;
      if(sh.getMaxColumns()<18) sh.insertColumnsAfter(sh.getMaxColumns(),18-sh.getMaxColumns());
      for(let i=0;i<causes.length;i++){
        const col=11+i, cell=sh.getRange(1,col), current=String(cell.getValue()||'').trim();
        const expected='وزن: '+causes[i];
        if(!current){cell.setValue(expected);continue;}
        if(normalizeHeaderKey_(current)!==normalizeHeaderKey_(expected)){
          throw new Error('عنوان ستون وزن '+col+' در شيت admin با ترتيب استاندارد علت‌ها سازگار نيست ('+current+'). براي حفظ وزن‌ها، هيچ تغييري اعمال نشد.');
        }
      }
      // Custom causes are kept in the weight block immediately before total.
      return appendDynamicCauseHeaders_(sh,configuredCauseNames_());
    }
    function ensureAdminOwnerColumnsPresent_(sh){
      // Never append identity headers to the end of a sheet: this was the source
      // of repeated owner/creator columns when legacy sheets used "ثبت‌کننده".
      // Existing legacy identity columns are recognized but are not moved here;
      // the one-time preview/apply repair below consolidates them safely.
      const headers=recordHeaders_(sh);
      const ownerCol=headerIndex_(headers,['نام کاربري مالک','نام کاربری مالک']);
      const creatorCol=headerIndex_(headers,['نام کاربري ثبت‌کننده','نام کاربری ثبت‌کننده','ثبت‌کننده','ثبت کننده']);
      const idCol=headerIndex_(headers,['recordId']);
      if(ownerCol<0 || creatorCol<0){
        throw new Error('ستون مالک یا ثبت‌کننده در شیت admin پیدا نشد. برای جلوگیری از ساخت ستون تکراری، همگام‌سازی متوقف شد. ابتدا repairAdminSchemaPreview را اجرا کنید.');
      }
      if(idCol<0 || sh.getLastRow()<2) return headers;

      const rows=sh.getRange(2,1,sh.getLastRow()-1,headers.length).getValues();
      const ownerValues=rows.map(r=>String(r[ownerCol]||'').trim());
      const userNames=userRows_().filter(u=>u.role!=='admin').map(u=>u.username);
      let changed=false;

      rows.forEach((r,i)=>{
        const id=String(r[idCol]||'').trim();
        if(!id || ownerValues[i]) return;
        const matches=[];
        userNames.forEach(username=>{
          const userSheet=ss_().getSheetByName(safeSheetName_(username));
          if(!userSheet || userSheet.getLastRow()<2) return;
          const uh=recordHeaders_(userSheet), ui=headerIndex_(uh,['recordId']);
          if(ui<0) return;
          const ids=userSheet.getRange(2,ui+1,userSheet.getLastRow()-1,1).getValues();
          if(ids.some(x=>String(x[0]||'').trim()===id)) matches.push(username);
        });
        // Fill only an unambiguous owner. Never infer or overwrite creator.
        if(matches.length===1){ ownerValues[i]=matches[0]; changed=true; }
      });
      if(changed) sh.getRange(2,ownerCol+1,ownerValues.length,1).setValues(ownerValues.map(v=>[v]));
      return recordHeaders_(sh);
    }

    // Canonical admin schema: A:AA. The original admin sheet may contain an
    // older 14-column summary block beginning at column AN plus repeated owner/
    // creator columns. Preview merges complementary fields by the row ordinal,
    // validates dates/weights/IDs, and never edits the source sheet.
    const ADMIN_CANONICAL_HEADERS = ADMIN_RECORD_BASE_HEADERS.concat(
      STANDARD_CAUSES.map(c=>'وزن: '+c),
      ['جمع کل ضايعات (گرم)','توضيحات','recordId','dateISO','updatedAt','deleted','deletedAt','deletedBy','نام کاربری مالک','نام کاربری ثبت‌کننده']
    );

    function repairAdminSchemaPreview(){
      const ss=ss_(), source=ss.getSheetByName('admin');
      if(!source) throw new Error('شیت admin پیدا نشد.');
      const headers=recordHeaders_(source), lastRow=source.getLastRow();
      const expectedSide=['ردیف','تاریخ شمسی','ایستگاه','تعداد ضایعات','وزن: تنظیمات','وزن: خرابی دستگاه','وزن: مواد اولیه','وزن: پرتی برش','وزن: دم قیچی','وزن: سایر','جمع کل ضایعات (گرم)','توضیحات','نام کاربری مالک','نام کاربری ثبت‌کننده'];
      let sideStart=-1;
      for(let i=ADMIN_CANONICAL_HEADERS.length;i<=headers.length-expectedSide.length;i++){
        if(normalizeHeaderKey_(headers[i])!==normalizeHeaderKey_(expectedSide[0])) continue;
        let ok=true;
        for(let j=0;j<expectedSide.length;j++) if(normalizeHeaderKey_(headers[i+j])!==normalizeHeaderKey_(expectedSide[j])){ok=false;break;}
        if(ok){sideStart=i;break;}
      }
      const ownerIndexes=[], creatorIndexes=[];
      headers.forEach((h,i)=>{
        if(headerIndex_([h],['نام کاربری مالک','نام کاربري مالک'])===0) ownerIndexes.push(i);
        if(headerIndex_([h],['نام کاربری ثبت‌کننده','نام کاربري ثبت‌کننده','ثبت‌کننده','ثبت کننده'])===0) creatorIndexes.push(i);
      });
      const primaryHeaders=headers.slice(0,Math.min(headers.length,ADMIN_CANONICAL_HEADERS.length));
      const primaryIndex=names=>headerIndex_(primaryHeaders,names);
      // The legacy side-table date column is unreliable (some cells were
      // converted to malformed years such as 0784). Keep the canonical main
      // date; if it is blank, derive it from the record's ISO date.
      const sideMap=[
        {name:'ايستگاه',side:2},{name:'تعداد ضايعات',side:3},
        {name:'وزن: تنظيمات',side:4},{name:'وزن: خرابي دستگاه',side:5},{name:'وزن: مواد اوليه',side:6},
        {name:'وزن: پرتي برش',side:7},{name:'وزن: دم قيچي',side:8},{name:'وزن: ساير',side:9},{name:'توضيحات',side:11}
      ];
      const previewRows=[], conflicts=[] , seenIds={};
      const addConflict=(row,id,field,a,b,reason)=>conflicts.push([row,id,field,String(a==null?'':a),String(b==null?'':b),reason]);
      const nonEmpty=v=>v!==null && v!==undefined && String(v).trim()!=='';
      const sameValue=(a,b)=>{
        if(!nonEmpty(a)||!nonEmpty(b)) return true;
        const na=Number(a), nb=Number(b);
        if(String(a).trim()!=='' && String(b).trim()!=='' && !isNaN(na)&&!isNaN(nb)) return na===nb;
        return normalizeHeaderKey_(a)===normalizeHeaderKey_(b);
      };
      const sideHeaderIndex=name=>expectedSide.findIndex(h=>normalizeHeaderKey_(h)===normalizeHeaderKey_(name));
      for(let r=2;r<=lastRow;r++){
        const sourceRow=source.getRange(r,1,1,headers.length).getValues()[0];
        const idIndex=primaryIndex(['recordId']);
        const id=idIndex>=0?String(sourceRow[idIndex]||'').trim():'';
        if(!id){
          if(sourceRow.some(nonEmpty)) addConflict(r,'','recordId','','','ردیف دارای داده است اما شناسه یکتا ندارد.');
          continue;
        }
        if(seenIds[id]) addConflict(r,id,'recordId',id,id,'شناسه تکراری است.');
        seenIds[id]=true;
        const out=ADMIN_CANONICAL_HEADERS.map(()=>'' );
        ADMIN_CANONICAL_HEADERS.forEach((h,i)=>{
          const pi=primaryIndex([h]);
          if(pi>=0 && pi<sourceRow.length) out[i]=sourceRow[pi];
        });
        const side=sideStart>=0?sourceRow.slice(sideStart,sideStart+expectedSide.length):[];
        const sideActive=side.length===expectedSide.length && nonEmpty(side[0]);
        if(sideActive){
          const expectedRow=Number(out[0]||r-1), sideRow=Number(side[0]);
          if(sideRow!==expectedRow) addConflict(r,id,'ردیف',expectedRow,sideRow,'ردیف جدول قدیمی با رکورد اصلی هم‌تراز نیست؛ ادغام انجام نشد.');
          const isoIndex=ADMIN_CANONICAL_HEADERS.findIndex(h=>normalizeHeaderKey_(h)===normalizeHeaderKey_('dateISO'));
          const iso=isoIndex>=0?out[isoIndex]:'';
          if(!nonEmpty(out[1]) && nonEmpty(iso)) out[1]=jalaliDate_(iso);
          sideMap.forEach(m=>{
            const ci=ADMIN_CANONICAL_HEADERS.findIndex(h=>normalizeHeaderKey_(h)===normalizeHeaderKey_(m.name));
            if(ci<0) return;
            const a=out[ci], b=side[m.side];
            if(!nonEmpty(a) && nonEmpty(b)) out[ci]=b;
            else if(nonEmpty(a)&&nonEmpty(b)&&!sameValue(a,b)) addConflict(r,id,m.name,a,b,'مقدار جدول اصلی و جدول جانبی متفاوت است.');
          });
        }
        // Owner/creator were written into several duplicate columns by earlier
        // versions. Consolidate only when all non-empty values agree.
        const collect=(indexes,sideIndex,label)=>{
          const values=[];
          indexes.forEach(i=>{const v=sourceRow[i];if(nonEmpty(v))values.push(String(v).trim());});
          if(sideActive && nonEmpty(side[sideIndex])) values.push(String(side[sideIndex]).trim());
          const unique=Array.from(new Set(values));
          if(unique.length>1) addConflict(r,id,label,unique.join(' | '),'','مقادیر ستون‌های تکراری با هم مغایرت دارند.');
          return unique.length?unique[0]:'';
        };
        const ownerOutIndex=ADMIN_CANONICAL_HEADERS.findIndex(h=>normalizeHeaderKey_(h)===normalizeHeaderKey_('نام کاربری مالک'));
        const creatorOutIndex=ADMIN_CANONICAL_HEADERS.findIndex(h=>normalizeHeaderKey_(h)===normalizeHeaderKey_('نام کاربری ثبت‌کننده'));
        if(ownerOutIndex>=0) out[ownerOutIndex]=collect(ownerIndexes,12,'نام کاربری مالک');
        if(creatorOutIndex>=0) out[creatorOutIndex]=collect(creatorIndexes,13,'نام کاربری ثبت‌کننده');
        const weightStart=ADMIN_RECORD_BASE_HEADERS.length;
        const weights=out.slice(weightStart,weightStart+STANDARD_CAUSES.length).map(v=>Number(v||0));
        const calculated=weights.reduce((a,v)=>a+v,0);
        if(sideActive && nonEmpty(side[10]) && Number(side[10])!==calculated)
          addConflict(r,id,'جمع کل',calculated,side[10],'جمع وزن هشت علت با جمع ثبت‌شده در جدول جانبی برابر نیست.');
        const totalOutIndex=ADMIN_CANONICAL_HEADERS.findIndex(h=>normalizeHeaderKey_(h)===normalizeHeaderKey_('جمع کل ضايعات (گرم)'));
        if(totalOutIndex>=0) out[totalOutIndex]=calculated;
        out[0]=Number(out[0]||r-1);
        previewRows.push(out);
      }
      const previewName='admin_REPAIR_PREVIEW', conflictName='admin_REPAIR_CONFLICTS';
      [previewName,conflictName].forEach(n=>{const old=ss.getSheetByName(n);if(old)ss.deleteSheet(old);});
      const preview=ss.insertSheet(previewName);
      preview.getRange(1,1,1,ADMIN_CANONICAL_HEADERS.length).setValues([ADMIN_CANONICAL_HEADERS]);
      if(previewRows.length) preview.getRange(2,1,previewRows.length,ADMIN_CANONICAL_HEADERS.length).setValues(previewRows);
      preview.setFrozenRows(1);preview.setRightToLeft(true);
      const conflictSheet=ss.insertSheet(conflictName);
      conflictSheet.getRange(1,1,1,6).setValues([['ردیف منبع','recordId','فیلد','مقدار اصلی','مقدار جانبی','علت']]);
      if(conflicts.length) conflictSheet.getRange(2,1,conflicts.length,6).setValues(conflicts);
      conflictSheet.setFrozenRows(1);conflictSheet.setRightToLeft(true);
      SpreadsheetApp.flush();
      return 'پیش‌نمایش ساخته شد. رکوردهای منتقل‌شده: '+previewRows.length+'؛ موارد مغایرت: '+conflicts.length+'؛ جدول قدیمی بدون تغییر باقی ماند.';
    }

    function applyAdminSchemaRepair(){
      const ss=ss_(), source=ss.getSheetByName('admin'), preview=ss.getSheetByName('admin_REPAIR_PREVIEW'), audit=ss.getSheetByName('admin_REPAIR_CONFLICTS');
      if(!source||!preview||!audit) throw new Error('ابتدا repairAdminSchemaPreview را اجرا کنید.');
      if(audit.getLastRow()>1) throw new Error('در پیش‌نمایش مغایرت وجود دارد. برای جلوگیری از حذف اطلاعات، اعمال اصلاح متوقف شد. ابتدا شیت admin_REPAIR_CONFLICTS را بررسی کنید.');
      const ph=preview.getRange(1,1,1,ADMIN_CANONICAL_HEADERS.length).getValues()[0].map(String);
      if(ADMIN_CANONICAL_HEADERS.some((h,i)=>normalizeHeaderKey_(h)!==normalizeHeaderKey_(ph[i]))) throw new Error('ساختار پیش‌نمایش معتبر نیست.');
      const rows=preview.getLastRow()>1?preview.getRange(2,1,preview.getLastRow()-1,ADMIN_CANONICAL_HEADERS.length).getValues():[];
      const idIndex=ADMIN_CANONICAL_HEADERS.indexOf('recordId'), ids=new Set();
      rows.forEach((r,i)=>{const id=String(r[idIndex]||'').trim();if(!id)throw new Error('شناسه رکورد در ردیف '+(i+2)+' خالی است.');if(ids.has(id))throw new Error('شناسه تکراری در پیش‌نمایش: '+id);ids.add(id);});
      const stamp=Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyyMMdd_HHmmss')+'_'+Utilities.getUuid().slice(0,6);
      const backupName='admin_BACKUP_'+stamp;
      source.setName(backupName);
      try{preview.setName('admin');}
      catch(err){source.setName('admin');throw err;}
      const repaired=ss.getSheetByName('admin');
      repaired.setFrozenRows(1);repaired.setRightToLeft(true);
      SpreadsheetApp.flush();
      return 'اصلاح ساختار انجام شد. نسخه اصلی با تمام ستون‌ها و داده‌های قبلی در شیت '+backupName+' نگهداری شد؛ تعداد رکوردهای یکپارچه: '+rows.length+'.';
    }

    function writeAdminAggregateRecord_(owner,rec){
      const sh=recordSheet_('admin',true);
      ensureAdminOwnerColumnsPresent_(sh);
      let headers=ensureCauseColumns_(sh,Array.isArray(rec.causes)?rec.causes:[]);
      ensureWasteCreatedAtColumn_(sh);
      headers=recordHeaders_(sh);
      const ownerCol=headerIndex_(headers,['نام کاربري مالک','نام کاربری مالک']), idCol=headerIndex_(headers,['recordId']);
      const creatorCol=headerIndex_(headers,['نام کاربري ثبت‌کننده','نام کاربری ثبت‌کننده','ثبت‌کننده','ثبت کننده']);
      const rows=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,headers.length).getValues():[];
      let idx=-1; for(let i=0;i<rows.length;i++) if(String(rows[i][idCol]||'')===String(rec.id)&&String(rows[i][ownerCol]||'')===String(owner)){idx=i;break;}
      const old=idx>=0?rows[idx]:null;
      const vals={
        'رديف':idx>=0?idx+1:Math.max(sh.getLastRow(),1),'تاريخ شمسي':jalaliDate_(rec.date),'شیفت کاری':String(rec.shift||''),'کد اپراتور':String(rec.personCode||''),'نام اپراتور':String(rec.personName||''),
        'ايستگاه':String(rec.station||''),'کد دستگاه':String(rec.machine||''),'قطعه / شبکه':String(rec.part||''),'نام محصول':String(rec.product||''),
        'تعداد ضايعات':Number(rec.quantity||0),'جمع کل ضايعات (گرم)':0,'توضيحات':String(rec.notes||''),'recordId':String(rec.id||''),
        'dateISO':normalizeDateISO_(rec.date),'updatedAt':new Date().toISOString(),'deleted':!!rec._deleted,'deletedAt':'','deletedBy':'',
        'ثبت‌کننده':String(rec.createdBy||(creatorCol>=0&&old?old[creatorCol]:'')||''),
        'نام کاربري ثبت‌کننده':String(rec.createdBy||(creatorCol>=0&&old?old[creatorCol]:'')||''),'نام کاربري مالک':String(owner||'')
      };
      const valueMap={}; Object.keys(vals).forEach(k=>valueMap[normalizeHeaderKey_(k)]=vals[k]);
      const incoming={}; (rec.causes||[]).forEach((c,i)=>{
        const key=normalizeHeaderKey_('وزن: '+normalizeCauseName_(c)), value=Number((rec.weights||[])[i]||0);
        const col=headers.findIndex(h=>normalizeHeaderKey_(h)===key), previous=old&&col>=0?Number(old[col]||0):0;
        incoming[key]=(old&&rec.causeWeightsExplicit!==true&&value===0&&previous>0)?previous:value;
      });
      const row=headers.map((h,i)=>{
        const key=normalizeHeaderKey_(h);
        if(Object.prototype.hasOwnProperty.call(valueMap,key) && headerIndex_(headers,[h])===i) return valueMap[key];
        if(key.startsWith(normalizeHeaderKey_('وزن: '))){
          const causeKey=normalizeHeaderKey_('وزن: '+normalizeCauseName_(String(h).replace(/^وزن\s*:\s*/,'')));
          if(Object.prototype.hasOwnProperty.call(incoming,causeKey)) return incoming[causeKey];
        }
        // Preserve any non-standard/legacy columns instead of blanking them on every edit.
        return old?old[i]:'';
      });
      const total= headers.reduce((sum,h,i)=>normalizeHeaderKey_(h).startsWith(normalizeHeaderKey_('وزن: '))?sum+Number(row[i]||0):sum,0);
      const totalCol=headerIndex_(headers,['جمع کل ضايعات (گرم)','جمع کل ضایعات (گرم)']);
      if(totalCol>=0) row[totalCol]=total;
      const targetRow=idx>=0?idx+2:sh.getLastRow()+1;
      sh.getRange(targetRow,1,1,headers.length).setValues([row]);
      writeLiteralRecordDates_(sh,targetRow,headers,rec);
      renumberSheetRows_(sh);
    }
    function deleteAdminAggregateRecord_(owner,id){
      const sh=ss_().getSheetByName('admin'); if(!sh||sh.getLastRow()<2)return;
      const headers=recordHeaders_(sh);
      const idCol=headerIndex_(headers,['recordId']);
      const ownerCol=headerIndex_(headers,['نام کاربری مالک','نام کاربري مالک']);
      if(idCol<0||ownerCol<0)return;
      const rows=sh.getRange(2,1,sh.getLastRow()-1,headers.length).getValues();
      for(let i=rows.length-1;i>=0;i--){
        if(String(rows[i][idCol]||'')===String(id) &&
           String(rows[i][ownerCol]||'')===String(owner)) sh.deleteRow(i+2);
      }
      renumberSheetRows_(sh);
    }
    function backfillAdminAggregate_(){
      let count=0;
      userRows_().forEach(u=>{
        readUserRecords_(u.username).forEach(rec=>{
          // Historical records without a stored creator remain unknown; owner is a separate field.
          rec.owner=u.username;
          rec.createdBy=String(rec.createdBy||'');
          writeAdminAggregateRecord_(u.username,rec);
          count++;
        });
      });
      return 'تجميع و اصلاح نام ثبت‌کننده انجام شد. تعداد رکوردهاي بررسي‌شده: '+count;
    }

    function readUserRecords_(username,aggregate,sourceSheetName){
      aggregate=!!aggregate;
      // sourceSheetName is used only for read-only recovery from the preserved
      // pre-repair admin backup. It deliberately bypasses recordSheet_ so that
      // reading a backup can never migrate, append headers, or rewrite it.
      const sh=sourceSheetName ? ss_().getSheetByName(sourceSheetName) : recordSheet_('admin',false);
      if(!sh || sh.getLastRow()<2) return [];
      const headers=recordHeaders_(sh), values=sh.getRange(2,1,sh.getLastRow()-1,headers.length).getValues();
      let causeCols=headers.map((h,i)=>({
        name:String(h||'').trim().replace(/^وزن\s*:\s*/, ''),
        index:i, explicit:/^وزن\s*:\s*/.test(String(h||''))
      })).filter(x=>x.name && x.explicit);

      if(causeCols.length===0){
        const reserved=new Set(['recordId','تاريخ شمسي','شیفت کاری','شیفت','shift','کد اپراتور','نام اپراتور','ايستگاه','کد دستگاه','قطعه / شبکه','نام محصول','تعداد ضايعات','جمع کل ضايعات (گرم)','توضيحات','dateISO','updatedAt','deleted','deletedAt','deletedBy','ثبت‌کننده','نام کاربري مالک','owner','archivedAt','archivedBy','رديف'].map(normalizeHeaderKey_));
        causeCols=headers.map((h,i)=>({name:String(h||'').trim(),index:i,explicit:false}))
          .filter(x=>x.name && !reserved.has(normalizeHeaderKey_(x.name)) && !/^__/.test(x.name));
      }

      // Collapse duplicate cause headings and preserve a non-zero value from any duplicate column.
      const uniqueCauses=[];
      causeCols.forEach(c=>{
        const key=normalizeHeaderKey_(c.name);
        let existing=uniqueCauses.find(x=>x.key===key);
        if(!existing) uniqueCauses.push({key:key,name:c.name,indices:[c.index]});
        else existing.indices.push(c.index);
      });

      const idIndex=headerIndex_(headers,['recordId']);
      const deletedIndex=headerIndex_(headers,['deleted']);
      const ownerIndex=headerIndex_(headers,['نام کاربری مالک','نام کاربري مالک']);
      const creatorIndex=headerIndex_(headers,['نام کاربری ثبت‌کننده','نام کاربري ثبت‌کننده','ثبت‌کننده','ثبت کننده']);
      const ownerIndexes=headers.map((h,i)=>({h:String(h||''),i})).filter(x=>headerIndex_([x.h],['نام کاربری مالک','نام کاربري مالک','owner'])===0).map(x=>x.i);
      const creatorIndexes=headers.map((h,i)=>({h:String(h||''),i})).filter(x=>headerIndex_([x.h],['نام کاربری ثبت‌کننده','نام کاربري ثبت‌کننده','ثبت‌کننده','ثبت کننده','createdBy'])===0).map(x=>x.i);
      const firstNonEmpty=(r,indices)=>{for(const i of indices){const v=r[i];if(v!==null&&v!==undefined&&String(v).trim()!=='')return v;}return '';};
      const get=(r,names)=>{const i=headerIndex_(headers,names);return i>=0?r[i]:'';};

      const records=values.filter(r=>idIndex>=0 && r[idIndex] &&
        (aggregate || String((ownerIndex>=0?r[ownerIndex]:'') || (creatorIndex>=0?r[creatorIndex]:'') || username)===String(username)) &&
        !(deletedIndex>=0 && (r[deletedIndex]===true || String(r[deletedIndex]).toUpperCase()==='TRUE'))
      ).map(r=>{
        const causes=uniqueCauses.map(c=>c.name);
        const weights=uniqueCauses.map(c=>{
          for(const i of c.indices){const n=Number(r[i]||0);if(n!==0)return n;}
          return 0;
        });
        return {
          id:String(r[idIndex]),
          date:normalizeDateISO_(get(r,['dateISO','تاريخ شمسي'])),
          rowNumber:values.indexOf(r)+2,
          shift:String(get(r,['شیفت کاری','شیفت','shift'])||''),
          personCode:String(get(r,['کد اپراتور','کد'])||''),
          personName:String(get(r,['نام اپراتور'])||''),
          station:String(get(r,['ايستگاه','ایستگاه','ايستگاه مرتبط','ایستگاه مرتبط'])||''),
          machine:String(get(r,['کد دستگاه'])||''),
          part:String(get(r,['قطعه / شبکه','قطعه /شبکه','قطعه'])||''),
          product:String(get(r,['نام محصول','مشخصه محصول','محصول'])||''),
          quantity:Number(get(r,['تعداد ضايعات','تعداد ضایعات'])||0),
          causes:causes, weights:weights,
          notes:String(get(r,['توضيحات','توضیحات'])||''),
          createdAt:(function(v){if(v instanceof Date)return v.toISOString();if(v===null||v===undefined||v==='')return '';const d=new Date(v);return isNaN(d.getTime())?'':d.toISOString();})(get(r,['createdAt'])),
          owner:aggregate?String(firstNonEmpty(r,ownerIndexes)|| (ownerIndex>=0?r[ownerIndex]||'':'') || firstNonEmpty(r,creatorIndexes) || username):username,
          createdBy:String(firstNonEmpty(r,creatorIndexes)|| (creatorIndex>=0?r[creatorIndex]||'':''))
        };
      });

      // The preserved pre-repair admin sheet also contains a legacy 14-column
      // side table (station, quantity, six causes, total, notes, owner/creator).
      // Merge those complementary values in memory only; never write to backup.
      if(sourceSheetName && records.length){
        const expectedSide=['ردیف','تاریخ شمسی','ایستگاه','تعداد ضایعات','وزن: تنظیمات','وزن: خرابی دستگاه','وزن: مواد اولیه','وزن: پرتی برش','وزن: دم قیچی','وزن: سایر','جمع کل ضایعات (گرم)','توضیحات','نام کاربری مالک','نام کاربری ثبت‌کننده'];
        let sideStart=-1;
        for(let i=ADMIN_CANONICAL_HEADERS.length;i<=headers.length-expectedSide.length;i++){
          let ok=true; for(let j=0;j<expectedSide.length;j++) if(normalizeHeaderKey_(headers[i+j])!==normalizeHeaderKey_(expectedSide[j])){ok=false;break;}
          if(ok){sideStart=i;break;}
        }
        if(sideStart>=0){
          const sideCauseNames=['تنظیمات','خرابی دستگاه','مواد اولیه','پرتی برش','دم قیچی','سایر'];
          const sideCols=[4,5,6,7,8,9];
          const byId={};
          values.forEach((row,rowIndex)=>{const id=String(row[idIndex]||'').trim();if(id)byId[id]={row:row,rowNumber:rowIndex+2};});
          records.forEach(rec=>{
            const entry=byId[rec.id]; if(!entry)return;
            const side=entry.row.slice(sideStart,sideStart+expectedSide.length);
            if(!side.length || !side[0])return;
            if(!rec.station && side[2])rec.station=String(side[2]);
            if(!rec.quantity && side[3]!=='' && side[3]!=null)rec.quantity=Number(side[3])||0;
            sideCauseNames.forEach((cause,j)=>{
              const ix=rec.causes.findIndex(c=>normalizeHeaderKey_(normalizeCauseName_(c))===normalizeHeaderKey_(cause));
              if(ix>=0 && !Number(rec.weights[ix]||0) && Number(side[sideCols[j]]||0))rec.weights[ix]=Number(side[sideCols[j]]);
            });
            if(!rec.notes && side[11])rec.notes=String(side[11]);
          });
        }
      }
      return records;
    }
    function listRecords_(session){
      if(!session || !session.username) throw new Error('نشست کاربری معتبر نیست.');
      // Entry page: every account, including admin, sees only its own records.
      return {records:readUserRecords_(session.username,false)};
    }
    function listDashboardRecords_(session){
      if(!session || !session.username) throw new Error('نشست کاربری معتبر نیست.');
      // Read-only shared history/dashboard for all authenticated accounts.
      return {records:readUserRecords_('admin',true)};
    }

    const MASTER_DATA_SHEET='MasterData';
    const MASTER_TABLE_HEADERS_=[['پرسنل','','ايستگاه ها','قطعات','محصولات','علت ها'],['کد','نام','نام','نام','نام','نام']];
    function cleanMasterCell_(v){return String(v==null?'':v).trim();}
    function validateMasterData_(master){
      if(!master || typeof master!=='object') throw new Error('ساختار اطلاعات پايه نامعتبر است.');
      const out={};
      ['people','stations','parts','products','causes'].forEach(k=>{
        if(!Array.isArray(master[k])) throw new Error('فهرست '+k+' نامعتبر است.');
        out[k]=master[k].map(x=>{
          if(k==='people'){
            if(!x || typeof x!=='object') throw new Error('يکي از اپراتورها نامعتبر است.');
            return {code:cleanMasterCell_(x.code),name:cleanMasterCell_(x.name)};
          }
          return cleanMasterCell_(x);
        }).filter(x=>k==='people'?(x.code&&x.name):!!x);
      });
      return out;
    }
    function readMasterTable_(sh){
      const last=Math.max(sh.getLastRow(),2);
      const vals=sh.getRange(1,1,last,6).getValues();
      // Backward compatibility: migrate the former A=key, B=JSON layout.
      const legacy=cleanMasterCell_(vals[1]&&vals[1][1]);
      if(legacy && legacy.charAt(0)==='{'){
        try{return validateMasterData_(JSON.parse(legacy));}catch(e){throw new Error('اطلاعات پايه قديمي در شيت MasterData معتبر نيست: '+e.message);}
      }
      const master={people:[],stations:[],parts:[],products:[],causes:[]};
      for(let r=2;r<vals.length;r++){
        const row=vals[r];
        const code=cleanMasterCell_(row[0]), person=cleanMasterCell_(row[1]);
        if(code && person) master.people.push({code:code,name:person});
        if(cleanMasterCell_(row[2])) master.stations.push(cleanMasterCell_(row[2]));
        if(cleanMasterCell_(row[3])) master.parts.push(cleanMasterCell_(row[3]));
        if(cleanMasterCell_(row[4])) master.products.push(cleanMasterCell_(row[4]));
        if(cleanMasterCell_(row[5])) master.causes.push(cleanMasterCell_(row[5]));
      }
      return validateMasterData_(master);
    }
    function writeMasterTable_(sh,master){
      const clean=validateMasterData_(master);
      const count=Math.max(clean.people.length,clean.stations.length,clean.parts.length,clean.products.length,clean.causes.length,1);
      const rows=[MASTER_TABLE_HEADERS_[0],MASTER_TABLE_HEADERS_[1]];
      for(let i=0;i<count;i++){
        const p=clean.people[i]||{};
        rows.push([p.code||'',p.name||'',clean.stations[i]||'',clean.parts[i]||'',clean.products[i]||'',clean.causes[i]||'']);
      }
      const oldRows=Math.max(sh.getLastRow(),rows.length,2);
      sh.getRange(1,1,oldRows,6).clearContent();
      sh.getRange(1,1,rows.length,6).setValues(rows);
      sh.setRightToLeft(true);
      sh.setFrozenRows(2);
      sh.getRange(1,1,2,6).setFontWeight('bold').setHorizontalAlignment('center');
      sh.getRange(1,1,1,6).setBackground('#dbeafe');
      sh.getRange(2,1,1,6).setBackground('#eff6ff');
      sh.setColumnWidth(1,95); sh.setColumnWidth(2,160);
      for(let c=3;c<=6;c++) sh.setColumnWidth(c,180);
      try{if(sh.getFilter())sh.getFilter().remove();sh.getRange(2,1,Math.max(rows.length-1,1),6).createFilter();}catch(e){}
      return clean;
    }
    function getMasterData_(){
      const sh=ss_().getSheetByName(MASTER_DATA_SHEET);
      if(!sh || sh.getLastRow()<2) return {master:null};
      const master=readMasterTable_(sh);
      // Read-only: legacy JSON is parsed by readMasterTable_ but never rewritten
      // as a side effect of opening the app or syncing records.
      return {master:master};
    }
    // Treat blank and numeric zero (including Persian/Arabic digits) as zero.
    // Any non-empty value that cannot be parsed safely is considered non-zero,
    // so a cause column is never deleted on an uncertain value.
    function causeWeightIsNonZero_(value){
      if(value===null || value===undefined || value==='') return false;
      if(typeof value==='number') return value!==0;
      let raw=String(value).trim();
      if(!raw) return false;
      raw=raw.replace(/[۰-۹]/g,ch=>String('۰۱۲۳۴۵۶۷۸۹'.indexOf(ch)))
             .replace(/[٠-٩]/g,ch=>String('٠١٢٣٤٥٦٧٨٩'.indexOf(ch)))
             .replace(/[٬,]/g,'').replace(/٫/g,'.').replace(/[−–]/g,'-');
      const n=Number(raw);
      return !Number.isFinite(n) || n!==0;
    }

    // Preflight every registered record sheet before changing ANY sheet or MasterData.
    // System sheets (MasterData, Users, Deleted_Archive, etc.) are deliberately excluded.
    function removeUnusedCauseColumns_(removedCauses){
      const causes=[];
      (removedCauses||[]).forEach(c=>{
        const name=normalizeCauseName_(c);
        if(name && !causes.some(x=>normalizeHeaderKey_(x)===normalizeHeaderKey_(name))) causes.push(name);
      });
      const ss=ss_();
      const names=['admin'];
      userRows_().forEach(u=>{
        const sheetName=safeSheetName_(u.username);
        if(!names.some(n=>n.toLowerCase()===sheetName.toLowerCase())) names.push(sheetName);
      });

      // Also detect orphaned dynamic cause columns left behind by an earlier
      // save that already removed the cause from MasterData. Standard legacy
      // causes are never treated as orphans.
      const configuredKeys=new Set((getMasterData_().master && getMasterData_().master.causes || [])
        .map(c=>normalizeHeaderKey_(normalizeCauseName_(c))));
      const standardKeys=new Set(STANDARD_CAUSES.map(c=>normalizeHeaderKey_(normalizeCauseName_(c))));
      names.forEach(name=>{
        const sh=ss.getSheetByName(name);
        if(!sh || sh.getLastRow()<1 || sh.getLastColumn()<1) return;
        recordHeaders_(sh).forEach(header=>{
          const raw=String(header||'').trim();
          const match=raw.match(/^وزن\s*:\s*(.+)$/);
          if(!match) return;
          const cause=normalizeCauseName_(match[1]);
          const key=normalizeHeaderKey_(cause);
          if(cause && !configuredKeys.has(key) && !standardKeys.has(key) &&
             !causes.some(x=>normalizeHeaderKey_(x)===key)) causes.push(cause);
        });
      });
      if(!causes.length) return {checked:names.length,removed:0};

      const plan=[];
      names.forEach(name=>{
        const sh=ss.getSheetByName(name);
        if(!sh || sh.getLastRow()<1 || sh.getLastColumn()<1) return;
        const headers=recordHeaders_(sh);
        const columns=[];
        causes.forEach(cause=>{
          const wanted=normalizeHeaderKey_('وزن: '+cause);
          const matches=[];
          headers.forEach((h,i)=>{if(normalizeHeaderKey_(h)===wanted) matches.push(i+1);});
          if(matches.length>1) throw new Error('در شیت «'+name+'» ستون وزن علت «'+cause+'» تکراری است؛ برای جلوگیری از حذف اشتباه، هیچ تغییری انجام نشد.');
          if(!matches.length) return;
          const col=matches[0];
          const rowCount=Math.max(sh.getLastRow()-1,0);
          if(rowCount){
            const values=sh.getRange(2,col,rowCount,1).getValues();
            for(let r=0;r<values.length;r++){
              if(causeWeightIsNonZero_(values[r][0])){
                throw new Error('علت «'+cause+'» به دلیل وجود وزن غیرصفر در شیت «'+name+'» (ردیف '+(r+2)+') قابل حذف نیست. ابتدا وزن آن را صفر کنید. هیچ ستونی حذف نشد.');
              }
            }
          }
          columns.push(col);
        });
        if(columns.length) plan.push({sheet:sh,columns:columns});
      });

      // All sheets and all causes passed validation. Delete only the exact matching
      // weight columns, right-to-left so earlier column indexes remain stable.
      let removed=0;
      plan.forEach(item=>{
        item.columns.sort((a,b)=>b-a).forEach(col=>{item.sheet.deleteColumn(col);removed++;});
      });
      return {checked:names.length,removed:removed};
    }

    function saveMasterData_(master){
      const lock=LockService.getScriptLock();
      lock.waitLock(30000);
      try{
        const clean=validateMasterData_(master);
        const ss=ss_();
        const sh=ss.getSheetByName(MASTER_DATA_SHEET);
        const previous=sh && sh.getLastRow()>=2 ? readMasterTable_(sh) : {causes:[]};
        const nextKeys=(clean.causes||[]).map(c=>normalizeHeaderKey_(normalizeCauseName_(c)));
        const removed=(previous.causes||[]).filter(c=>nextKeys.indexOf(normalizeHeaderKey_(normalizeCauseName_(c)))<0);

        // Critical ordering: validate all record-sheet values before deleting columns
        // or writing the new MasterData table.
        const removalResult=removeUnusedCauseColumns_(removed);
        const masterSheet=sh||ss.insertSheet(MASTER_DATA_SHEET);
        writeMasterTable_(masterSheet,clean);
        return {saved:true,master:clean,removedCauseColumns:removalResult.removed};
      } finally {
        lock.releaseLock();
      }
    }

    // Run manually from Apps Script editor to remove orphaned dynamic cause columns.
    // All registered record sheets are checked before any deletion.
    function cleanupOrphanCauseColumnsNow(){
      const lock=LockService.getScriptLock();
      lock.waitLock(30000);
      try{
        const result=removeUnusedCauseColumns_([]);
        return 'بررسی '+result.checked+' شیت انجام شد؛ '+result.removed+' ستون علتِ بدون وزن غیرصفر حذف شد.';
      } finally {
        lock.releaseLock();
      }
    }

    const ARCHIVE_META_HEADERS=['owner','archivedAt','archivedBy'];
    function archiveSheet_(){
      const ss=ss_(); let sh=ss.getSheetByName(ARCHIVE_SHEET);
      if(!sh){ sh=ss.insertSheet(ARCHIVE_SHEET); sh.setRightToLeft(true); }
      if(sh.getLastRow()===0){
        sh.getRange(1,1,1,ARCHIVE_META_HEADERS.length+RECORD_BASE_HEADERS.length+RECORD_TAIL_HEADERS.length)
          .setValues([ARCHIVE_META_HEADERS.concat(RECORD_BASE_HEADERS,RECORD_TAIL_HEADERS)]);
        sh.setFrozenRows(1);
      }
      sh.setRightToLeft(true);
      return sh;
    }
    // Normalize the deleted archive by HEADER NAME (never by column position).
    // A full copy of the original sheet is retained before replacement. Duplicate
    // cause columns are consolidated by taking the first non-zero value, not summed
    // (summing duplicate legacy columns would inflate weights).
    function normalizeArchiveSchema_(preferredHeaders){
      const ss=ss_(), source=archiveSheet_();
      const sourceName=source.getName();
      const oldHeaders=archiveHeaders_(source);
      const lastRow=source.getLastRow(), lastCol=source.getLastColumn();
      const oldRows=lastRow>1?source.getRange(2,1,lastRow-1,lastCol).getValues():[];
      const canonical=ARCHIVE_META_HEADERS.concat(RECORD_BASE_HEADERS,
        STANDARD_CAUSES.map(c=>'وزن: '+c),RECORD_TAIL_HEADERS);
      const extras=[];
      oldHeaders.forEach(h=>{
        const raw=String(h||'').trim(); if(!raw)return;
        const causeMatch=raw.match(/^وزن\s*:\s*(.+)$/);
        const mapped=causeMatch?'وزن: '+normalizeCauseName_(causeMatch[1]):raw;
        const key=normalizeHeaderKey_(mapped);
        if(!canonical.some(x=>normalizeHeaderKey_(x)===key) && !extras.some(x=>normalizeHeaderKey_(x)===key)) extras.push(mapped);
      });
      const newHeaders=canonical.concat(extras);
      const oldKeys=oldHeaders.map(h=>{
        const raw=String(h||'').trim(), m=raw.match(/^وزن\s*:\s*(.+)$/);
        return normalizeHeaderKey_(m?'وزن: '+normalizeCauseName_(m[1]):raw);
      });
      const rows=oldRows.map(oldRow=>newHeaders.map(header=>{
        const key=normalizeHeaderKey_(header), matches=[];
        oldKeys.forEach((k,i)=>{if(k===key)matches.push(oldRow[i]);});
        if(!matches.length)return '';
        if(key.indexOf(normalizeHeaderKey_('وزن: '))===0){
          const nonZero=matches.filter(v=>v!==''&&v!==null&&v!==undefined&&Number(v)!==0);
          const distinct=Array.from(new Set(nonZero.map(v=>String(Number(v)))));
          if(distinct.length>1) throw new Error('مقادیر متعارض در ستون تکراری '+header+' در ردیف '+(oldRows.indexOf(oldRow)+2)+' وجود دارد؛ برای جلوگیری از حذف یا جابه‌جایی وزن‌ها، اصلاح متوقف شد.');
          return nonZero.length?nonZero[0]:(matches.find(v=>v!==''&&v!==null&&v!==undefined)??0);
        }
        const populated=matches.filter(v=>v!==''&&v!==null&&v!==undefined);
        const distinct=Array.from(new Set(populated.map(v=>String(v))));
        if(distinct.length>1) throw new Error('مقادیر متعارض در ستون تکراری '+header+' در ردیف '+(oldRows.indexOf(oldRow)+2)+' وجود دارد؛ اصلاح آرشیو متوقف شد.');
        return populated.length?populated[0]:(matches[0]??'');
      }));
      // Never overwrite a previous recovery copy. A unique timestamped copy is made
      // before the live archive is changed; failure before the rename leaves source intact.
      const stamp=Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyyMMdd_HHmmss')+'_'+Utilities.getUuid().slice(0,6);
      const backupName=('Deleted_Archive_BAK_'+stamp).slice(0,99);
      const backup=source.copyTo(ss); backup.setName(backupName); backup.hideSheet();
      let temp=null, sourceRenamed=false;
      try{
        temp=ss.insertSheet('DA_TMP_'+stamp);
        temp.getRange(1,1,1,newHeaders.length).setValues([newHeaders]);
        if(rows.length)temp.getRange(2,1,rows.length,newHeaders.length).setValues(rows);
        temp.setFrozenRows(1); temp.setRightToLeft(true);
        // Verify dimensions and critical identity columns before swapping names.
        const check=temp.getRange(1,1,1,newHeaders.length).getValues()[0].map(String);
        if(check.length!==newHeaders.length || headerIndex_(check,['owner'])<0 || headerIndex_(check,['recordId'])<0)
          throw new Error('اعتبارسنجی ساختار موقت آرشیو ناموفق بود؛ شیت اصلی دست‌نخورده باقی ماند.');
        source.setName(('Deleted_Archive_OLD_'+stamp).slice(0,99)); sourceRenamed=true;
        temp.setName(ARCHIVE_SHEET);
        source.hideSheet();
        temp=null;
      }catch(err){
        if(temp){try{ss.deleteSheet(temp);}catch(ignore){}}
        if(sourceRenamed && !ss.getSheetByName(ARCHIVE_SHEET)){try{source.setName(ARCHIVE_SHEET);source.showSheet();}catch(rollbackError){}}
        throw new Error('اصلاح آرشیو کامل نشد. نسخه اصلی و نسخه پشتیبان حفظ شدند: '+String(err&&err.message||err));
      }
      return {success:true,backupSheet:backupName,rows:rows.length,columns:newHeaders.length,
        message:'ساختار آرشیو بر اساس نام ستون‌ها یکسان شد؛ نسخه پشتیبان مخفی با نام '+backupName+' ایجاد شد.'};
    }
    function normalizeJalaliDisplay_(input){
      if(input===null || input===undefined || input==='') return '';
      if(input instanceof Date) return jalaliDate_(input);
      const raw=String(input).replace(/&#x20;|&#32;/gi,' ').trim();
      // حالت استاندارد شمسي: YYYY/MM/DD
      const m=raw.match(/^(\d{3,4})\s*[\/\-]\s*(\d{1,2})\s*[\/\-]\s*(\d{1,2})$/);
      if(m) return m[1]+'/'+String(Number(m[2])).padStart(2,'0')+'/'+String(Number(m[3])).padStart(2,'0');
      // حالت واردشده با ترتيب آمريکايي/معکوس M/D/YYYY؛ نمونه 8/5/1405 => 1405/08/05
      const reversed=raw.match(/^(\d{1,2})\s*[\/\-]\s*(\d{1,2})\s*[\/\-]\s*(\d{4})$/);
      if(reversed){
        const month=Number(reversed[1]), day=Number(reversed[2]);
        if(month>=1 && month<=12 && day>=1 && day<=31)
          return reversed[3]+'/'+String(month).padStart(2,'0')+'/'+String(day).padStart(2,'0');
      }
      const iso=raw.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
      if(iso) return jalaliDate_(raw);
      return raw;
    }
    function archiveWriteFromSourceRow_(owner,sourceHeaders,sourceRow,archivedAt,archivedBy){
      // Append-only archive schema repair: never clear, reorder, or rewrite existing archive rows.
      const sh=archiveSheet_();
      let headers=archiveHeaders_(sh);
      const sourceCauseHeaders=(sourceHeaders||[]).filter(h=>/^وزن\s*:\s*/.test(String(h||'').trim()));
      const required=ARCHIVE_META_HEADERS.concat(RECORD_BASE_HEADERS,
        STANDARD_CAUSES.map(c=>'وزن: '+c),RECORD_TAIL_HEADERS,sourceCauseHeaders);
      required.forEach(h=>{
        if(headerIndex_(headers,[h])<0){
          const col=Math.max(sh.getLastColumn(),1)+1;
          sh.getRange(1,col).setValue(h);
          headers=archiveHeaders_(sh);
        }
      });

      const values={};
      const put=(key,value)=>{
        const k=normalizeHeaderKey_(key);
        if(!Object.prototype.hasOwnProperty.call(values,k) ||
           values[k]==='' || values[k]===null || values[k]===undefined ||
           (k.indexOf(normalizeHeaderKey_('وزن: '))===0 && Number(values[k]||0)===0 && Number(value||0)!==0)){
          values[k]=value;
        }
      };
      put('owner',String(owner||''));
      put('archivedAt',archivedAt||new Date());
      put('archivedBy',String(archivedBy||''));
      let sourceDateISO='';
      let sourceJalali='';
      sourceHeaders.forEach((h,i)=>{
        if(!h) return;
        const raw=String(h);
        if(['owner','archivedAt','archivedBy'].includes(raw)) return;
        const hkey=normalizeHeaderKey_(raw);
        const causeName=normalizeCauseName_(raw.replace(/^وزن\s*:\s*/,''));
        const isCause=/^وزن\s*:\s*/.test(raw) || STANDARD_CAUSES.some(c=>normalizeCauseName_(c)===causeName);
        const key=isCause?'وزن: '+causeName:raw;
        let incoming=sourceRow[i];
        // dateISO is the canonical Gregorian date. If Sheets has already
        // coerced a Jalali-looking cell into a Date object, never convert that
        // Date as Gregorian year 1405 (which produces Persian year 0784).
        if(hkey===normalizeHeaderKey_('dateISO')) sourceDateISO=normalizeDateISO_(incoming);
        if(hkey===normalizeHeaderKey_('تاريخ شمسي') || hkey===normalizeHeaderKey_('تاریخ شمسی')) sourceJalali=incoming;
        if(hkey===normalizeHeaderKey_('dateISO')) incoming=sourceDateISO;
        else if(hkey===normalizeHeaderKey_('تاريخ شمسي') || hkey===normalizeHeaderKey_('تاریخ شمسی')) {
          const rawText=(incoming instanceof Date)?'':normalizeJalaliDisplay_(incoming);
          incoming=(sourceDateISO && /^\d{4}-\d{2}-\d{2}$/.test(sourceDateISO))?jalaliDate_(sourceDateISO):rawText;
        }
        put(key,incoming);
      });
      // If the source had a canonical ISO value, it wins over a coerced date
      // object and is converted back to a stable Jalali display string.
      if(sourceDateISO && /^\d{4}-\d{2}-\d{2}$/.test(sourceDateISO)){
        values[normalizeHeaderKey_('تاريخ شمسي')]=jalaliDate_(sourceDateISO);
        values[normalizeHeaderKey_('dateISO')]=sourceDateISO;
      }
      values[normalizeHeaderKey_('deleted')]=true;
      values[normalizeHeaderKey_('deletedAt')]=archivedAt||new Date();
      values[normalizeHeaderKey_('deletedBy')]=String(archivedBy||'');

      const row=headers.map(h=>{
        const key=normalizeHeaderKey_(h);
        return Object.prototype.hasOwnProperty.call(values,key)?values[key]:'';
      });
      // Set TEXT format BEFORE writing. Setting it after appendRow is too late:
      // Google Sheets may already have parsed 1405/08/29 as a Gregorian date.
      headers.forEach((h,i)=>{
        const key=normalizeHeaderKey_(h);
        if(['recordId','dateISO','تاريخ شمسي','تاريخ شمسي'].some(x=>key===normalizeHeaderKey_(x)))
          sh.getRange(1,i+1,Math.max(sh.getMaxRows(),2),1).setNumberFormat('@');
      });
      const appendAt=sh.getLastRow()+1;
      sh.getRange(appendAt,1,1,headers.length).setValues([row]);
      // Force date identifiers to literal text AFTER the row write as well.
      // Sheets may coerce a Jalali-looking value such as 1405/09/02 into a
      // Gregorian date even when the column was preformatted as Plain text.
      // A leading apostrophe makes the entered value unambiguously textual.
      const archiveJalaliCol=headerIndex_(headers,['تاريخ شمسي','تاریخ شمسی']);
      if(archiveJalaliCol>=0){
        const jalaliValue=String(values[normalizeHeaderKey_('تاريخ شمسي')]||'');
        const cell=sh.getRange(appendAt,archiveJalaliCol+1);
        cell.setNumberFormat('@');
        // Prefix the value with an apostrophe at the Sheets input boundary.
        // This is the spreadsheet's explicit text-entry escape; unlike writing
        // a slash-delimited string through setValues/RichTextValue, it prevents
        // locale-dependent parsing of Jalali years such as 1405/09/03.
        const literalText=String(jalaliValue||'');
        cell.setValue(literalText ? "'"+literalText : '');
        const storedJalali=cell.getValue();
        if(literalText && (storedJalali instanceof Date || String(storedJalali)!==literalText)){
          // Last-resort text formula: its evaluated result is a string, never a date.
          cell.setFormula('="'+literalText.replace(/"/g,'""')+'"');
          const verified=cell.getValue();
          if(verified instanceof Date || String(verified)!==literalText)
            throw new Error('ثبت تاریخ شمسی به‌صورت متن در بایگانی تأیید نشد: '+literalText);
        }
      }
      const archiveISOCol=headerIndex_(headers,['dateISO']);
      if(archiveISOCol>=0){
        const isoValue=String(values[normalizeHeaderKey_('dateISO')]||'');
        const cell=sh.getRange(appendAt,archiveISOCol+1);
        cell.setNumberFormat('@');
        const literalISO=String(isoValue||'');
        cell.setValue(literalISO ? "'"+literalISO : '');
        const storedISO=cell.getValue();
        if(literalISO && (storedISO instanceof Date || String(storedISO)!==literalISO))
          throw new Error('ثبت dateISO به‌صورت متن در بایگانی تأیید نشد: '+literalISO);
      }
      renumberSheetRows_(sh);
      headers.forEach((h,i)=>{
        const key=normalizeHeaderKey_(h);
        if(key.indexOf(normalizeHeaderKey_('وزن: '))===0 ||
           key===normalizeHeaderKey_('جمع کل ضايعات (گرم)') ||
           key===normalizeHeaderKey_('تعداد ضايعات'))
          sh.getRange(2,i+1,Math.max(sh.getLastRow()-1,1),1).setNumberFormat('0.##');
      });
    }
    function archiveHeaders_(sh){ return sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0].map(String); }
    function rowToRecord_(headers,row,owner){
      const get=(names)=>{const i=headerIndex_(headers,names);return i>=0?row[i]:'';};
      const causeNames=[];
      headers.forEach(h=>{
        const raw=String(h||'').trim();
        if(/^وزن\s*:\s*/.test(raw)){
          const name=normalizeCauseName_(raw.replace(/^وزن\s*:\s*/, '').trim());
          if(name && !causeNames.some(x=>normalizeHeaderKey_(x)===normalizeHeaderKey_(name))) causeNames.push(name);
        }
      });
      configuredCauseNames_().forEach(c=>{
        if(!causeNames.some(x=>normalizeHeaderKey_(x)===normalizeHeaderKey_(c))) causeNames.push(c);
      });
      const causes=causeNames;
      const weights=causes.map(c=>{
        const prefixed=headerIndex_(headers,['وزن: '+c]);
        const bare=headerIndex_(headers,[c]);
        const a=prefixed>=0?Number(row[prefixed]||0):0;
        const b=bare>=0?Number(row[bare]||0):0;
        return a!==0?a:b;
      });
      const totalIndex=headerIndex_(headers,['جمع کل ضايعات (گرم)','جمع کل ضایعات (گرم)']);
      const calculated=weights.reduce((a,v)=>a+Number(v||0),0);
      const first=(names)=>{for(const name of names){const v=get([name]);if(v!==''&&v!==null&&v!==undefined)return v;}return '';};
      return {
        id:String(get(['recordId'])),
        date:normalizeDateISO_(first(['dateISO','تاريخ شمسي','تاریخ شمسی','تاريخ ثبت','تاريخ'])),
        personCode:String(first(['کد اپراتور','کد'])),
        personName:String(get(['نام اپراتور'])||''),
        station:String(first(['ايستگاه','ایستگاه','ايستگاه مرتبط','ایستگاه مرتبط'])),
        machine:String(get(['کد دستگاه'])||''),
        part:String(first(['قطعه / شبکه','قطعه /شبکه','قطعه'])),
        product:String(first(['نام محصول','مشخصه محصول','محصول'])),
        quantity:Number(get(['تعداد ضايعات','تعداد ضایعات'])||0),
        causes:causes,weights:weights,
        totalWeight:(totalIndex>=0 && Number(row[totalIndex]||0)!==0)?Number(row[totalIndex]):calculated,
        notes:String(first(['توضيحات','توضیحات'])||''),
        owner:owner||'',
        createdBy:String(first(['ثبت‌کننده','ثبت کننده','نام کاربری ثبت‌کننده','نام کاربري ثبت‌کننده'])||'')
      };
    }
    function archiveWrite_(owner,rec,archivedAt,archivedBy){
      // Compatibility path for legacy JSON migrations. Convert the record into the
      // same complete column schema used by live user sheets.
      const causes=Array.isArray(rec.causes)?rec.causes:[];
      const headers=RECORD_BASE_HEADERS.concat(causes.map(c=>'وزن: '+String(c)),RECORD_TAIL_HEADERS);
      const values={recordId:String(rec.id||''),'تاريخ شمسي':jalaliDate_(rec.date),'کد اپراتور':String(rec.personCode||''),
        'نام اپراتور':String(rec.personName||''),'ايستگاه':String(rec.station||''),'کد دستگاه':String(rec.machine||''),
        'قطعه / شبکه':String(rec.part||''),'نام محصول':String(rec.product||''),'تعداد ضايعات':Number(rec.quantity||0),
        'جمع کل ضايعات (گرم)':(rec.weights||[]).reduce((a,v)=>a+Number(v||0),0),'توضيحات':String(rec.notes||''),
        dateISO:normalizeDateISO_(rec.date),updatedAt:new Date().toISOString(),deleted:true,deletedAt:archivedAt||new Date(),deletedBy:String(archivedBy||'')};
      causes.forEach((c,i)=>values['وزن: '+String(c)]=Number((rec.weights||[])[i]||0));
      archiveWriteFromSourceRow_(owner,headers,headers.map(h=>Object.prototype.hasOwnProperty.call(values,h)?values[h]:''),archivedAt,archivedBy);
    }
    function migrateArchiveJson_(){
      const sh=archiveSheet_(); let headers=archiveHeaders_(sh);
      const jsonCol=headers.indexOf('recordJSON'); if(jsonCol<0) return;
      let markerCol=headers.indexOf('migratedToColumns');
      const rows=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,sh.getLastColumn()).getValues():[];
      const parsed=[];
      rows.forEach(r=>{if(markerCol>=0 && String(r[markerCol])==='YES')return;try{const rec=JSON.parse(String(r[jsonCol]||''));if(rec&&rec.id)parsed.push({owner:String(r[0]||rec.owner||''),at:r[1]||new Date(),by:String(r[2]||''),rec:rec});}catch(e){}});
      // Keep the old sheet intact until every legacy record has been converted.
      parsed.forEach(x=>archiveWrite_(x.owner,x.rec,x.at,x.by));
      // Mark migrated legacy rows, rather than deleting them, so recovery remains possible.
      if(markerCol<0){sh.getRange(1,sh.getLastColumn()+1).setValue('migratedToColumns');markerCol=sh.getLastColumn()-1;}
      if(rows.length) sh.getRange(2,markerCol+1,rows.length,1).setValues(rows.map(r=>[r[jsonCol]?'YES':'']));
    }
    function archiveFind_(owner,id,archiveRow){
      const sh=archiveSheet_(), headers=archiveHeaders_(sh), rows=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,headers.length).getValues():[];
      const ownerCol=headers.indexOf('owner'), idCol=headers.indexOf('recordId');
      // Use the exact physical archive row supplied by the UI. Do not silently
      // fall back to another record if IDs are duplicated or the list has changed.
      if(archiveRow!==undefined && archiveRow!==null && Number(archiveRow)>=2){
        const i=Number(archiveRow)-2;
        if(i>=0&&i<rows.length&&String(rows[i][ownerCol])===String(owner)&&String(rows[i][idCol])===String(id))
          return {sheet:sh,headers:headers,row:rows[i],rowNumber:i+2};
        throw new Error('رديف انتخاب‌شده در بايگاني تغيير کرده است. فهرست را دوباره بارگذاري کنيد؛ براي جلوگيري از بازيابي رکورد اشتباه، عمليات متوقف شد.');
      }
      for(let i=0;i<rows.length;i++) if(String(rows[i][ownerCol])===String(owner)&&String(rows[i][idCol])===String(id)) return {sheet:sh,headers:headers,row:rows[i],rowNumber:i+2};
      return null;
    }
    function archiveAndDeleteRecord_(owner,id,deletedBy){
      const sh=recordSheet_(owner,false);
      if(sh && sh.getLastRow()>=2){
        const headers=recordHeaders_(sh);
        const rows=sh.getRange(2,1,sh.getLastRow()-1,headers.length).getValues();
        const idCol=headerIndex_(headers,['recordId']);
        const ownerCol=headerIndex_(headers,['نام کاربری مالک','نام کاربري مالک']);
        const idx=rows.findIndex(r=>idCol>=0 && String(r[idCol])===String(id) &&
          (ownerCol<0||String(r[ownerCol]||'admin')===String(owner)));
        if(idx>=0){
          // Archive the exact source row before removing it; no reconstructed weights.
          if(!archiveFind_(owner,id)) archiveWriteFromSourceRow_(owner,headers,rows[idx],new Date(),deletedBy);
          sh.deleteRow(idx+2);
          renumberSheetRows_(sh);
          return {deleted:true};
        }
      }
      if(archiveFind_(owner,id)) return {deleted:true,alreadyArchived:true};
      // A recovered record may exist only in the preserved admin backup and not
      // in its original user tab. Archive its complete reconstructed values before
      // allowing the live-list tombstone to hide it.
      const backupName='admin_BACKUP_20261121_131851';
      const recovered=readUserRecords_('admin',true,backupName).find(r=>String(r.id)===String(id) && (!r.owner || String(r.owner)===String(owner)));
      if(recovered){archiveWrite_(owner,recovered,new Date(),deletedBy);return {deleted:true,recoveredFromBackup:true};}
      return {deleted:true,alreadyMissing:true,owner:owner,id:id};
    }
    function migrateLegacyDeleted_(){
      const archive=archiveSheet_(), sh=recordSheet_('admin',false);
      if(!sh || sh.getLastRow()<2) return {migrated:0};
      const headers=recordHeaders_(sh), rows=sh.getRange(2,1,sh.getLastRow()-1,headers.length).getValues();
      const ownerCol=headerIndex_(headers,['نام کاربری مالک','نام کاربري مالک']), idCol=headerIndex_(headers,['recordId']), deletedCol=headerIndex_(headers,['deleted']);
      if(ownerCol<0||idCol<0||deletedCol<0) return {migrated:0};
      let migrated=0;
      for(let i=rows.length-1;i>=0;i--){
        const row=rows[i], id=String(row[idCol]||''), owner=String(row[ownerCol]||'');
        if(id && owner && (row[deletedCol]===true||String(row[deletedCol]).toUpperCase()==='TRUE')){
          if(!archiveFind_(owner,id)) archiveWriteFromSourceRow_(owner,headers,row,new Date(), 'legacy');
          sh.deleteRow(i+2); migrated++;
        }
      }
      return {migrated:migrated};
    }

    // Run once after replacing Code.gs to adopt the single-sheet architecture.
    // Test records are intentionally cleared; Users and MasterData are retained.
    function applyCentralStorageReset(){
      const lock=LockService.getScriptLock(); lock.waitLock(30000);
      try{
        const ss=ss_(), central=recordSheet_('admin',true);
        if(central.getLastRow()>1) central.getRange(2,1,central.getLastRow()-1,central.getLastColumn()).clearContent();
        const archive=ss.getSheetByName(ARCHIVE_SHEET);
        if(archive && archive.getLastRow()>1) archive.getRange(2,1,archive.getLastRow()-1,archive.getLastColumn()).clearContent();
        const removed=[];
        userRows_().forEach(u=>{
          const name=safeSheetName_(u.username);
          if(name.toLowerCase()==='admin' || name===USERS_SHEET || name===MASTER_DATA_SHEET || name===ARCHIVE_SHEET) return;
          const sh=ss.getSheetByName(name);
          if(sh){ss.deleteSheet(sh);removed.push(name);}
        });
        return {applied:true,storage:'admin',clearedTestRecords:true,deletedUserSheets:removed};
      } finally {lock.releaseLock();}
    }

    function listDeletedRecords_(){
      // Read the archive as-is. No automatic migration or schema rewrite during a read.
      const sh=archiveSheet_(),headers=archiveHeaders_(sh);
      if(sh.getLastRow()<2)return {records:[]};
      const values=sh.getRange(2,1,sh.getLastRow()-1,headers.length).getValues();
      const out=values.map((r,i)=>{
        const get=names=>{const c=headerIndex_(headers,names);return c>=0?r[c]:'';};
        if(!get(['recordId']))return null;
        const owner=String(get(['owner'])||'');
        const rec=rowToRecord_(headers,r,owner);
        rec.owner=owner;
        rec.deletedAt=get(['archivedAt'])?new Date(get(['archivedAt'])).toISOString():'';
        rec.deletedBy=String(get(['archivedBy'])||'');
        rec.archiveRow=i+2;
        return rec;
      }).filter(Boolean);
      return {records:out};
    }
    function writeAdminRestoredDateText_(owner,id,jalaliDisplay,isoDate){
      const sh=recordSheet_('admin',true);
      const headers=recordHeaders_(sh);
      const ownerCol=headerIndex_(headers,['نام کاربري مالک','نام کاربری مالک']);
      const idCol=headerIndex_(headers,['recordId']);
      const jalaliCol=headerIndex_(headers,['تاريخ شمسي','تاریخ شمسی']);
      const isoCol=headerIndex_(headers,['dateISO']);
      if(idCol<0||ownerCol<0) throw new Error('ستون‌های شناسه و مالک در شیت admin پیدا نشد.');
      if(sh.getLastRow()<2) throw new Error('رکورد بازیابی‌شده در شیت admin ثبت نشد.');
      const rows=sh.getRange(2,1,sh.getLastRow()-1,headers.length).getValues();
      const index=rows.findIndex(r=>String(r[idCol]||'')===String(id)&&String(r[ownerCol]||'')===String(owner));
      if(index<0) throw new Error('ردیف رکورد بازیابی‌شده برای تثبیت تاریخ در شیت admin پیدا نشد.');
      const rowNumber=index+2;
      if(jalaliCol>=0){
        const cell=sh.getRange(rowNumber,jalaliCol+1);
        cell.setNumberFormat('@');
        cell.setRichTextValue(SpreadsheetApp.newRichTextValue().setText(String(jalaliDisplay||'')).build());
      }
      if(isoCol>=0){
        const cell=sh.getRange(rowNumber,isoCol+1);
        cell.setNumberFormat('@');
        cell.setRichTextValue(SpreadsheetApp.newRichTextValue().setText(String(isoDate||'')).build());
      }
      SpreadsheetApp.flush();
    }
    function restoreDeletedRecord_(b){
      const owner=String(b.owner||'').trim(), id=String(b.id||'').trim();
      if(!owner||!id) throw new Error('شناسه رکورد يا مالک مشخص نيست.');
      const lock=LockService.getScriptLock(); lock.waitLock(20000);
      try {
        const found=archiveFind_(owner,id,b.archiveRow);
        if(!found) throw new Error('رکورد بايگاني پيدا نشد.');
        // Reconstruct every cause/weight from the selected archive row and mark
        // weights as explicit: zero is a real value during restore, not a cue
        // to copy a stale value from an existing live row.
        const rec=rowToRecord_(found.headers,found.row,owner);

        // Restore from the archive's original Jalali text. Keep this exact
        // display value separately so it can be written as TEXT to admin;
        // otherwise a pre-existing date number format can reinterpret it.
        let restoredJalaliDisplay='';
        const isoIndex=headerIndex_(found.headers,['dateISO']);
        const archivedISO=isoIndex>=0?normalizeDateISO_(found.row[isoIndex]):'';
        if(archivedISO && /^\d{4}-\d{2}-\d{2}$/.test(archivedISO)){
          // Canonical Gregorian ISO prevents a previously coerced Jalali cell
          // such as 0784/06/06 from overriding the original 1405 date.
          rec.date=archivedISO;
          restoredJalaliDisplay=jalaliDate_(archivedISO);
        } else {
          const jalaliDateIndex=headerIndex_(found.headers,
            ['تاريخ شمسي','تاریخ شمسی','تاریخ ثبت','تاريخ']);
          if(jalaliDateIndex>=0){
            const archivedJalaliDate=found.row[jalaliDateIndex];
            const candidate=normalizeJalaliDisplay_(archivedJalaliDate);
            if(/^1[2-6]\d{2}\/\d{2}\/\d{2}$/.test(candidate)){
              restoredJalaliDisplay=candidate;
              const restoredISO=normalizeDateISO_(candidate);
              if(restoredISO) rec.date=restoredISO;
            }
          }
        }
        if(!restoredJalaliDisplay) restoredJalaliDisplay=jalaliDate_(rec.date);

        rec.owner=owner;
        rec.causeWeightsExplicit=true;
        if(!rec.id) rec.id=id;
        if(String(rec.id)!==id) throw new Error('شناسه رکورد با رديف انتخاب‌شده در بايگاني مطابقت ندارد.');

        // Validate the aggregate destination before changing either live sheet.
        const adminSheet=recordSheet_('admin',true);
        ensureCauseColumns_(adminSheet,Array.isArray(rec.causes)?rec.causes:[]);
        // Restore directly into the shared admin table; owner identifies the account.
        writeAdminAggregateRecord_(owner,rec);
        // Force both admin date fields to literal text from the archived
        // Jalali date. This is intentionally after the aggregate upsert so
        // Sheets cell formatting cannot shift/reinterpret the restored date.
        writeAdminRestoredDateText_(owner,id,restoredJalaliDisplay,normalizeDateISO_(rec.date));
        // Remove the archive row only after both writes have succeeded.
        found.sheet.deleteRow(found.rowNumber);
        renumberSheetRows_(found.sheet);
        return {restored:true,id:id,owner:owner,restoredDateISO:normalizeDateISO_(rec.date),restoredJalaliDisplay:jalaliDate_(rec.date),archiveDateISO:archivedISO||''};
      } finally { lock.releaseLock(); }
    }

    function permanentDeleteAuditSheet_(){
      const ss=ss_(); let sh=ss.getSheetByName('Permanent_Delete_Audit');
      if(!sh){sh=ss.insertSheet('Permanent_Delete_Audit');sh.getRange(1,1,1,4).setValues([['owner','recordId','deletedAt','deletedBy']]);sh.setFrozenRows(1);sh.setRightToLeft(true);}
      return sh;
    }
    function recordPermanentDeletion_(owner,id,deletedBy){
      const sh=permanentDeleteAuditSheet_(), rows=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,4).getValues():[];
      if(rows.some(r=>String(r[0])===String(owner)&&String(r[1])===String(id)))return;
      sh.appendRow([String(owner||''),String(id||''),new Date(),String(deletedBy||'')]);
    }

    function deleteArchivedRecord_(b){
      const owner=String(b.owner||''), id=String(b.id||'');
      if(!owner||!id) throw new Error('شناسه رکورد يا مالک مشخص نيست.');
      const found=archiveFind_(owner,id,b.archiveRow);
      if(!found) return {deleted:true,alreadyMissing:true};
      // Keep a permanent tombstone so the preserved pre-repair backup cannot
      // make this explicitly purged record reappear in the live list.
      recordPermanentDeletion_(owner,id,b.deletedBy||'admin');
      found.sheet.deleteRow(found.rowNumber);
      renumberSheetRows_(found.sheet);
      return {deleted:true,id:id,owner:owner};
    }
    function resetAllRecords_(){
      const lock=LockService.getScriptLock(); lock.waitLock(20000);
      try{
        const users=userRows_();
        // A full reset must also suppress records that would otherwise be
        // recovered from the immutable pre-repair backup on the next list read.
        const tombstoneIds=new Set();
        ['admin','admin_BACKUP_20261121_131851'].forEach(name=>{
          const sh=ss_().getSheetByName(name); if(!sh||sh.getLastRow()<2)return;
          const h=recordHeaders_(sh), c=headerIndex_(h,['recordId']); if(c<0)return;
          sh.getRange(2,c+1,sh.getLastRow()-1,1).getValues().forEach(r=>{const id=String(r[0]||'').trim();if(id)tombstoneIds.add(id);});
        });
        const audit=permanentDeleteAuditSheet_();
        tombstoneIds.forEach(id=>recordPermanentDeletion_('admin',id,'resetAllRecords'));
        const central=recordSheet_('admin',false);
        if(central && central.getLastRow()>1) central.getRange(2,1,central.getLastRow()-1,central.getLastColumn()).clearContent();
        const archive=archiveSheet_();
        if(archive.getLastRow()>1) archive.getRange(2,1,archive.getLastRow()-1,archive.getLastColumn()).clearContent();
        return {cleared:true,users:users.length};
      } finally {lock.releaseLock();}
    }

    function recordCreator_(sh,id,owner){
      if(!sh||sh.getLastRow()<2)return null;
      const headers=recordHeaders_(sh);
      const idCol=headerIndex_(headers,['recordId']);
      const creatorCol=headerIndex_(headers,['نام کاربري ثبت‌کننده','نام کاربری ثبت‌کننده','ثبت‌کننده','ثبت کننده']);
      const ownerCol=headerIndex_(headers,['نام کاربری مالک','نام کاربري مالک']);
      if(idCol<0)return null;
      const rows=sh.getRange(2,1,sh.getLastRow()-1,headers.length).getValues();
      for(let i=0;i<rows.length;i++){
        if(String(rows[i][idCol]||'')===String(id) &&
          (ownerCol<0||String(rows[i][ownerCol]||'')===String(owner)))
          return {found:true,value:creatorCol>=0?String(rows[i][creatorCol]||''):''};
      }
      return null;
    }
    // One-time setup: install an authorized edit trigger so manual sheet edits
    // propagate between the consolidated admin sheet and each owner's sheet.
    function setupWasteSheetSyncTrigger(){
      const ss=ss_();
      ScriptApp.getProjectTriggers().forEach(t=>{
        if(t.getHandlerFunction()==='handleWasteSheetEdit_') ScriptApp.deleteTrigger(t);
      });
      ScriptApp.newTrigger('handleWasteSheetEdit_').forSpreadsheet(ss).onEdit().create();
      return 'محرک همگام‌سازی ویرایش شیت‌ها فعال شد.';
    }

    function recordFromEditedSheetRow_(sh,rowNumber,owner,aggregate,editedRange){
      const headers=recordHeaders_(sh);
      const row=sh.getRange(rowNumber,1,1,headers.length).getValues()[0];
      const get=(...names)=>{const i=headerIndex_(headers,names);return i>=0?row[i]:'';};
      const id=String(get('recordId')||'').trim();
      if(!id) return null;
      const jalaliDateCol=headerIndex_(headers,['تاريخ شمسي'])+1;
      const isoDateCol=headerIndex_(headers,['dateISO'])+1;
      let dateValue=get('dateISO','تاريخ شمسي','تاريخ ثبت','تاريخ');
      if(editedRange){
        const c1=editedRange.getColumn(), c2=editedRange.getLastColumn();
        if(jalaliDateCol>0 && c1<=jalaliDateCol && c2>=jalaliDateCol) dateValue=row[jalaliDateCol-1];
        else if(isoDateCol>0 && c1<=isoDateCol && c2>=isoDateCol) dateValue=row[isoDateCol-1];
      }
      const causes=[],weights=[];
      headers.forEach((h,i)=>{
        const m=String(h||'').match(/^وزن\s*:\s*(.+)$/);
        if(m){causes.push(m[1].trim());weights.push(Number(row[i]||0));}
      });
      return {
        id:id,date:normalizeDateISO_(dateValue),
        personCode:String(get('کد اپراتور','کد')||''),personName:String(get('نام اپراتور')||''),
        station:String(get('ايستگاه','ایستگاه','ايستگاه مرتبط','ایستگاه مرتبط')||''),
        machine:String(get('کد دستگاه')||''),part:String(get('قطعه / شبکه','قطعه /شبکه','قطعه')||''),
        product:String(get('نام محصول','مشخصه محصول','محصول')||''),quantity:Number(get('تعداد ضايعات','تعداد ضایعات')||0),
        causes:causes,weights:weights,causeWeightsExplicit:true,notes:String(get('توضيحات','توضیحات')||''),
        owner:String(owner||''),createdBy:String(get('نام کاربري ثبت‌کننده','نام کاربری ثبت‌کننده','ثبت‌کننده','نام کاربري ثبت کننده')||''),
        _deleted:get('deleted')===true || String(get('deleted')).toUpperCase()==='TRUE'
      };
    }

    // Installable onEdit trigger. Updates only the matching recordId and never
    // rewrites another record. Totals and updatedAt are recalculated on both sides.
    function handleWasteSheetEdit_(e){
      if(!e || !e.range) return;
      const sh=e.range.getSheet();
      if(sh.getName()!=='admin') return;
      const firstRow=Math.max(2,e.range.getRow()), lastRow=e.range.getLastRow();
      if(firstRow>lastRow) return;
      const lock=LockService.getScriptLock(); if(!lock.tryLock(20000)) throw new Error('شیت مرکزی مشغول است؛ چند لحظه بعد دوباره بررسی کنید.');
      try{
        ensureAdminFixedHeaders_(sh); ensureAdminOwnerColumnsPresent_(sh);
        const headers=recordHeaders_(sh), idIndex=headerIndex_(headers,['recordId']), ownerIndex=headerIndex_(headers,['نام کاربری مالک','نام کاربري مالک']);
        if(idIndex<0||ownerIndex<0) throw new Error('ستون شناسه یا مالک در شیت admin پیدا نشد.');
        const editedFirst=e.range.getColumn(), editedLast=e.range.getLastColumn();
        if((editedFirst<=idIndex+1&&editedLast>=idIndex+1)||(editedFirst<=ownerIndex+1&&editedLast>=ownerIndex+1)) return;
        for(let r=firstRow;r<=lastRow;r++){
          const owner=String(sh.getRange(r,ownerIndex+1).getValue()||'').trim();
          if(!owner) continue;
          const rec=recordFromEditedSheetRow_(sh,r,owner,true,e.range);
          if(!rec) continue;
          const total=headers.reduce((sum,h,i)=>/^وزن\s*:\s*/.test(String(h))?sum+Number(sh.getRange(r,i+1).getValue()||0):sum,0);
          const totalIndex=headerIndex_(headers,['جمع کل ضايعات (گرم)','جمع کل ضایعات (گرم)']), updatedIndex=headerIndex_(headers,['updatedAt']);
          if(totalIndex>=0) sh.getRange(r,totalIndex+1).setValue(total);
          if(updatedIndex>=0) sh.getRange(r,updatedIndex+1).setNumberFormat('@').setValue(new Date().toISOString());
        }
      } finally {lock.releaseLock();}
    }


    function ensureWasteCreatedAtColumn_(sh){
      const headers=recordHeaders_(sh);
      if(headerIndex_(headers,['createdAt'])<0){const col=sh.getLastColumn()+1;if(sh.getMaxColumns()<col)sh.insertColumnsAfter(sh.getMaxColumns(),col-sh.getMaxColumns());sh.getRange(1,col).setValue('createdAt');}
    }
    function ensureWasteEditSheets_(){
      const ss=ss_();
      function ensure(name,headers){
        let sh=ss.getSheetByName(name);
        if(!sh){sh=ss.insertSheet(name);sh.getRange(1,1,1,headers.length).setValues([headers]);}
        else if(sh.getLastRow()===0)sh.getRange(1,1,1,headers.length).setValues([headers]);
        const existingHeaders=sh.getRange(1,1,1,Math.max(headers.length,sh.getLastColumn())).getValues()[0];
        headers.forEach((header,index)=>{if(!String(existingHeaders[index]||'').trim())sh.getRange(1,index+1).setValue(header);});
        sh.setRightToLeft(true);sh.setFrozenRows(1);sh.getRange(1,1,1,headers.length).setFontWeight('bold').setWrap(true);
        return sh;
      }
      return {requests:ensure(WASTE_EDIT_REQUEST_SHEET,WASTE_EDIT_REQUEST_HEADERS),audit:ensure(WASTE_EDIT_AUDIT_SHEET,WASTE_EDIT_AUDIT_HEADERS)};
    }
    function wasteRecordMeta_(id,owner){
      const sh=recordSheet_('admin',false);if(!sh||sh.getLastRow()<2)return null;
      const headers=recordHeaders_(sh),idCol=headerIndex_(headers,['recordId']),ownerCol=headerIndex_(headers,['نام کاربری مالک','نام کاربري مالک']),createdCol=headerIndex_(headers,['createdAt']),deletedCol=headerIndex_(headers,['deleted']);
      if(idCol<0||ownerCol<0)return null;
      const rows=sh.getRange(2,1,sh.getLastRow()-1,headers.length).getValues();
      for(let i=0;i<rows.length;i++){const r=rows[i];if(String(r[idCol]||'')!==String(id)||String(r[ownerCol]||'')!==String(owner))continue;
        if(deletedCol>=0&&(r[deletedCol]===true||String(r[deletedCol]).toUpperCase()==='TRUE'))return null;
        const raw=createdCol>=0?r[createdCol]:'';const ms=raw instanceof Date?raw.getTime():(raw?Date.parse(raw):NaN);
        return {row:i+2,createdAt:Number.isFinite(ms)?ms:0,createdAtRaw:raw,headers:headers,values:r};
      }return null;
    }
    function appendWasteEditAudit_(e){
      ensureWasteEditSheets_().audit.appendRow([new Date(),String(e.recordId||''),String(e.requestId||''),String(e.username||''),String(e.role||''),String(e.type||''),String(e.description||''),JSON.stringify(e.before||{}),JSON.stringify(e.after||{})]);
    }
    function listWasteEditWorkflow_(session){
      const sheets=ensureWasteEditSheets_(),v=sheets.requests.getDataRange().getValues(),requests=[];
      for(let i=1;i<v.length;i++){const r=v[i];if(!r[0]||(session.role!=='admin'&&String(r[2])!==String(session.username)))continue;
        const iso=x=>x instanceof Date?x.toISOString():String(x||'');
        requests.push({id:String(r[0]),recordId:String(r[1]),username:String(r[2]),displayName:String(r[3]),requestedAt:iso(r[4]),reason:String(r[5]||''),status:String(r[6]||''),reviewer:String(r[7]||''),reviewedAt:iso(r[8]),note:String(r[9]||''),grantUntil:iso(r[10]),consumedAt:iso(r[11])});
      }requests.reverse();const audit=[];
      if(session.role==='admin'){const a=sheets.audit.getDataRange().getValues();for(let i=Math.max(1,a.length-200);i<a.length;i++){const r=a[i];if(r[0])audit.push({at:r[0] instanceof Date?r[0].toISOString():String(r[0]),recordId:String(r[1]||''),requestId:String(r[2]||''),username:String(r[3]||''),role:String(r[4]||''),type:String(r[5]||''),description:String(r[6]||'')});}audit.reverse();}
      return {requests:requests,audit:audit};
    }
    function requestWasteRecordEdit_(session,id,reason){
      if(session.role==='admin')throw new Error('مدیر سامانه نیازی به درخواست ویرایش ندارد.');
      id=String(id||'').trim();reason=String(reason||'').trim();if(!id)throw new Error('شناسه رکورد ارسال نشده است.');
      if(reason.length<8)throw new Error('دلیل درخواست باید حداقل ۸ نویسه باشد.');
      const lock=LockService.getScriptLock();if(!lock.tryLock(15000))throw new Error('سامانه مشغول است؛ دوباره تلاش کنید.');
      try{const meta=wasteRecordMeta_(id,session.username);if(!meta)throw new Error('رکورد پیدا نشد یا متعلق به حساب شما نیست.');
        if(meta.createdAt&&Date.now()-meta.createdAt<3600000)throw new Error('مهلت ویرایش مستقیم یک‌ساعته هنوز تمام نشده است.');
        const sh=ensureWasteEditSheets_().requests,rows=sh.getDataRange().getValues();
        for(let i=1;i<rows.length;i++)if(String(rows[i][1])===id&&String(rows[i][2])===session.username&&String(rows[i][6])==='در انتظار')throw new Error('برای این رکورد درخواست در انتظار بررسی دارید.');
        const requestId=Utilities.getUuid();sh.appendRow([requestId,id,session.username,session.username,new Date(),reason,'در انتظار','','','','','']);
        appendWasteEditAudit_({recordId:id,requestId:requestId,username:session.username,role:session.role,type:'ثبت درخواست ویرایش',description:reason});
        return {id:requestId,status:'در انتظار'};
      }finally{lock.releaseLock();}
    }
    function reviewWasteRecordEdit_(session,requestId,decision,note){
      if(!['تأیید','رد'].includes(String(decision)))throw new Error('تصمیم بررسی معتبر نیست.');
      note=String(note||'').trim();if(decision==='رد'&&note.length<3)throw new Error('برای رد درخواست، علت را وارد کنید.');
      const lock=LockService.getScriptLock();if(!lock.tryLock(15000))throw new Error('سامانه مشغول است؛ دوباره تلاش کنید.');
      try{const sh=ensureWasteEditSheets_().requests,rows=sh.getDataRange().getValues();let row=0,r=null;
        for(let i=1;i<rows.length;i++)if(String(rows[i][0])===String(requestId)){row=i+1;r=rows[i];break;}
        if(!row||!r)throw new Error('درخواست پیدا نشد.');if(String(r[6])!=='در انتظار')throw new Error('این درخواست قبلاً بررسی شده است.');
        const grant=decision==='تأیید'?new Date(Date.now()+30*60000):'';
        sh.getRange(row,7,1,6).setValues([[decision==='تأیید'?'تأیید شد':'رد شد',session.username,new Date(),note,grant,'']]);
        appendWasteEditAudit_({recordId:r[1],requestId:requestId,username:session.username,role:session.role,type:decision==='تأیید'?'تأیید درخواست ویرایش':'رد درخواست ویرایش',description:note});
        return {status:decision==='تأیید'?'تأیید شد':'رد شد'};
      }finally{lock.releaseLock();}
    }
    function approvedWasteEditGrant_(username,id){
      const sh=ensureWasteEditSheets_().requests,rows=sh.getDataRange().getValues();
      for(let i=rows.length-1;i>=1;i--){const r=rows[i],until=r[10] instanceof Date?r[10].getTime():Date.parse(r[10]);
        if(String(r[1])===String(id)&&String(r[2])===String(username)&&String(r[6])==='تأیید شد'&&!r[11]&&Number.isFinite(until)&&until>=Date.now())return {sheet:sh,row:i+1,id:String(r[0])};
      }return null;
    }

    function sync_(session,operations){
      if(!Array.isArray(operations) || operations.length>500) throw new Error('بسته همگام‌سازی نامعتبر است.');
      const lock=LockService.getScriptLock(); lock.waitLock(20000);
      try{
        const central=recordSheet_('admin',true);
        operations.forEach(op=>{
          const owner=String(op.owner||session.username);
          if(owner!==session.username) throw new Error('هر کاربر فقط مجاز به ثبت یا تغییر گزارش‌های خودش است.');
          if(owner.length>80 || !/^[A-Za-z0-9_\u0600-\u06FF-]+(?: [A-Za-z0-9_\u0600-\u06FF-]+)*$/.test(owner)) throw new Error('نام کاربری نامعتبر است.');
          const id=String(op.id || (op.record && op.record.id) || '');
          if(!id) throw new Error('شناسه رکورد ارسال نشده است.');
          if(op.op==='delete'){
            archiveAndDeleteRecord_(owner,id,session.username);
            appendWasteEditAudit_({recordId:id,username:session.username,role:session.role,type:'حذف رکورد',description:'رکورد به بایگانی منتقل شد.'});
          } else if(op.op==='upsert'){
            const rec=op.record; if(!rec || typeof rec!=='object') throw new Error('رکورد نامعتبر است.');
            const existingCreator=recordCreator_(central,id,owner);
            const meta=wasteRecordMeta_(id,owner);
            const beforeSnapshot=meta?{headers:meta.headers,values:meta.values}:{};
            let grant=null;
            if(meta){
              if(session.role!=='admin'){
                const age=meta.createdAt?Date.now()-meta.createdAt:Infinity;
                if(age>=3600000){grant=approvedWasteEditGrant_(session.username,id);if(!grant)throw new Error('مهلت ویرایش یک‌ساعته تمام شده است؛ ابتدا درخواست ویرایش ثبت و از مدیر تأیید دریافت کنید.');}
              }
              rec._serverCreatedAt=meta.createdAtRaw||'';
            }else rec._serverCreatedAt=new Date();
            rec.owner=owner;
            rec.createdBy=existingCreator && existingCreator.found===true?String(existingCreator.value||owner):session.username;
            ensureCauseColumns_(central,Array.isArray(rec.causes)?rec.causes:[]);
            writeAdminAggregateRecord_(owner,rec);
            const afterSnapshot={date:rec.date,personCode:rec.personCode,personName:rec.personName,station:rec.station,machine:rec.machine,part:rec.part,product:rec.product,quantity:rec.quantity,causes:rec.causes,weights:rec.weights,notes:rec.notes};
            if(grant){grant.sheet.getRange(grant.row,12).setValue(new Date());appendWasteEditAudit_({recordId:id,requestId:grant.id,username:session.username,role:session.role,type:'مصرف مجوز ویرایش',description:'ویرایش رکورد پس از تأیید مدیر انجام شد.',before:beforeSnapshot,after:afterSnapshot});}
            else if(meta)appendWasteEditAudit_({recordId:id,username:session.username,role:session.role,type:'ویرایش مستقیم',description:'ویرایش در مهلت یک‌ساعته.',before:beforeSnapshot,after:afterSnapshot});
          } else throw new Error('نوع عملیات نامعتبر است.');
        });
        return {processed:operations.length,storage:'admin'};
      } finally {lock.releaseLock();}
    }
    function listUsers_(){
      return {users:userRows_().map(u=>({username:u.username,role:u.role,active:u.active,permissions:u.permissions}))};
    }
    function createUser_(b){
      const username=String(b.username||'').trim().replace(/[\s\u00A0]+/g,' '), password=String(b.password||''), role=(b.role==='admin'?'admin':'user');
      if(username.length<2 || username.length>40 || !/^[A-Za-z0-9_\u0600-\u06FF-]+(?: [A-Za-z0-9_\u0600-\u06FF-]+)*$/.test(username)) throw new Error('نام کاربري بايد 2 تا 40 نويسه باشد؛ حروف فارسي و فاصله مجاز است.');
      if(role==='admin' ? password.length<8 : !/^\d{4}$/.test(password)) throw new Error(role==='admin'?'رمز مدير بايد حداقل 8 نويسه باشد.':'رمز کاربر بايد دقيقاً 4 رقم باشد.');
      if(userRows_().some(u=>u.username.toLowerCase()===username.toLowerCase())) throw new Error('اين نام کاربري قبلاً ثبت شده است.');
      const salt=Utilities.getUuid();
      users_().appendRow([username,salt,passwordHash_(password,salt),role,true,new Date(),JSON.stringify(role==='admin'?['entry','records','reports','master']:[]),1]);
      return {created:true,storage:'admin'};
    }

    function updateUser_(b, session){
      const oldUsername=String(b.username||'').trim();
      const newUsername=String(b.newUsername||'').trim().replace(/[\s\u00A0]+/g,' ');
      const role=b.role==='admin'?'admin':'user';
      const password=String(b.password||'');
      const u=userRows_().find(x=>x.username===oldUsername);
      if(!u) throw new Error('کاربر پيدا نشد.');
      if(newUsername.length<2 || newUsername.length>40 || !/^[A-Za-z0-9_\u0600-\u06FF-]+(?: [A-Za-z0-9_\u0600-\u06FF-]+)*$/.test(newUsername)) throw new Error('نام کاربري بايد 2 تا 40 نويسه باشد؛ حروف فارسي و فاصله مجاز است.');
      if(userRows_().some(x=>x.username.toLowerCase()===newUsername.toLowerCase() && x.username!==oldUsername)) throw new Error('اين نام کاربري قبلاً ثبت شده است.');
      if(password && (role==='admin'?password.length<8:!/^\d{4}$/.test(password))) throw new Error(role==='admin'?'رمز مدير بايد حداقل 8 نويسه باشد.':'رمز کاربر بايد دقيقاً 4 رقم باشد.');
      if(oldUsername===session.username && role!=='admin') throw new Error('امکان تغيير نقش حساب مديرِ واردشده به کاربر وجود ندارد.');
      if(oldUsername===session.username && newUsername!==oldUsername) throw new Error('براي جلوگيري از قطع نشست مدير، نام کاربري حسابي که اکنون با آن وارد شده‌ايد قابل تغيير نيست.');
      const permissions=role==='admin'?['entry','records','reports','master']:(Array.isArray(b.permissions)?Array.from(new Set(b.permissions.filter(x=>['entry','records','reports','master'].includes(x)))):u.permissions);
      // Empty permissions are valid: a regular user may remain without any page until the administrator grants access.
      const ss=ss_();
      if(newUsername!==oldUsername){
        const central=ss.getSheetByName('admin');
        if(central && central.getLastRow()>1){
          const ch=recordHeaders_(central), ownerCol=headerIndex_(ch,['نام کاربری مالک','نام کاربري مالک']), creatorCol=headerIndex_(ch,['نام کاربری ثبت‌کننده','نام کاربري ثبت‌کننده','ثبت‌کننده','ثبت کننده']);
          if(ownerCol>=0){const rg=central.getRange(2,ownerCol+1,central.getLastRow()-1,1), vs=rg.getValues();let changed=false;vs.forEach(r=>{if(String(r[0])===oldUsername){r[0]=newUsername;changed=true;}});if(changed)rg.setValues(vs);}
          if(creatorCol>=0){const rg=central.getRange(2,creatorCol+1,central.getLastRow()-1,1), vs=rg.getValues();let changed=false;vs.forEach(r=>{if(String(r[0])===oldUsername){r[0]=newUsername;changed=true;}});if(changed)rg.setValues(vs);}
        }
        const archive=ss.getSheetByName(ARCHIVE_SHEET);
        if(archive && archive.getLastRow()>1){
          const headers=archiveHeaders_(archive), ownerCol=headers.indexOf('owner')+1;
          if(ownerCol>0){
            const values=archive.getRange(2,ownerCol,archive.getLastRow()-1,1).getValues();
            let changed=false; values.forEach(r=>{if(String(r[0])===oldUsername){r[0]=newUsername;changed=true;}});
            if(changed) archive.getRange(2,ownerCol,values.length,1).setValues(values);
          }
        }
      }
      const sh=users_();
      sh.getRange(u.row,1).setValue(newUsername);
      sh.getRange(u.row,4).setValue(role);
      sh.getRange(u.row,7).setValue(JSON.stringify(permissions));
      if(password){const salt=Utilities.getUuid();sh.getRange(u.row,2,1,2).setValues([[salt,passwordHash_(password,salt)]]);}
      bumpUserAuthVersion_(u.row);
      return {updated:true,username:newUsername,role:role,permissions:permissions};
    }

    function setUserPermissions_(b){
      const u=userRows_().find(x=>x.username===String(b.username||''));
      if(!u) throw new Error('کاربر پيدا نشد.');
      if(u.role==='admin') throw new Error('مدير هميشه دسترسي کامل دارد.');
      const allowed=['entry','records','reports','master'];
      const permissions=Array.isArray(b.permissions)?Array.from(new Set(b.permissions.filter(x=>allowed.indexOf(x)>=0))):[];
      // An empty array intentionally revokes every page permission.
      users_().getRange(u.row,7).setValue(JSON.stringify(permissions));
      bumpUserAuthVersion_(u.row);
      return {updated:true,permissions:permissions};
    }
    function setUserActive_(b){
      const u=userRows_().find(x=>x.username===String(b.username||''));
      if(!u) throw new Error('کاربر پيدا نشد.');
      if(u.username===Session.getActiveUser().getEmail()) throw new Error('امکان غيرفعال‌سازي حساب جاري وجود ندارد.');
      users_().getRange(u.row,5).setValue(!!b.active);
      bumpUserAuthVersion_(u.row);
      return {updated:true};
    }
    function resetPassword_(b){
      const password=String(b.password||'');
      const u=userRows_().find(x=>x.username===String(b.username||''));
      if(!u) throw new Error('کاربر پيدا نشد.');
      if(u.role==='admin' ? password.length<8 : !/^\d{4}$/.test(password)) throw new Error(u.role==='admin'?'رمز مدير بايد حداقل 8 نويسه باشد.':'رمز کاربر بايد دقيقاً 4 رقم باشد.');
      const salt=Utilities.getUuid();
      users_().getRange(u.row,2,1,2).setValues([[salt,passwordHash_(password,salt)]]);
      bumpUserAuthVersion_(u.row);
      return {updated:true};
    }



    /**
     * اجراي يک‌باره پس از انتشار نسخه جديد: افزودن ستون «رديف» و هم‌ترازکردن
     * ترتيب ستون‌هاي قابل‌مشاهده با جدول ريز سوابق، بدون حذف يا جابه‌جايي داده‌ها.
     */
    function fixAllRecordSheetRowColumns(){
      // Row numbers are display-only. This safety build deliberately does not
      // reorder columns, clear sheets, or rewrite archive contents.
      return 'هيچ تغييري انجام نشد؛ شماره رديف و جايگاه رکوردها با recordId مديريت مي‌شود.';
    }

    /**
     * اجراي يک‌باره از محيط Apps Script براي استانداردسازي مستقل شيت Deleted_Archive.
     * فقط ترتيب/نام سرستون‌ها را اصلاح مي‌کند؛ داده‌هاي رديف‌ها را بر اساس نام ستون نگه مي‌دارد.
     */
    function fixDeletedArchiveColumnOrder(){
      const result=normalizeArchiveSchema_();
      SpreadsheetApp.flush();
      return result;
    }


    /**
     * اجراي يک‌باره براي يکسان‌سازي تاريخ تمام رکوردهاي موجود در Deleted_Archive.
     * فقط ستون «تاريخ شمسي» را تغيير مي‌دهد؛ ساير ستون‌ها دست‌نخورده مي‌مانند.
     */
    function fixDeletedArchiveDateFormat(){
      const sh=archiveSheet_();
      const headers=archiveHeaders_(sh);
      const dateIndex=headerIndex_(headers,['تاريخ شمسي','تاریخ شمسی']);
      const isoIndex=headerIndex_(headers,['dateISO']);
      if(dateIndex<0) throw new Error('ستون تاریخ شمسی در Deleted_Archive پیدا نشد. سرستون‌های موجود: '+headers.join(' | '));
      if(isoIndex<0) throw new Error('ستون dateISO در Deleted_Archive پیدا نشد؛ برای جلوگیری از تبدیل اشتباه، تاریخ‌ها تغییر نکردند.');
      const lastRow=sh.getLastRow();
      if(lastRow<2) return 'رکوردی برای اصلاح تاریخ وجود ندارد.';

      const count=lastRow-1;
      // Read the canonical ISO column as displayed text. This avoids treating
      // a date-formatted cell as a JavaScript Date in the spreadsheet locale.
      const isoTexts=sh.getRange(2,isoIndex+1,count,1).getDisplayValues();
      const dateRange=sh.getRange(2,dateIndex+1,count,1);
      const oldValues=dateRange.getDisplayValues();
      let repaired=0, skipped=0, unchanged=0;
      for(let i=0;i<count;i++){
        const iso=String(isoTexts[i][0]||'').trim();
        const m=iso.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
        if(!m){ skipped++; continue; }
        const year=Number(m[1]), month=Number(m[2]), day=Number(m[3]);
        if(year<1700 || month<1 || month>12 || day<1 || day>31){ skipped++; continue; }
        const canonicalISO=String(year).padStart(4,'0')+'-'+String(month).padStart(2,'0')+'-'+String(day).padStart(2,'0');
        const jalali=jalaliDate_(canonicalISO);
        if(!/^1[2-6]\d{2}\/\d{2}\/\d{2}$/.test(jalali)){ skipped++; continue; }
        if(String(oldValues[i][0]||'')===jalali){ unchanged++; continue; }
        const cell=sh.getRange(i+2,dateIndex+1);
        // Always store the Jalali display value as literal text. Do not use a
        // formula here: locale/date parsing can turn 1405/09/03 into year 0784.
        cell.setNumberFormat('@');
        cell.setValue("'"+jalali);
        SpreadsheetApp.flush();
        const verified=cell.getDisplayValue();
        if(verified!==jalali)
          throw new Error('اصلاح تاریخ شمسی در ردیف '+(i+2)+' تأیید نشد؛ مقدار ISO: '+canonicalISO+'؛ مقدار ثبت‌شده: '+verified);
        repaired++;
      }
      SpreadsheetApp.flush();
      return 'اصلاح ستون تاریخ شمسی آرشیو انجام شد. اصلاح‌شده: '+repaired+'، از قبل صحیح: '+unchanged+'، بدون dateISO معتبر و دست‌نخورده: '+skipped+'.';
    }


    /**
     * اصلاح ايمن و محدود ستون «رديف» فقط در شيت admin.
     * هيچ ستوني جابه‌جا، پاک يا بازسازي نمي‌شود؛ فقط ستون خالي A تکميل مي‌شود.
     */
    function fixAdminRowColumnOnly(){
      const ss = ss_();
      const sh = ss.getSheetByName('admin');
      if (!sh) throw new Error('شيت admin پيدا نشد.');
      const lastRow = sh.getLastRow();
      const lastCol = sh.getLastColumn();
      if (lastCol < 2) throw new Error('ساختار شيت با انتظار مطابقت ندارد؛ هيچ تغييري انجام نشد.');
      const headers = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(v => String(v).trim());
      const aHeader = headers[0];
      const bHeader = headers[1];
      if (aHeader && aHeader !== 'رديف')
        throw new Error('ستون A خالي نيست و عنوان آن «رديف» نيست؛ براي جلوگيري از آسيب به داده‌ها تغييري انجام نشد.');
      if (bHeader !== 'تاريخ شمسي')
        throw new Error('عنوان ستون B «تاريخ شمسي» نيست؛ براي جلوگيري از جابه‌جايي اطلاعات تغييري انجام نشد.');
      sh.getRange(1, 1).setValue('رديف');
      if (lastRow >= 2) {
        const data = sh.getRange(2, 2, lastRow - 1, lastCol - 1).getDisplayValues();
        let n = 0;
        const numbers = data.map(row => {
          const hasData = row.some(value => String(value).trim() !== '');
          return [hasData ? ++n : ''];
        });
        sh.getRange(2, 1, numbers.length, 1).setNumberFormat('0').setValues(numbers);
      }
      sh.setFrozenRows(1);
      SpreadsheetApp.flush();
      return 'ستون «رديف» فقط در ستون A شيت admin تکميل شد؛ ساير ستون‌ها و داده‌ها تغيير نکردند.';
    }

    // اجراي يک‌باره و امن براي قرار دادن ستون‌هاي هويتي بلافاصله بعد از توضيحات.
    // رکوردها فقط با تطبيق recordId در شيت‌هاي کاربران شناسايي مي‌شوند؛ وزن‌ها و
    // ساير ستون‌ها دست‌نخورده مي‌مانند و ثبت‌کننده نامشخص خالي باقي مي‌ماند.
    function repairAdminIdentityColumns(){
      const sh=ss_().getSheetByName('admin');
      if(!sh) throw new Error('شيت admin پيدا نشد.');
      const headers=ensureAdminOwnerColumnsPresent_(sh);
      const idCol=headerIndex_(headers,['recordId']);
      const ownerCol=headerIndex_(headers,['نام کاربری مالک','نام کاربري مالک']);
      const creatorCol=headerIndex_(headers,['نام کاربری ثبت‌کننده','نام کاربري ثبت‌کننده','ثبت‌کننده','ثبت کننده']);
      if(idCol<0 || ownerCol<0 || creatorCol<0) throw new Error('ستون‌های شناسه، مالک یا ثبت‌کننده در admin کامل نیستند.');
      if(sh.getLastRow()<2) return 'شیت admin رکوردی ندارد.';
      const values=sh.getRange(2,1,sh.getLastRow()-1,headers.length).getValues();
      const lookup={};
      userRows_().filter(u=>u.role!=='admin').forEach(u=>{
        const userSheet=ss_().getSheetByName(safeSheetName_(u.username));
        if(!userSheet || userSheet.getLastRow()<2) return;
        const uh=recordHeaders_(userSheet), uid=headerIndex_(uh,['recordId']);
        const uc=headerIndex_(uh,['ثبت‌کننده','نام کاربری ثبت‌کننده','نام کاربري ثبت‌کننده']);
        if(uid<0) return;
        const ur=userSheet.getRange(2,1,userSheet.getLastRow()-1,uh.length).getValues();
        ur.forEach(r=>{
          const id=String(r[uid]||''); if(!id) return;
          if(!lookup[id]) lookup[id]={owner:u.username,creator:uc>=0?String(r[uc]||''):''};
          else lookup[id]={owner:'',creator:''}; // Ambiguous duplicate IDs are not assigned.
        });
      });
      let owners=0, creators=0;
      const ownerValues=values.map(row=>[String(row[ownerCol]||'')]);
      const creatorValues=values.map(row=>[String(row[creatorCol]||'')]);
      values.forEach((row,i)=>{
        const match=lookup[String(row[idCol]||'')];
        if(!match || !match.owner) return;
        if(!ownerValues[i][0]){ownerValues[i][0]=match.owner;owners++;}
        if(!creatorValues[i][0] && match.creator){creatorValues[i][0]=match.creator;creators++;}
      });
      // Write only the two identity columns. All record and weight cells remain untouched.
      sh.getRange(2,ownerCol+1,ownerValues.length,1).setValues(ownerValues);
      sh.getRange(2,creatorCol+1,creatorValues.length,1).setValues(creatorValues);
      SpreadsheetApp.flush();
      return 'اصلاح ستون‌های هویتی انجام شد. مالک‌های تکمیل‌شده: '+owners+'؛ ثبت‌کننده‌های تکمیل‌شده: '+creators+'؛ سایر ستون‌ها تغییر نکردند.';
    }

    // اين تابع را يک‌بار پس از استقرار نسخه جديد، از فهرست توابع Apps Script اجرا کنيد.
    function backfillAdminAggregate(){ return backfillAdminAggregate_(); }
