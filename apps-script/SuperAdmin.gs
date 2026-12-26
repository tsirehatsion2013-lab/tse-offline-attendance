/**
 * TSE Smart Attendance — additive Super Admin module.
 * Install as a separate Apps Script .gs file. Does not replace existing attendance functions.
 * Bootstrap once by running setupTseSuperAdmin(username, password) from the Apps Script editor.
 */
var TSE_SA_ADMIN_SHEET = 'TSE_Admins';
var TSE_SA_AUDIT_SHEET = 'TSE_Activity_Log';
var TSE_SA_SYSTEM_SHEET = 'TSE_System_Control';
// Sessions remain valid until the user explicitly logs out or the account is disabled.
var TSE_SA_SESSION_PREFIX = 'TSE_SA_SESSION_';
var TSE_SA_PROGRAMS = [
  {program:'መዝሙር ጥናት', subprograms:['ዝማሬ','ወረብ']},
  {program:'ጸሎት መርሐ ግብር', subprograms:['መደበኛ ጸሎት']},
  {program:'የትምህርት መርሐ ግብር', subprograms:Array.from({length:12},function(_,i){return (i+1)+'ኛ ክፍል';})},
  {program:'ሌላ መርሐ ግብር', subprograms:['መደበኛ']}
];

function setupTseSuperAdminFromPrompt() {
  var ui = SpreadsheetApp.getUi();
  var u = ui.prompt('TSE Super Admin setup', 'Enter the one Super Admin username:', ui.ButtonSet.OK_CANCEL);
  if (u.getSelectedButton() !== ui.Button.OK) return 'Cancelled';
  var p = ui.prompt('TSE Super Admin setup', 'Enter a strong password (12+ characters):', ui.ButtonSet.OK_CANCEL);
  if (p.getSelectedButton() !== ui.Button.OK) return 'Cancelled';
  var result = setupTseSuperAdmin(u.getResponseText(), p.getResponseText());
  return result;
}

function setupTseSuperAdmin(username, password) {
  username = String(username || '').trim();
  password = String(password || '');
  if (!/^[A-Za-z0-9._-]{4,40}$/.test(username) || password.length < 12) {
    throw new Error('Username must be 4–40 characters; password must be at least 12 characters.');
  }
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty('TSE_SA_USERNAME')) throw new Error('Super Admin is already initialized.');
  var salt = Utilities.getUuid() + Utilities.getUuid();
  props.setProperties({TSE_SA_USERNAME:username,TSE_SA_SALT:salt,TSE_SA_HASH:tseSaHash_(password,salt)});
  tseSaEnsureSheets_();
  tseSaAudit_('SYSTEM','Super Admin initialized','', 'SUCCESS');
  return 'Super Admin initialized. Remove the password from the function call history and do not share it.';
}

function tseSaHash_(password, salt) {
  var value = salt + String(password);
  for (var i=0; i<1200; i++) {
    var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, value, Utilities.Charset.UTF_8);
    value = Utilities.base64Encode(bytes);
  }
  return value;
}

function tseSaEnsureSheets_() {
  var ss = getSS();
  var admins = ss.getSheetByName(TSE_SA_ADMIN_SHEET) || ss.insertSheet(TSE_SA_ADMIN_SHEET);
  if (admins.getLastRow() === 0) admins.appendRow(['ID','Full Name','Username','Password Salt','Password Hash','Phone','Status','Assignments JSON','Created At','Last Login']);
  var audit = ss.getSheetByName(TSE_SA_AUDIT_SHEET) || ss.insertSheet(TSE_SA_AUDIT_SHEET);
  if (audit.getLastRow() === 0) audit.appendRow(['Timestamp','Actor','Action','Target','Details','Outcome','Reason']);
  var control = ss.getSheetByName(TSE_SA_SYSTEM_SHEET) || ss.insertSheet(TSE_SA_SYSTEM_SHEET);
  if (control.getLastRow() === 0) {
    control.appendRow(['Status','Reason','Changed At','Changed By']);
    control.appendRow(['OPEN','Initial system state',new Date(),'SYSTEM']);
  }
  [admins,audit,control].forEach(function(s){ s.setFrozenRows(1); });
  return {admins:admins,audit:audit,control:control};
}

function tseSaAudit_(actor, action, target, outcome, details, reason) {
  var sheets = tseSaEnsureSheets_();
  sheets.audit.appendRow([new Date(),String(actor||'SYSTEM'),String(action||''),String(target||''),String(details||''),String(outcome||'SUCCESS'),String(reason||'')]);
}

function tseSaFindSession_(token) {
  if (!token || String(token).length > 200) return null;
  var raw = PropertiesService.getScriptProperties().getProperty(TSE_SA_SESSION_PREFIX+token);
  if (!raw) return null;
  try { return JSON.parse(raw); } catch (e) { return null; }
}

function tseSaRequire_(body, superOnly) {
  var session = tseSaFindSession_(String(body.token||''));
  if (!session) throw new Error('SESSION_EXPIRED');
  if (superOnly && session.role !== 'SUPER_ADMIN') throw new Error('SUPER_ADMIN_REQUIRED');
  if (session.role === 'ADMIN') {
    var sh = getSS().getSheetByName(TSE_SA_ADMIN_SHEET);
    var row = tseSaAdminRowById_(sh,session.id);
    if (!row || String(row[6]) !== 'ACTIVE') throw new Error('ACCOUNT_DISABLED');
  }
  return session;
}

function tseSaAdminRowById_(sheet, id) {
  if (!sheet || sheet.getLastRow()<2) return null;
  var rows=sheet.getRange(2,1,sheet.getLastRow()-1,10).getValues();
  for (var i=0;i<rows.length;i++) if (String(rows[i][0])===String(id)) return rows[i];
  return null;
}

function tseSaAssignments_(value) {
  var input = Array.isArray(value) ? value : [];
  var valid=[];
  input.forEach(function(item){
    if (!item || typeof item.program!=='string' || !Array.isArray(item.subprograms)) return;
    var def=TSE_SA_PROGRAMS.filter(function(x){return x.program===item.program;})[0];
    if (!def) return;
    var subs=item.subprograms.filter(function(s){return def.subprograms.indexOf(s)!==-1;});
    if (subs.length) valid.push({program:def.program,subprograms:Array.from(new Set(subs))});
  });
  return valid;
}

function tseSaScopeAllows_(session, program, subprogram) {
  if (session.role==='SUPER_ADMIN') return true;
  return (session.assignments||[]).some(function(a){return a.program===program && a.subprograms.indexOf(subprogram)!==-1;});
}

function tseSaLogin_(body) {
  var username=String(body.username||'').trim(), password=String(body.password||'');
  var props=PropertiesService.getScriptProperties();
  var superName=props.getProperty('TSE_SA_USERNAME');
  var session=null;
  if (superName && username===superName && tseSaHash_(password,props.getProperty('TSE_SA_SALT')||'')===props.getProperty('TSE_SA_HASH')) {
    session={id:'SUPER_ADMIN',name:'Super Admin',username:superName,role:'SUPER_ADMIN',assignments:[]};
  } else {
    var sh=getSS().getSheetByName(TSE_SA_ADMIN_SHEET);
    if (sh && sh.getLastRow()>1) {
      var rows=sh.getRange(2,1,sh.getLastRow()-1,10).getValues();
      for (var i=0;i<rows.length;i++) {
        var r=rows[i];
        if (String(r[2])===username && String(r[6])==='ACTIVE' && tseSaHash_(password,String(r[3]))===String(r[4])) {
          session={id:String(r[0]),name:String(r[1]),username:username,role:'ADMIN',assignments:JSON.parse(String(r[7]||'[]'))};
          sh.getRange(i+2,10).setValue(new Date());
          break;
        }
      }
    }
  }
  if (!session) { tseSaAudit_(username,'LOGIN','', 'FAILED','','Invalid credentials or disabled account'); return {success:false,message:'Invalid username or password'}; }
  var token=Utilities.getUuid()+Utilities.getUuid();
  PropertiesService.getScriptProperties().setProperty(TSE_SA_SESSION_PREFIX+token,JSON.stringify(session));
  tseSaAudit_(session.username,'LOGIN','', 'SUCCESS');
  return {success:true,token:token,profile:{name:session.name,username:session.username,role:session.role,assignments:session.assignments}};
}

function tseSaHandle_(body) {
  var action=String(body.action||'');
  if (action==='sa_login') return tseSaLogin_(body);
  if (action==='sa_logout') {
    var s=tseSaRequire_(body,false); PropertiesService.getScriptProperties().deleteProperty(TSE_SA_SESSION_PREFIX+String(body.token));
    tseSaAudit_(s.username,'LOGOUT','','SUCCESS'); return {success:true};
  }
  var session=tseSaRequire_(body, ['sa_admin_list','sa_admin_create','sa_admin_update','sa_system_state','sa_system_toggle','sa_activity_log','sa_records','sa_export_log'].indexOf(action)!==-1 && sessionIsSuperOnly_(action));
  var sheets=tseSaEnsureSheets_();
  if (action==='sa_admin_list') {
    var data=[]; if(sheets.admins.getLastRow()>1) sheets.admins.getRange(2,1,sheets.admins.getLastRow()-1,10).getValues().forEach(function(r){data.push({id:r[0],name:r[1],username:r[2],phone:r[5],status:r[6],assignments:JSON.parse(String(r[7]||'[]')),createdAt:r[8],lastLogin:r[9]});});
    return {success:true,admins:data};
  }
  if (action==='sa_admin_create') {
    var name=String(body.name||'').trim(), user=String(body.username||'').trim(), pass=String(body.password||''), phone=String(body.phone||'').trim(), assignments=tseSaAssignments_(body.assignments);
    if(name.length<2||name.length>100||!/^[A-Za-z0-9._-]{4,40}$/.test(user)||pass.length<12||!assignments.length) throw new Error('Name, unique username, 12+ character password and program assignments are required.');
    var existing=sheets.admins.getLastRow()>1?sheets.admins.getRange(2,3,sheets.admins.getLastRow()-1,1).getDisplayValues().flat():[];
    if(existing.indexOf(user)!==-1) throw new Error('USERNAME_EXISTS');
    var salt=Utilities.getUuid()+Utilities.getUuid(), id=Utilities.getUuid();
    sheets.admins.appendRow([id,name,user,salt,tseSaHash_(pass,salt),phone,'ACTIVE',JSON.stringify(assignments),new Date(),'']);
    tseSaAudit_(session.username,'ADMIN_CREATED',user,'SUCCESS',JSON.stringify(assignments)); return {success:true,id:id};
  }
  if (action==='sa_admin_update') {
    var rowIndex=-1, all=sheets.admins.getLastRow()>1?sheets.admins.getRange(2,1,sheets.admins.getLastRow()-1,10).getValues():[];
    for(var j=0;j<all.length;j++) if(String(all[j][0])===String(body.id)) rowIndex=j+2;
    if(rowIndex<0) throw new Error('ADMIN_NOT_FOUND');
    var old=all[rowIndex-2], newName=String(body.name||old[1]).trim(), newPhone=String(body.phone===undefined?old[5]:body.phone).trim(), newStatus=String(body.status||old[6]);
    if(['ACTIVE','DISABLED'].indexOf(newStatus)<0||newName.length<2) throw new Error('INVALID_ADMIN_DATA');
    var newAssignments=tseSaAssignments_(body.assignments===undefined?JSON.parse(String(old[7]||'[]')):body.assignments);
    if(!newAssignments.length) throw new Error('At least one valid assignment is required.');
    sheets.admins.getRange(rowIndex,2).setValue(newName); sheets.admins.getRange(rowIndex,6).setValue(newPhone); sheets.admins.getRange(rowIndex,7).setValue(newStatus); sheets.admins.getRange(rowIndex,8).setValue(JSON.stringify(newAssignments));
    if(body.password) {var np=String(body.password);if(np.length<12)throw new Error('Password must be at least 12 characters.');var ns=Utilities.getUuid()+Utilities.getUuid();sheets.admins.getRange(rowIndex,4,1,2).setValues([[ns,tseSaHash_(np,ns)]]);}
    tseSaAudit_(session.username,'ADMIN_UPDATED',String(old[2]),'SUCCESS',JSON.stringify({status:newStatus,assignments:newAssignments})); return {success:true};
  }
  if (action==='sa_system_state') return tseSaSystemState_();
  if (action==='sa_system_toggle') {
    var current=tseSaSystemState_(), desired=String(body.status||''), reason=String(body.reason||'').trim(), confirm=body.confirm===true;
    if(['OPEN','CLOSED'].indexOf(desired)<0||desired===current.status||reason.length<5||!confirm) throw new Error('A valid reason and second confirmation are required.');
    var ctl=sheets.control; if(ctl.getLastRow()<2) ctl.appendRow([desired,reason,new Date(),session.username]); else ctl.getRange(2,1,1,4).setValues([[desired,reason,new Date(),session.username]]);
    tseSaAudit_(session.username,'SYSTEM_'+desired,'','SUCCESS','',reason); return {success:true,status:desired};
  }
  if (action==='sa_export_log') { tseSaAudit_(session.username,'EXPORT',String(body.format||'CSV'),'SUCCESS',String(body.record_count||0)+' records'); return {success:true}; }
  if (action==='sa_activity_log') {
    var logs=[], al=sheets.audit.getLastRow(); if(al>1) sheets.audit.getRange(2,1,al-1,7).getValues().slice(-500).reverse().forEach(function(r){logs.push({timestamp:r[0],actor:r[1],action:r[2],target:r[3],details:r[4],outcome:r[5],reason:r[6]});}); return {success:true,logs:logs};
  }
  if (action==='sa_records') {
    var sh=getSS().getSheetByName(RECORD_SHEET); if(!sh) return {success:true,records:[]};
    var rows=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,22).getDisplayValues():[], out=[];
    rows.forEach(function(r){if(!r[0])return;var pg=getProgramFromRow(r),sub=getSubprogramFromRow(r);if(!tseSaScopeAllows_(session,pg,sub))return;
      var dt=attendanceGregorianIsoDate(r[2]),from=String(body.date_from||''),to=String(body.date_to||''),q=String(body.q||'').toLowerCase();
      if(from&&dt<from||to&&dt>to)return;if(body.program&&body.program!=='all'&&pg!==body.program)return;if(body.subprogram&&body.subprogram!=='all'&&sub!==body.subprogram)return;
      if(body.admin&&String(r[19]||'')!==String(body.admin))return;if(q&&String(r[0]+' '+r[1]).toLowerCase().indexOf(q)<0)return;
      out.push({id:r[0],name:r[1],date:r[2],time:r[3],ethDate:r[4],program:pg,subprogram:sub,admin:r[19]||'',adminId:r[20]||'',recordedAt:r[21]||''});});
    return {success:true,records:out,count:out.length};
  }
  if (action==='sa_attendance_save') {
    if(session.role!=='SUPER_ADMIN'&&session.role!=='ADMIN')throw new Error('ACCESS_DENIED');
    var state=tseSaSystemState_();if(state.status!=='OPEN')throw new Error('SYSTEM_CLOSED');
    var mid=String(body.member_id||'').trim(), program=String(body.program||''), sub=String(body.subprogram||'');
    if(!/^\d{1,20}$/.test(mid)||!isValidProgramSubprogram(program,sub)||!tseSaScopeAllows_(session,program,sub))throw new Error('INVALID_OR_UNASSIGNED_PROGRAM');
    var ms=getSS().getSheetByName(MEMBERS_SHEET), mrows=ms.getLastRow()>1?ms.getRange(2,1,ms.getLastRow()-1,2).getDisplayValues():[], member=null;
    for(var k=0;k<mrows.length;k++)if(String(mrows[k][0]).trim()===mid){member=mrows[k];break;}
    if(!member)throw new Error('MEMBER_NOT_FOUND');
    var now=new Date(), date=Utilities.formatDate(now,'Africa/Addis_Ababa','yyyy-MM-dd'), time=Utilities.formatDate(now,'Africa/Addis_Ababa','HH:mm:ss');
    var saved=saveRecord({id:mid,name:member[1],date:date,time:time,ethDate:getEthiopianDate(date),ethTime:time,eventId:'SA-'+Utilities.getUuid(),program:program,subprogram:sub,deviceModel:'TSE Admin Console',operatorName:session.name,operatorUserId:session.id,operatorDateTime:Utilities.formatDate(now,'Africa/Addis_Ababa','yyyy-MM-dd HH:mm:ss')});
    if(!saved.success)throw new Error(saved.message||'ATTENDANCE_SAVE_FAILED');
    tseSaAudit_(session.username,'ATTENDANCE_ADDED',mid,'SUCCESS',program+' / '+sub+'; record_count=1');return {success:true,record:{id:mid,name:member[1],program:program,subprogram:sub,date:date,time:time}};
  }
  throw new Error('UNKNOWN_SUPER_ADMIN_ACTION');
}

function sessionIsSuperOnly_(action) { return ['sa_admin_list','sa_admin_create','sa_admin_update','sa_system_state','sa_system_toggle','sa_activity_log','sa_export_log'].indexOf(action)!==-1; }
function tseSaSystemState_() {
  var sh=getSS().getSheetByName(TSE_SA_SYSTEM_SHEET); if(!sh||sh.getLastRow()<2)return {status:'OPEN',reason:'',changedAt:null,changedBy:'SYSTEM'};
  var r=sh.getRange(2,1,1,4).getValues()[0];return {status:String(r[0]||'OPEN'),reason:String(r[1]||''),changedAt:r[2],changedBy:String(r[3]||'')};
}

function tseSaDoPost_(body) {
  try { return output(tseSaHandle_(body)); }
  catch(e) { return output({success:false,message:String(e && e.message || 'Request failed')}); }
}