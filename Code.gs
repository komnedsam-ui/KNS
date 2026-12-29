/**
 * KNS · Коммерческая недвижимость — серверная часть (Apps Script)
 * Файл: Code.gs
 *
 * Развёртывание:
 *  1. script.google.com → Новый проект → вставить этот файл → Сохранить.
 *  2. В свойствах скрипта задать: GITHUB_TOKEN (модели GitHub, gpt-4o-mini),
 *     TG_TOKEN + TG_CHAT (Telegram), MAX_TOKEN + MAX_CHAT (MAX),
 *     NOTIFY_EMAIL (почта для уведомлений с сайта, опционально),
 *     DRIVE_FOLDER_ID (папка Диска для фото, опционально), SHEET_ID (опционально).
 *  3. Развернуть как веб-приложение: доступ «все», исполнение — от моего имени.
 *  4. URL вида .../exec вписать в Настройки CRM и в localStorage kns_site_api сайта.
 *
 * Привязка к таблице: если скрипт НЕ привязан к таблице, укажите SHEET_ID.
 * Листы создаются автоматически при первом запросе.
 */

var SH_USERS='users', SH_OBJECTS='objects', SH_APPS='apps', SH_OWNERS='owners',
    SH_FEEDBACK='feedback', SH_AUDIT='audit', SH_SETTINGS='settings',
    SH_SHOWINGS='showings', SH_TEAM='team';

var USERS_HEADERS=['login','pass','name','role','city','blocked','phone','maxId'];
var SHOWINGS_HEADERS=['id','date','objectId','objectTitle','clientId','clientName','manager','result','comment','owner'];
var TEAM_HEADERS=['name','role','phone','whatsapp','photo','sort'];
var OBJECTS_HEADERS=['id','type','city','district','street','house','area','price','power','suits','free','ownerName','ownerPhone','status','updated'];
var APPS_HEADERS=['ts','name','company','phone','email','req','channel','source','status'];
var OWNERS_HEADERS=['ts','name','phone','city','req','source','status'];
var FB_HEADERS=['ts','name','contact','msg','source','status'];
var AUDIT_HEADERS=['ts','user','action','details'];
var SETTINGS_HEADERS=['key','value'];
var SH_CLIENTS='clients';
var CLIENTS_HEADERS=['id','client','company','city','phone','email','tg','notes','owner'];

/* ---------- служебное ---------- */

function ss_(){
  var id=PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  return id?SpreadsheetApp.openById(id):SpreadsheetApp.getActiveSpreadsheet();
}
function sheet_(name,headers){
  var ss=ss_(),sh=ss.getSheetByName(name);
  if(!sh){
    sh=ss.insertSheet(name);
    sh.appendRow(headers);
    sh.getRange(1,1,1,headers.length).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}
function readAll_(name,headers){
  var sh=sheet_(name,headers),last=sh.getLastRow();
  if(last<2)return [];
  var vals=sh.getRange(2,1,last-1,headers.length).getValues(),out=[];
  for(var i=0;i<vals.length;i++){
    var row={},empty=true;
    for(var j=0;j<headers.length;j++){
      var v=vals[i][j];
      if(v!==''&&v!==null)empty=false;
      row[headers[j]]=v instanceof Date?Utilities.formatDate(v,'GMT+3','dd.MM.yyyy HH:mm'):v;
    }
    if(!empty)out.push(row);
  }
  return out;
}
function appendRow_(name,headers,vals){
  sheet_(name,headers).appendRow(vals);
}
function num_(v){v=String(v==null?'':v).replace(/\s/g,'').replace(',','.');var n=parseFloat(v);return isNaN(n)?0:n}

function ensureHeaders_(name,headers){
  var sh=sheet_(name,headers),first=sh.getRange(1,1,1,headers.length).getValues()[0];
  if(first.join('|')!==headers.join('|'))sh.getRange(1,1,1,headers.length).setValues([headers]);
  return sh;
}
function audit_(user,action,details){
  try{
    appendRow_(SH_AUDIT,AUDIT_HEADERS,[new Date(),user||'система',action,details||'']);
  }catch(e){}
}

/* ---------- веб-приложение ---------- */

var PUBLIC_ACTIONS=['siteList','siteApplication','siteOwner','siteFeedback','aiMatch','login'];

function doPost(e){
  var req={};
  try{req=JSON.parse(e&&e.postData&&e.postData.contents?e.postData.contents:(e&&e.parameter&&e.parameter.payload)||'{}')}catch(err){req={}}
  if(!req.action&&e&&e.parameter&&e.parameter.action)req=e.parameter;
  try{return json_(route_(req))}catch(err){
    return json_({ok:false,error:'Внутренняя ошибка: '+err.message});
  }
}
function doGet(){
  return json_({ok:true,data:{service:'KNS API',version:'2027-01'}});
}
function json_(obj){
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function route_(req){
  var action=String(req.action||'');
  if(action==='login')return login_(req);
  if(PUBLIC_ACTIONS.indexOf(action)<0){
    var u=auth_(req.token);
    if(!u)return {ok:false,error:'Требуется вход: проверьте логин и пароль в Настройках CRM'};
    req._user=u;
  }
  switch(action){
    case 'ping':            return {ok:true,data:{time:new Date().toISOString(),user:req._user?req._user.name:''}};
    case 'siteList':        return siteList_();
    case 'siteApplication': return siteApplication_(req);
    case 'siteOwner':       return siteOwner_(req);
    case 'siteFeedback':    return siteFeedback_(req);
    case 'aiMatch':         return aiMatch_(req);
    case 'aiFillObject':    return aiFillObject_(req);
    case 'aiKP':            return aiKP_(req);
    case 'sendKP':          return sendKP_(req);
    case 'importTorgi':     return importTorgi_(req);
    case 'usersSave':       return usersSave_(req);
    case 'clientsSync':     return clientsSync_(req);
    case 'showingsSync':    return showingsSync_(req);
    case 'objectsSync':     return objectsSync_(req);
    case 'appsList':        return appsList_(req);
    case 'appStatus':       return appStatus_(req);
    case 'taskNotify':      return taskNotify_(req);
    case 'maxWho':          return maxWho_(req);
    default: return {ok:false,error:'Неизвестное действие: '+action};
  }
}

/* ---------- вход и пользователи ---------- */

function auth_(token){
  if(!token)return null;
  var parts=String(token).split(':');
  if(parts.length!==2)return null;
  var users=readAll_(SH_USERS,USERS_HEADERS);
  for(var i=0;i<users.length;i++){
    var u=users[i];
    if(String(u.login).toLowerCase()===parts[0].toLowerCase()&&String(u.pass)===parts[1])
      return u;
  }
  return null;
}

function login_(req){
  var login=String(req.login||'').trim(),pass=String(req.pass||'');
  var cache=CacheService.getScriptCache(),bfKey='bf_'+login.toLowerCase();
  var fails=Number(cache.get(bfKey)||0);
  if(login&&fails>=7)return {ok:false,error:'Слишком много неудачных попыток входа. Повторите через несколько минут'};
  var users=readAll_(SH_USERS,USERS_HEADERS);
  for(var i=0;i<users.length;i++){
    var u=users[i];
    if(String(u.login).toLowerCase()===login.toLowerCase()&&String(u.pass)===pass){
      if(u.blocked===true||String(u.blocked).toUpperCase()==='TRUE')
        return {ok:false,error:'Пользователь заблокирован'};
      cache.remove(bfKey);
      audit_(u.login,'вход','');
      return {ok:true,data:{user:{login:u.login,name:u.name,role:u.role,city:u.city},token:u.login.toLowerCase()+':'+u.pass}};
    }
  }
  if(login)cache.put(bfKey,String(fails+1),21600);
  return {ok:false,error:'Неверный логин или пароль'};
}

function usersSave_(req){
  if(!req._user||req._user.role!=='owner')return {ok:false,error:'Доступно только администратору (owner)'};
  var sh=ensureHeaders_(SH_USERS,USERS_HEADERS),last=sh.getLastRow();
  if(last>1)sh.deleteRows(2,last-1);
  var rows=(req.users||[]).map(function(u){return [u.login,u.pass,u.name,u.role,u.city||'',!!u.blocked,String(u.phone||''),String(u.maxId||'')]});
  if(rows.length)sh.getRange(2,1,rows.length,USERS_HEADERS.length).setValues(rows);
  audit_(req._user?req._user.login:'?','сохранение пользователей',rows.length+' записей');
  return {ok:true,data:{saved:rows.length}};
}

function showingsSync_(req){
  var list=(req.showings||[]),skipped=[],written=0;
  var FULL=SHOWINGS_HEADERS;
  if(list.length){
    var sh=ensureHeaders_(SH_SHOWINGS,FULL),last=sh.getLastRow();
    var me=req._user?String(req._user.login):'';
    var isAdmin=req._user&&req._user.role==='owner';
    var all=last>1?sh.getRange(2,1,last-1,FULL.length).getValues():[];
    var oi=FULL.indexOf('owner');
    var ids={};
    all.forEach(function(r,i){ids[String(r[0])]=i+2});
    list.forEach(function(s){
      var r=ids[String(s.id)];
      if(r){
        var own=String(all[r-2][oi]||'').trim();
        if(own&&own!==me&&!isAdmin){skipped.push({id:s.id,title:s.objectTitle||s.id,owner:own});return}
      }
      if(!s.owner)s.owner=me||'';
      var row=FULL.map(function(h){return s[h]!==undefined?s[h]:''});
      if(r){sh.getRange(r,1,1,FULL.length).setValues([row])}
      else{sh.appendRow(row);ids[String(s.id)]=sh.getLastRow()}
      written++;
    });
  }
  var merged=readAll_(SH_SHOWINGS,FULL);
  audit_(req._user?req._user.login:'?','синхронизация актов показа',written+' записей'+(skipped.length?', отклонено: '+skipped.length:''));
  return {ok:true,data:{showings:merged,uploaded:written,rejectedShowings:skipped}};
}

/* ---------- публичные действия сайта ---------- */

function siteList_(){
  var full=OBJECTS_HEADERS.concat(['ownerCompany','photos','comments','archReason']);
  var objs=readAll_(SH_OBJECTS,full).filter(function(o){
    var f=String(o.free||'');
    return f.indexOf('В архив')<0&&f.indexOf('Отработано')<0&&String(o.status||'').toLowerCase()!=='архив';
  });
  var mapped=objs.map(function(o){
    return {id:o.id,type:o.type,city:o.city,district:o.district,street:o.street,house:o.house,
      area:num_(o.area),price:num_(o.price),power:num_(o.power),suits:o.suits||'',free:o.free||'Свободно',
      photos:o.photos||''};
  });
  var team=readAll_(SH_TEAM,TEAM_HEADERS).filter(function(t){return String(t.name||'').trim()})
    .sort(function(a,b){return num_(a.sort)-num_(b.sort)})
    .map(function(t){return {name:String(t.name||''),role:String(t.role||''),phone:normPhone_(t.phone),
      whatsapp:normPhone_(t.whatsapp||t.phone),photo:String(t.photo||'')}});
  var email='';
  try{readAll_(SH_SETTINGS,SETTINGS_HEADERS).forEach(function(s){if(String(s.key)==='commonEmail')email=String(s.value||'')})}catch(e){}
  return {ok:true,data:{objects:mapped,count:mapped.length,team:team,commonEmail:email}};
}

function normPhone_(p){
  var d=String(p||'').replace(/\D/g,'');
  if(d.length===11&&d[0]==='8')d='7'+d.slice(1);
  if(d.length===10)d='7'+d;
  return d;
}

function siteApplication_(req){
  var name=String(req.name||'').trim(),phone=String(req.phone||'').trim();
  if(!name||!phone)return {ok:false,error:'Укажите имя и телефон'};
  appendRow_(SH_APPS,APPS_HEADERS,[new Date(),name,req.company||'',phone,req.email||'',req.req||'',req.ch||'Email','Сайт','Новая']);
  audit_('сайт','заявка клиента',name+', '+phone);
  notify_('Новая заявка с сайта: '+name+', тел. '+phone+(req.company?', '+req.company:'')+(req.req?', запрос: '+req.req:''));
  if(req.email){
    try{MailApp.sendEmail({to:String(req.email),subject:'KNS — заявка принята',
      body:'Здравствуйте, '+name+'!\n\nМы получили вашу заявку. Менеджер KNS свяжется с вами и пришлёт подборку помещений в выбранный канал ('+(req.ch||'Email')+').\n\nKNS · Коммерческая недвижимость\nСамара · Москва'});}catch(e){}
  }
  return {ok:true,data:{received:true}};
}

function siteOwner_(req){
  var name=String(req.name||'').trim(),phone=String(req.phone||'').trim();
  if(!name||!phone)return {ok:false,error:'Укажите имя и телефон'};
  appendRow_(SH_OWNERS,OWNERS_HEADERS,[new Date(),name,phone,req.city||'',req.req||'','Сайт','На модерации']);
  audit_('сайт','предложение собственника',name+', '+phone);
  notify_('Предложение собственника с сайта: '+name+', тел. '+phone+(req.city?', '+req.city:'')+(req.req?', '+req.req:''));
  return {ok:true,data:{received:true}};
}

function siteFeedback_(req){
  var name=String(req.name||'').trim(),contact=String(req.contact||'').trim();
  if(!name||!contact)return {ok:false,error:'Укажите имя и контакт для ответа'};
  appendRow_(SH_FEEDBACK,FB_HEADERS,[new Date(),name,contact,String(req.msg||'').slice(0,2000),'Сайт · Обратная связь','Новое']);
  audit_('сайт','обратная связь',name+', '+contact);
  notify_('Сообщение с формы обратной связи: '+name+' ('+contact+'): '+String(req.msg||'').slice(0,300));
  return {ok:true,data:{received:true}};
}

/* ---------- ИИ ---------- */

function aiModel_(prompt,sys){
  var tok=PropertiesService.getScriptProperties().getProperty('GITHUB_TOKEN');
  if(!tok)return null;
  try{
    var res=UrlFetchApp.fetch('https://models.github.ai/inference/chat/completions',{
      method:'post',contentType:'application/json',muteHttpExceptions:true,
      headers:{Authorization:'Bearer '+tok},
      payload:JSON.stringify({model:'openai/gpt-4o-mini',messages:[
        {role:'system',content:sys||'Ты — деловой ассистент агентства коммерческой недвижимости KNS. Отвечай кратко и по делу, на русском.'},
        {role:'user',content:prompt}],temperature:0.4,max_tokens:800})
    });
    if(res.getResponseCode()!==200)return null;
    var j=JSON.parse(res.getContentText());
    return (j.choices&&j.choices[0]&&j.choices[0].message&&j.choices[0].message.content)||null;
  }catch(e){return null}
}

function objsForAi_(){
  return readAll_(SH_OBJECTS,OBJECTS_HEADERS).filter(function(o){
    var f=String(o.free||'');
    return f.indexOf('В архив')<0&&f.indexOf('Отработано')<0;
  }).map(function(o){
    return {id:o.id,type:o.type,city:o.city,district:o.district,street:o.street,house:o.house,
      area:num_(o.area),price:num_(o.price),power:num_(o.power),suits:o.suits,free:o.free};
  });
}

function kwScore_(o,q){
  var s=0,why=[],t=String(q).toLowerCase();
  var words=['офис','склад','ритейл','магазин','кофейн','кафе','производств','шоурум','салон'];
  var typeMap={офис:'Офис',склад:'Склад',ритейл:'Ритейл',магазин:'Ритейл',кофейн:'Ритейл',кафе:'Ритейл',производств:'Производство',шоурум:'Офис',салон:'Ритейл'};
  for(var w=0;w<words.length;w++){
    if(t.indexOf(words[w])>=0){if(o.type===typeMap[words[w]]){s+=3;why.push('тип помещения')}break}
  }
  var cities=['самара','москв'];
  for(var c=0;c<cities.length;c++)if(t.indexOf(cities[c])>=0&&String(o.city).toLowerCase().indexOf(cities[c])===0){s+=3;why.push('город');break}
  var m=t.match(/до\s*(\d[\d\s]*)\s*м/);
  if(m&&o.area<=num_(m[1])){s+=2;why.push('площадь '+o.area+' м² — в бюджете')}
  m=t.match(/от\s*(\d[\d\s]*)\s*м/);
  if(m&&o.area>=num_(m[1])){s+=2;why.push('площадь от '+o.area+' м²')}
  var districts=String(o.district||'').toLowerCase();
  if(districts.length>3&&t.indexOf(districts)>=0){s+=2;why.push('район '+o.district)}
  if(t.indexOf('центр')>=0&&['центр','цао'].indexOf(districts)>=0){s+=2;why.push('центр города')}
  m=t.match(/(\d[\d\s]*)\s*(тыс|к)?\s*(?:руб|₽|р)/);
  if(m){var lim=num_(m[1])*(m[2]?1000:1);
    if(o.price<=lim){s+=1;why.push('ставка в бюджете')}}
  if(o.suits){
    var suits=String(o.suits).toLowerCase();
    for(var w2=0;w2<words.length;w2++)if(t.indexOf(words[w2])>=0&&suits.indexOf(words[w2])>=0){s+=2;why.push('профиль: '+o.suits.split(';')[0]);break}
  }
  return {s:s,why:why.slice(0,3)};
}

function aiMatch_(req){
  var q=String(req.query||req.text||'').trim();
  if(!q)return {ok:false,error:'Пустой запрос'};
  var objs=objsForAi_(),scored=objs.map(function(o){var sc=kwScore_(o,q);return {o:o,s:sc.s,why:sc.why}}).sort(function(a,b){return b.s-a.s});
  var top=scored.slice(0,3);
  var reply=aiModel_('Запрос клиента: «'+q+'».\nДоступные объекты (JSON): '+JSON.stringify(top.map(function(x){return {id:x.o.id,type:x.o.type,city:x.o.city,district:x.o.district,area:x.o.area,price:x.o.price,power:x.o.power,suits:x.o.suits}}))+'.\nНапиши 2–3 предложения: что предложим клиенту и почему. Без markdown и без заголовков.');
  var data={objects:top.map(function(x){
    return {id:x.o.id,type:x.o.type,city:x.o.city,district:x.o.district,street:x.o.street,house:x.o.house,
      area:x.o.area,price:x.o.price,power:x.o.power,suits:x.o.suits,free:x.o.free,
      why:x.why.length?x.why.join(', ')+'.':'Общий профиль совпадает частично — уточните запрос для точного подбора.'};
  })};
  data.reply=reply||('Под ваши критерии лучше всего подходят варианты ниже. Оставьте заявку — подготовим КП и пришлём в удобный канал.');
  audit_('сайт','ИИ-подбор','«'+q.slice(0,120)+'»');
  return {ok:true,data:data};
}

function aiFillObject_(req){
  var text=String(req.text||'').trim();
  if(!text)return {ok:false,error:'Пустое описание'};
  var raw=aiModel_('Заполни JSON-карточку помещения из текста объявления. Верни ТОЛЬКО валидный JSON без пояснений. Поля: type (Офис|Склад|Ритейл|Производство), city (Самара|Москва), district, street, house, area (число, м²), price (число, ₽/м² в месяц), power (число, кВт), suits (кому подходит, через «;»), free (Свободно|В работе|Задаток|В архив|Отработано), ownerName, ownerPhone.\nТекст:\n'+text,
    'Ты — ассистент агентства недвижимости KNS. Извлекаешь структурированные данные. Отвечай только JSON.');
  var data={};
  if(raw){
    var m=raw.match(/\{[\s\S]*\}/);
    if(m){try{data=JSON.parse(m[0])}catch(e){data={}}}
  }
  if(!Object.keys(data).length){
    // запасной разбор по шаблонам
    var m2;
    m2=text.match(/(\d[\d\s]*)\s*(?:м²|м2|кв\.?\s?м)/i); if(m2)data.area=num_(m2[1]);
    m2=text.match(/(\d[\d\s]*(?:[.,]\d+)?)\s*(?:₽|руб|тыс)/i); if(m2)data.price=num_(m2[1]);
    m2=text.match(/(\d[\d\s]*)\s*квт/i); if(m2)data.power=num_(m2[1]);
    if(/самара/i.test(text))data.city='Самара'; else if(/москв/i.test(text))data.city='Москва';
    var tmap=[['склад','Склад'],['офис','Офис'],['ритейл','Ритейл'],['магазин','Ритейл'],['производств','Производство']];
    for(var i=0;i<tmap.length;i++)if(text.toLowerCase().indexOf(tmap[i][0])>=0){data.type=tmap[i][1];break}
    m2=text.match(/(?:тел\.?|телефон)[:\s]*([\d\s()+-]{6,})/i); if(m2)data.ownerPhone=String(m2[1]).trim();
    m2=text.match(/ул\.?\s*([^,;.]+)/i); if(m2&&!data.street)data.street=String(m2[1]).trim();
  }
  if(!Object.keys(data).length)return {ok:false,error:'ИИ не смог разобрать описание'};
  audit_(req._user?req._user.login:'?','ИИ-заполнение карточки',text.slice(0,100));
  return {ok:true,data:data};
}

function aiKP_(req){
  var hint=String(req.text||'').trim();
  var objs=objsForAi_().slice(0,5).map(function(o){return o.type+' · '+o.city+', ул. '+o.street+', '+o.house+' · '+o.area+' м² · '+o.price+' ₽/м²/мес · мощность '+o.power+' кВт'}).join('\n');
  var text=aiModel_('Составь короткое коммерческое предложение для клиента (2–4 абзаца, деловой стиль, на русском). Учитывай пожелания: '+
    (hint||'стандартное КП')+'.\nДоступные свободные объекты:\n'+objs+
    '\nВ конце: приглашение на просмотр и строку «KNS · Коммерческая недвижимость». Без markdown.');
  if(!text){
    text='Уважаемые коллеги!\n\nKNS Коммерческая недвижимость подготовила подборку свободных помещений по вашему запросу'+(hint?(': '+hint):'')+'.\n\nВарианты:\n'+objs+
      '\n\nГотовы показать выбранные объекты в удобное время и подготовить расчёт окупаемости.\n\nС уважением,\nKNS · Коммерческая недвижимость';
  }
  audit_(req._user?req._user.login:'?','генерация КП',(hint||'').slice(0,80));
  return {ok:true,data:{text:text}};
}

/* ---------- отправка КП ---------- */

function tg_(text){
  var tok=PropertiesService.getScriptProperties().getProperty('TG_TOKEN'),
      chat=PropertiesService.getScriptProperties().getProperty('TG_CHAT');
  if(!tok||!chat)return 'Telegram не настроен (TG_TOKEN, TG_CHAT)';
  try{
    var r=UrlFetchApp.fetch('https://api.telegram.org/bot'+tok+'/sendMessage',{method:'post',muteHttpExceptions:true,payload:{chat_id:chat,text:text}});
    return r.getResponseCode()===200?'':'Telegram: ошибка '+r.getResponseCode();
  }catch(e){return 'Telegram: '+e.message}
}
function max_(text){
  var tok=PropertiesService.getScriptProperties().getProperty('MAX_TOKEN'),
      chat=PropertiesService.getScriptProperties().getProperty('MAX_CHAT');
  if(!tok||!chat)return 'MAX не настроен (MAX_TOKEN, MAX_CHAT)';
  try{
    var r=UrlFetchApp.fetch('https://botapi.max.ru/messages?access_token='+encodeURIComponent(tok),{
      method:'post',contentType:'application/json',muteHttpExceptions:true,
      payload:JSON.stringify({chat_id:chat,text:text})});
    return r.getResponseCode()===200?'':'MAX: ошибка '+r.getResponseCode();
  }catch(e){return 'MAX: '+e.message}
}

function sendKP_(req){
  var text=String(req.text||'').trim(),channel=String(req.channel||'email');
  if(!text)return {ok:false,error:'Текст КП пуст'};
  var email=req.email||'';
  if(req.clientId){
    var clients=readAll_(SH_CLIENTS,CLIENTS_HEADERS);
    for(var i=0;i<clients.length;i++)if(String(clients[i].id)===String(req.clientId)){email=clients[i].email||email;break}
  }
  var err='';
  if(channel==='email'){
    if(!email)return {ok:false,error:'У клиента нет почты для отправки'};
    try{MailApp.sendEmail({to:email,subject:'КП — подбор помещений от KNS',body:text})}catch(e){return {ok:false,error:'Почта: '+e.message}}
  } else if(channel==='tg'){ err=tg_(text) }
  else if(channel==='max'){ err=max_(text) }
  else return {ok:false,error:'Неизвестный канал'};
  if(err)return {ok:false,error:err};
  audit_(req._user?req._user.login:'?','отправка КП',channel+(req.clientId?' → клиент '+req.clientId:''));
  return {ok:true,data:{sent:true,channel:channel}};
}

/* ---------- импорт торгов ---------- */

function importTorgi_(req){
  var lots=[];
  try{
    var res=UrlFetchApp.fetch('https://torgi.gov.ru/opendata/7710349494-torgi/robotool/v1/index.json',{muteHttpExceptions:true,validateHttpsCertificates:true});
    if(res.getResponseCode()===200){
      var j=JSON.parse(res.getContentText());
      var items=j&&(j.data||j.items||j.lots)||[];
      items.slice(0,20).forEach(function(it){
        var a=it&&(it.attributes||it)||{};
        lots.push({id:String(a.lotNumber||a.id||'')+Date.now(),lot:String(a.lotNumber||a.lotNumberText||a.id||''),
          address:String(a.address||a.fullAddress||'—'),area:num_(a.area||a.areaValue),
          price:num_(a.price||a.startPrice),deadline:String(a.endDate||a.deadline||'—'),status:'Свободен',takenBy:'',objectId:''});
      });
    }
  }catch(e){}
  if(!lots.length)return {ok:false,error:'Источник торгов недоступен — добавьте лоты вручную'};
  audit_(req._user?req._user.login:'?','импорт торгов',lots.length+' лотов');
  return {ok:true,data:{lots:lots}};
}

/* ---------- уведомления ---------- */

function notify_(text){
  var to=PropertiesService.getScriptProperties().getProperty('NOTIFY_EMAIL');
  if(!to)return;
  try{MailApp.sendEmail({to:to,subject:'KNS · уведомление с сайта',body:text})}catch(e){}
}



/* ---------- загрузка фото и планов на Диск ---------- */

function objectUpload_(req){
  var files=req.files||[];
  if(!files.length)return {ok:false,error:'Нет файлов'};
  var id=String(req.id||'');
  var folder=driveFolder_();
  var links=[];
  for(var i=0;i<files.length&&i<10;i++){
    var f=files[i];
    if(!f.data)continue;
    try{
      var bytes=Utilities.base64Decode(String(f.data).replace(/^data:[^;]+;base64,/,''));
      var blob=Utilities.newBlob(bytes,f.mime||'application/octet-stream',f.name||('файл-'+(i+1)));
      var file=folder.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);
      links.push(file.getUrl());
    }catch(e){}
  }
  if(links.length&&id){
    try{photosAppend_(id,links)}catch(e){}
  }
  audit_(req._user?req._user.login:'?','загрузка файлов объекта','+ '+links.length+' файл(ов)');
  return {ok:true,data:{links:links}};
}

function driveFolder_(){
  var props=PropertiesService.getScriptProperties();
  var fid=props.getProperty('DRIVE_FOLDER_ID');
  if(fid){
    try{var f=DriveApp.getFolderById(fid);if(f)return f}catch(e){}
  }
  var it=DriveApp.getFoldersByName('KNS · объекты');
  var folder=it.hasNext()?it.next():DriveApp.createFolder('KNS · объекты');
  try{props.setProperty('DRIVE_FOLDER_ID',folder.getId())}catch(e){}
  return folder;
}

function photosAppend_(id,links){
  var full=OBJECTS_HEADERS.concat(['ownerCompany','photos','comments','archReason']);
  var sh=sheet_(SH_OBJECTS,full),last=sh.getLastRow();
  var all=last>1?sh.getRange(2,1,last-1,full.length).getValues():[];
  var row=-1;
  for(var i=0;i<all.length;i++)if(String(all[i][0])===id){row=i+2;break}
  if(row<0)return;
  var cur=String(all[row-2][full.indexOf('photos')]||'');
  var merged=(cur?cur.split(';').filter(function(x){return x}):[]).concat(links);
  sh.getRange(row,full.indexOf('photos')+1).setValue(merged.slice(0,20).join(';'));
}

/* ---------- сцепка CRM ↔ таблица ---------- */

function clientsSync_(req){
  var list=(req.clients||[]),skipped=[],written=0;
  var FULL=CLIENTS_HEADERS;
  if(list.length){
    var sh=ensureHeaders_(SH_CLIENTS,FULL),last=sh.getLastRow();
    var me=req._user?String(req._user.login):'';
    var isAdmin=req._user&&req._user.role==='owner';
    var all=last>1?sh.getRange(2,1,last-1,FULL.length).getValues():[];
    var oi=FULL.indexOf('owner');
    var ids={},ci={};
    all.forEach(function(r,i){ids[String(r[0])]=i+2;if(r[1]&&r[4])ci[String(r[1])+'|'+String(r[4])]=i+2});
    list.forEach(function(c){
      var r=ids[String(c.id)]||(c.phone?ci[String(c.client||'')+'|'+String(c.phone)]:null);
      if(r){
        var own=String(all[r-2][oi]||'').trim();
        if(own&&own!==me&&!isAdmin){skipped.push({id:c.id,title:c.client||c.company||c.id,owner:own});return}
      }
      if(!c.owner)c.owner=me||'';
      var row=FULL.map(function(h){return c[h]!==undefined?c[h]:''});
      if(r){sh.getRange(r,1,1,FULL.length).setValues([row])}
      else{sh.appendRow(row);ids[String(c.id)]=sh.getLastRow()}
      written++;
    });
  }
  var merged=readAll_(SH_CLIENTS,FULL);
  audit_(req._user?req._user.login:'?','синхронизация клиентов',written+' записей'+(skipped.length?', отклонено: '+skipped.length:''));
  return {ok:true,data:{clients:merged,uploaded:written,skipped:skipped,rejectedClients:skipped}};
}

function objectsSync_(req){
  var list=(req.objects||[]),skipped=[];
  var FULL=OBJECTS_HEADERS.concat(['ownerCompany','photos','comments','archReason','owner']);
  if(list.length){
    var sh=ensureHeaders_(SH_OBJECTS,FULL),last=sh.getLastRow();
    var me=req._user?String(req._user.login):'';
    var isAdmin=req._user&&req._user.role==='owner';
    var all=last>1?sh.getRange(2,1,last-1,FULL.length).getValues():[];
    var oi=FULL.indexOf('owner');
    var key=function(o){return [o.type,o.city,o.district,o.street,o.house].join('|').toLowerCase()};
    var byId={},byKey={};
    all.forEach(function(r,i){byId[String(r[0])]=i+2;byKey[key({type:r[1],city:r[2],district:r[3],street:r[4],house:r[5]})]=i+2});
    list.forEach(function(o){
      var r=byId[String(o.id)]||byKey[key(o)];
      if(r){
        var own=String(all[r-2][oi]||'').trim();
        if(own&&own!==me&&!isAdmin){skipped.push({id:o.id,title:o.street||o.id,owner:own});return}
      }
      if(!o.owner)o.owner=me||'';
      var row=FULL.map(function(h){return o[h]!==undefined?o[h]:''});
      row[OBJECTS_HEADERS.indexOf('suits')]=String(o.suits||'');
      if(r){sh.getRange(r,1,1,FULL.length).setValues([row])}
      else{sh.appendRow(row);byId[String(o.id)]=sh.getLastRow()}
    });
  }
  var objs=readAll_(SH_OBJECTS,FULL);
  audit_(req._user?req._user.login:'?','синхронизация объектов',list.length+' записей'+(skipped.length?', отклонено: '+skipped.length:''));
  return {ok:true,data:{objects:objs,skipped:skipped,rejectedObjects:skipped}};
}

function appsList_(req){
  var apps=readAll_(SH_APPS,APPS_HEADERS),
      owners=readAll_(SH_OWNERS,OWNERS_HEADERS),
      fb=readAll_(SH_FEEDBACK,FB_HEADERS);
  return {ok:true,data:{apps:apps,owners:owners,feedback:fb}};
}

function appStatus_(req){
  var ts=String(req.ts||''),status=String(req.status||'В работе');
  var sh=ensureHeaders_(SH_APPS,APPS_HEADERS),last=sh.getLastRow();
  var all=last>1?sh.getRange(2,1,last-1,APPS_HEADERS.length).getValues():[];
  for(var i=0;i<all.length;i++){
    var t=all[i][0];
    if(t instanceof Date) t=Utilities.formatDate(t,'GMT+3','dd.MM.yyyy HH:mm');
    if(String(t)===ts){sh.getRange(i+2,APPS_HEADERS.indexOf('status')+1).setValue(status);break}
  }
  audit_(req._user?req._user.login:'?','статус заявки','→ '+status);
  return {ok:true,data:{updated:true}};
}

/* ---------- уведомления в Максе ---------- */

function maxApi_(path,method,payload){
  var token=PropertiesService.getScriptProperties().getProperty('MAX_TOKEN')||'';
  if(!token)return {ok:false,error:'Ключ бота Макса (MAX_TOKEN) не задан в свойствах скрипта'};
  var opt={method:(method||'get').toUpperCase(),headers:{Authorization:token,'Content-Type':'application/json'},muteHttpExceptions:true};
  if(payload)opt.payload=JSON.stringify(payload);
  var r=UrlFetchApp.fetch('https://platform-api2.max.ru'+path,opt);
  var code=r.getResponseCode(),body=r.getContentText()||'';
  if(code===200||code===201)return {ok:true,data:body};
  return {ok:false,error:'Макс ответил '+code+': '+body.slice(0,200)};
}

function taskNotify_(req){
  var title=String(req.title||''),due=String(req.due||''),
      assignee=String(req.assignee||'').trim(),by=String(req.by||'');
  if(!assignee)return {ok:false,error:'Не указан исполнитель'};
  var text='KNS · Задача «'+title+'»'+(due?', срок до '+due:'')+'. Назначил: '+by;
  var users=readAll_(SH_USERS,USERS_HEADERS),target=null;
  for(var i=0;i<users.length;i++){
    if(String(users[i].name).trim()===assignee)target=users[i];
  }
  var chat=String(PropertiesService.getScriptProperties().getProperty('MAX_CHAT')||'');
  var r,via;
  if(target&&String(target.maxId||'').trim()){
    r=maxApi_('/messages?user_id='+encodeURIComponent(String(target.maxId).trim()),'post',{text:text});
    via='личный чат';
  }else if(chat){
    r=maxApi_('/messages?chat_id='+encodeURIComponent(chat),'post',{text:'👤 '+assignee+' — '+text});
    via='общий чат';
  }else{
    return {ok:false,error:'У исполнителя «'+assignee+'» не указан ID в Максе, а общий чат (MAX_CHAT) не задан'};
  }
  if(!r.ok)return r;
  audit_(req._user?req._user.login:'?','уведомление в Максе',assignee+' — «'+title+'»');
  return {ok:true,data:{sent:true,via:via}};
}

function maxWho_(req){
  if(!req._user||req._user.role!=='owner')return {ok:false,error:'Только для администратора'};
  var r=maxApi_('/updates?limit=50','get');
  if(!r.ok)return r;
  var upd=[],out=[],seen={};
  try{upd=JSON.parse(r.data).updates||[]}catch(e){return {ok:false,error:'Не удалось разобрать ответ Макса'}};
  for(var i=0;i<upd.length;i++){
    var m=upd[i].message;
    if(!m||!m.sender)continue;
    var id=String(m.sender.user_id||'');
    if(!id||seen[id])continue;
    seen[id]=true;
    out.push({id:id,name:((m.sender.first_name||'')+' '+(m.sender.last_name||'')).trim(),
      text:((m.body&&m.body.text)||'').slice(0,60)});
  }
  if(!out.length)return {ok:false,error:'Никто ещё не писал боту — попросите сотрудников отправить боту любое сообщение'};
  return {ok:true,data:{users:out}};
}
