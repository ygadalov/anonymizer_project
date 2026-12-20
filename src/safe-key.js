/* Encrypted recovery file for the values-only XLSX export. */
const SafeKey = (() => {
  const encoder = new TextEncoder();
  const minPasswordLength = 15;
  const legacyProfile = 'Redact/XLSX/2/PBKDF2-SHA256/600000/AES-256-GCM';
  const profile = 'Redact/XLSX/3/PBKDF2-SHA256/600000/AES-256-GCM';
  const random = size => crypto.getRandomValues(new Uint8Array(size));
  function encode(bytes) {
    let binary = '';
    for (let i = 0; i < bytes.length; i += 8192)
      binary += String.fromCharCode(...bytes.subarray(i, i + 8192));
    return btoa(binary);
  }
  function decode(value, length) {
    if (typeof value !== 'string' || (length && value.length !== 4 * Math.ceil(length / 3)))
      throw new Error('Повреждён заголовок ключа');
    const bytes = Uint8Array.from(atob(value), c => c.charCodeAt(0));
    if (length && bytes.length !== length) throw new Error('Повреждён заголовок ключа');
    return bytes;
  }
  async function passwordKey(password, salt) {
    const raw = await crypto.subtle.importKey('raw', encoder.encode(password), 'PBKDF2', false, ['deriveKey']);
    return crypto.subtle.deriveKey({name:'PBKDF2',hash:'SHA-256',salt,iterations:600000},raw,
      {name:'AES-GCM',length:256},false,['encrypt','decrypt']);
  }
  function cipher(iv, role, envelope, digest) {
    const context=envelope.profile===legacyProfile
      ? legacyProfile+'/'+role
      : JSON.stringify([envelope.profile,role,envelope.salt,envelope.wrapIv,envelope.dataIv,digest]);
    return {name:'AES-GCM',iv,additionalData:encoder.encode(context),tagLength:128};
  }
  async function digest(bytes) { return encode(new Uint8Array(await crypto.subtle.digest('SHA-256', bytes))); }
  async function seal(records, exported, password) {
    if ([...password].length < minPasswordLength) throw new Error('Введите парольную фразу от '+minPasswordLength+' символов');
    const salt=random(16), wrapIv=random(12), dataIv=random(12), raw=random(32);
    const envelope={profile,salt:encode(salt),wrapIv:encode(wrapIv),dataIv:encode(dataIv)};
    const fileDigest=await digest(exported);
    let key, wrapped;
    try {
      key=await crypto.subtle.importKey('raw',raw,'AES-GCM',false,['encrypt']);
      const wrapping=await passwordKey(password,salt);
      wrapped=await crypto.subtle.encrypt(cipher(wrapIv,'wrap',envelope,fileDigest),wrapping,raw);
    } finally { raw.fill(0); }
    const payload=encoder.encode(JSON.stringify({digest:fileDigest,records}));
    try {
      const encrypted=await crypto.subtle.encrypt(cipher(dataIv,'data',envelope,fileDigest),key,payload);
      return JSON.stringify({...envelope,wrapped:encode(new Uint8Array(wrapped)),data:encode(new Uint8Array(encrypted))});
    } finally { payload.fill(0); }
  }
  const isEnvelope = obj => obj?.profile===profile || obj?.profile===legacyProfile;
  async function open(json, exported, password) {
    const obj=JSON.parse(json);
    if (!isEnvelope(obj)) throw new Error('Неизвестный формат ключа');
    const salt=decode(obj.salt,16), wrapIv=decode(obj.wrapIv,12), dataIv=decode(obj.dataIv,12), wrapped=decode(obj.wrapped,48);
    const fileDigest=await digest(exported);
    const wrapping=await passwordKey(password,salt);
    const raw=await crypto.subtle.decrypt(cipher(wrapIv,'wrap',obj,fileDigest),wrapping,wrapped);
    let key;
    try { key=await crypto.subtle.importKey('raw',raw,'AES-GCM',false,['decrypt']); }
    finally { new Uint8Array(raw).fill(0); }
    const plain=await crypto.subtle.decrypt(cipher(dataIv,'data',obj,fileDigest),key,decode(obj.data));
    try {
      const payload=JSON.parse(new TextDecoder().decode(plain));
      if (payload.digest!==fileDigest) throw new Error('Файл отличается от исходной выгрузки');
      return payload.records;
    } finally { new Uint8Array(plain).fill(0); }
  }
  async function pseudonyms(secret=random(32)) {
    const master=await crypto.subtle.importKey('raw',secret,'HKDF',false,['deriveKey']);
    const key=await crypto.subtle.deriveKey({name:'HKDF',hash:'SHA-256',salt:new Uint8Array(32),
      info:encoder.encode('Redact/XLSX/2/text/default')},master,{name:'HMAC',hash:'SHA-256',length:256},false,['sign']);
    const cache=new Map(), used=new Map();
    return async value=>{
      if (cache.has(value)) return cache.get(value);
      const signature=new Uint8Array(await crypto.subtle.sign('HMAC',key,encoder.encode(value)));
      const hex=Array.from(signature,b=>b.toString(16).padStart(2,'0')).join('');
      for(let n=16;n<=hex.length;n+=4) {
        const label='ID-'+hex.slice(0,n);
        if (!used.has(label)) {used.set(label,true);cache.set(value,label);return label;}
      }
      throw new Error('Совпадение идентификаторов. Повторите экспорт');
    };
  }
  return {seal,open,isEnvelope,pseudonyms,minPasswordLength};
})();
if (typeof module!=='undefined') module.exports=SafeKey;
