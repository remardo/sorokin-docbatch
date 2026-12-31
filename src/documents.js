import PizZip from 'pizzip';
import Docxtemplater from 'docxtemplater';
import InspectModule from 'docxtemplater/js/inspect-module.js';

export const MAX_ROWS = 200;
export const MAX_OUTPUT_BYTES = 100 * 1024 * 1024;
const MAX_UNCOMPRESSED_BYTES = 40 * 1024 * 1024;
const own = (obj,key) => Object.prototype.hasOwnProperty.call(obj,key);
function safeZip(buffer) {
  if(buffer.byteLength > 5 * 1024 * 1024) throw Error('Шаблон больше 5 МБ. Уменьшите изображения в Word.');
  let zip;try{zip=new PizZip(buffer)}catch{throw Error('Не удалось открыть DOCX. Сохраните документ в Word как .docx.');}
  if(!zip.file('word/document.xml'))throw Error('В файле нет документа Word. Нужен файл .docx.');
  let size=0;for(const entry of Object.values(zip.files)){size+=entry._data?.uncompressedSize||0;if(size>MAX_UNCOMPRESSED_BYTES)throw Error('Распакованный шаблон больше 40 МБ. Уменьшите изображения.');}
  if(Object.keys(zip.files).some(name=>/vbaProject|activeX|embeddings\//i.test(name)))throw Error('Шаблоны с макросами и вложенными объектами не поддерживаются.');
  return zip;
}
const options={paragraphLoop:false,linebreaks:true,errorLogging:false,stripInvalidXMLChars:true,parser:tag=>({get:scope=>own(scope,tag.trim())?scope[tag.trim()]:''})};
export function templateError(error){const errors=error?.properties?.errors;if(errors?.length){return 'Проверьте теги шаблона: '+errors.slice(0,3).map(e=>e.properties?.explanation||e.message).join('; ');}return error.message||'Не удалось обработать шаблон.';}
export function inspectTemplate(buffer){
  const zip=safeZip(buffer),inspector=new InspectModule();let doc;
  try{doc=new Docxtemplater(zip,{...options,modules:[inspector]});}catch(e){throw Error(templateError(e));}
  const structured=inspector.getAllStructuredTags();
  if(structured.some(t=>t.module))throw Error('Поддерживаются только простые поля {Имя}. Удалите циклы, условия, изображения и XML-теги.');
  const tags=[...new Set(structured.map(t=>t.value.trim()))];
  if(!tags.length)throw Error('В шаблоне нет полей. Добавьте в Word, например, {Имя} и {Компания}.');
  if(tags.length>60)throw Error('В шаблоне больше 60 полей. Разделите документ.');
  if(tags.some(t=>!t||t.length>80||/[{}<>\r\n]/.test(t)))throw Error('Название поля должно содержать до 80 символов без скобок и переносов.');
  return {tags,text:documentText(doc.getZip().file('word/document.xml').asText())};
}
const decodeXml=s=>s.replace(/&lt;/g,'<').replace(/&gt;/g,'>').replace(/&quot;/g,'"').replace(/&apos;/g,"'").replace(/&#(x[0-9a-f]+|[0-9]+);/gi,(_,code)=>String.fromCodePoint(code[0].toLowerCase()==='x'?parseInt(code.slice(1),16):Number(code))).replace(/&amp;/g,'&');
export function documentText(xml){return (xml.match(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g)||[]).map(p=>decodeXml(p.replace(/<w:(?:br|cr)\b[^>]*\/>/g,'\n').replace(/<w:tab\b[^>]*\/>/g,'\t').replace(/<[^>]+>/g,''))).join('\n\n');}
export function suggestMapping(tags,headers){const normalized=s=>String(s).trim().toLocaleLowerCase('ru');return Object.fromEntries(tags.map(t=>[t,headers.findIndex(h=>normalized(h)===normalized(t))]));}
export function rowData(tags,mapping,row){const data=Object.create(null);for(const tag of tags){const index=Number(mapping[tag]);data[tag]=Number.isInteger(index)&&index>=0?String(row[index]??''):'';}return data;}
export function validateData(tags,mapping,rows){
  if(!rows.length)throw Error('В таблице нет строк с данными.');
  if(rows.length>MAX_ROWS)throw Error(`Максимум ${MAX_ROWS} документов за один раз. Разделите таблицу.`);
  const unmapped=tags.filter(tag=>!Number.isInteger(Number(mapping[tag]))||Number(mapping[tag])<0||mapping[tag]==='');
  const issues=[];
  rows.forEach((row,i)=>{for(const tag of tags){const index=Number(mapping[tag]);if(!unmapped.includes(tag)&&String(row[index]??'').trim()==='')issues.push({row:i+2,tag});}});
  return {unmapped,issues};
}
export function renderDocument(buffer,data){
  let doc;try{doc=new Docxtemplater(safeZip(buffer),options);doc.render(data);}catch(e){throw Error(templateError(e));}
  return {bytes:doc.getZip().generate({type:'uint8array',compression:'DEFLATE'}),text:documentText(doc.getZip().file('word/document.xml').asText())};
}
export function uniqueFilename(value,index,used){let base=String(value??'').normalize('NFC').replace(/[<>:"/\\|?*\x00-\x1f]/g,'_').replace(/^[.\s]+|[.\s]+$/g,'').slice(0,90)||`Документ_${index+1}`;if(/^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(?:\.|$)/i.test(base))base='_'+base;let filename=base+'.docx',suffix=2;while(used.has(filename.toLocaleLowerCase('ru')))filename=`${base}_${suffix++}.docx`;used.add(filename.toLocaleLowerCase('ru'));return filename;}
export function buildArchive(buffer,tags,mapping,rows,nameColumn,allowEmpty=false,onProgress=()=>{}){
  inspectTemplate(buffer);
  const validation=validateData(tags,mapping,rows);if(validation.unmapped.length)throw Error('Выберите колонку для каждого поля шаблона.');
  if(validation.issues.length&&!allowEmpty)throw Error('Есть пустые значения. Исправьте таблицу или разрешите пустые поля.');
  const archive=new PizZip(),used=new Set(),filenames=[];let total=0;
  for(let i=0;i<rows.length;i++){const data=rowData(tags,mapping,rows[i]),rendered=renderDocument(buffer,data);total+=rendered.bytes.byteLength;if(total>MAX_OUTPUT_BYTES)throw Error('Размер документов превысил 100 МБ. Уменьшите число строк или размер шаблона.');const filename=uniqueFilename(nameColumn>=0?rows[i][nameColumn]:'',i,used);archive.file(filename,rendered.bytes);filenames.push(filename);onProgress(i+1,rows.length);}
  const bytes=archive.generate({type:'uint8array',compression:'STORE'});if(bytes.byteLength>MAX_OUTPUT_BYTES)throw Error('ZIP больше 100 МБ. Разделите таблицу.');return {bytes,filenames};
}
export function sampleTemplate(){
  const zip=new PizZip();
  zip.file('[Content_Types].xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  zip.file('_rels/.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  const paragraphs=['Приглашение на встречу','Здравствуйте, {Имя}.','Приглашаем вас и представителей компании {Компания} на встречу {Дата}.','Ваш номер приглашения: {Номер}.','Тема встречи: {Тема}.','Будем рады обсудить вопросы сотрудничества.'];
  zip.file('word/document.xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>'+paragraphs.map((text,i)=>`<w:p><w:pPr><w:spacing w:after="240"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="${i===0?32:24}"/>${i===0?'<w:b/>':''}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`).join('')+'<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>');
  return zip.generate({type:'uint8array',compression:'DEFLATE'});
}
export const sampleRows=[['Имя','Компания','Дата','Номер','Тема'],['Анна Смирнова','Мастерская «Форма»','15.01.2027','001','Новая коллекция материалов'],['Михаил Орлов','Студия «Контур»','16.01.2027','002','Комплектация нового офиса'],['Елена Волкова','Бюро «Линия»','18.01.2027','003','План совместного проекта']];
