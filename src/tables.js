import Papa from 'papaparse';
import PizZip from 'pizzip';
import {MAX_ROWS} from './documents.js';
export function normalizeTable(raw){
  const rows=raw.filter(row=>row.some(v=>String(v??'').trim()!==''));
  if(rows.length<2)throw Error('Нужны заголовки и хотя бы одна строка данных.');
  if(rows.length>MAX_ROWS+1)throw Error(`Максимум ${MAX_ROWS} строк с данными на листе.`);
  const headers=rows[0].map((x,i)=>String(x??'').trim()||`Колонка ${i+1}`);
  if(headers.length>100)throw Error('В таблице больше 100 колонок. Удалите лишние колонки.');
  if(new Set(headers.map(h=>h.toLocaleLowerCase('ru'))).size!==headers.length)throw Error('Заголовки колонок повторяются. Задайте каждому столбцу отдельное название.');
  const data=rows.slice(1).map(row=>headers.map((_,i)=>String(row[i]??'')));
  if(data.some(row=>row.some(v=>v.length>10000)))throw Error('Значение ячейки длиннее 10 000 символов. Сократите текст.');
  return {headers,rows:data};
}
export function parseCSV(text){const parsed=Papa.parse(text.replace(/^\uFEFF/,''),{skipEmptyLines:'greedy',dynamicTyping:false});if(parsed.errors.filter(e=>e.code!=='UndetectableDelimiter').length)throw Error('Не удалось прочитать CSV. Проверьте разделители и кавычки.');return normalizeTable(parsed.data);}
export async function readTable(buffer,filename,encoding='utf-8'){
  if(buffer.byteLength>10*1024*1024)throw Error('Таблица больше 10 МБ. Разделите файл.');
  if(/\.csv$/i.test(filename)){const text=new TextDecoder(encoding).decode(buffer);if(text.includes('\ufffd'))throw Error('Не удалось прочитать кодировку CSV. Выберите Windows-1251 или сохраните файл в UTF-8.');return [{name:'CSV',...parseCSV(text)}];}
  if(!/\.xlsx$/i.test(filename))throw Error('Поддерживаются XLSX и CSV. Старый XLS сохраните как XLSX.');
  let zip;try{zip=new PizZip(buffer);}catch{throw Error('Не удалось открыть XLSX. Сохраните книгу в Excel заново.');}
  const unpacked=Object.values(zip.files).reduce((sum,entry)=>sum+(entry._data?.uncompressedSize||0),0);
  if(unpacked>80*1024*1024)throw Error('Распакованная книга больше 80 МБ. Удалите лишние листы и изображения.');
  const {default:ExcelJS}=await import('exceljs');const book=new ExcelJS.Workbook();try{await book.xlsx.load(buffer);}catch{throw Error('Не удалось прочитать книгу XLSX. Пересохраните файл в Excel.');}
  const sheets=book.worksheets.filter(s=>s.state!=='veryHidden');if(!sheets.length)throw Error('В книге нет листов.');
  return sheets.map(sheet=>{try{if(sheet.rowCount>MAX_ROWS+1||sheet.columnCount>100)throw Error('На листе больше 200 строк с данными или 100 колонок.');const rows=[];for(let r=1;r<=sheet.rowCount;r++){const row=[];for(let c=1;c<=sheet.columnCount;c++){const cell=sheet.getRow(r).getCell(c);let v=cell.value;if(v?.formula||v?.sharedFormula)v=v.result??'';if(v instanceof Date)v=new Intl.DateTimeFormat('ru-RU',{timeZone:'UTC'}).format(v);else if(v?.richText)v=v.richText.map(t=>t.text).join('');else if(v?.text)v=v.text;else if(v?.error)v='';else if(typeof v==='number')v=/^0{2,}$/.test(cell.numFmt)?String(v).padStart(cell.numFmt.length,'0'):String(v).replace('.',',');row.push(v??'');}rows.push(row);}return {name:sheet.name,...normalizeTable(rows)};}catch(e){return {name:sheet.name,error:e.message};}});
}
