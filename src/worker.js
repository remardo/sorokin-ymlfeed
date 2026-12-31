import ExcelJS from 'exceljs';
import Papa from 'papaparse';
import {MAX_ROWS,MAX_COLS,MAX_FILE,inspectZip,buildCatalog,generateYML} from './core.js';
function value(cell){const v=cell.value;if(v==null)return '';if(['string','number','boolean'].includes(typeof v))return v;if(v instanceof Date)return v.toISOString();if(v.error)throw Error(`Ошибка Excel в ячейке ${cell.address}.`);if(v.formula||v.sharedFormula){if(v.result==null||typeof v.result==='object')throw Error(`Пересчитайте формулу ${cell.address} в Excel и сохраните файл.`);return v.result;}if(v.richText)return v.richText.map(t=>t.text).join('');return v.text??cell.text??'';}
self.onmessage=async({data})=>{try{
 if(data.type==='build'){const catalog=buildCatalog(data.matrix,data.mapping,data.shop,data.options);self.postMessage({catalog,xml:catalog.errors.length?'':generateYML(catalog)});return;}
 const {buffer,name,encoding}=data;if(buffer.byteLength>MAX_FILE)throw Error('Максимальный размер файла — 5 МБ.');let sheets=[];
 if(/\.xlsx$/i.test(name)){inspectZip(buffer);const wb=new ExcelJS.Workbook();await wb.xlsx.load(buffer);if(wb.worksheets.length>30)throw Error('Максимум 30 листов в книге.');for(const ws of wb.worksheets){if(ws.rowCount>MAX_ROWS+100||ws.columnCount>MAX_COLS)throw Error(`Лист «${ws.name}»: максимум 5 000 строк данных и 100 колонок.`);const rows=[];for(let i=1;i<=ws.rowCount;i++){const row=[];for(let j=1;j<=ws.columnCount;j++)row.push(value(ws.getRow(i).getCell(j)));rows.push(row);}sheets.push({name:ws.name,rows});}}
 else if(/\.(csv|tsv)$/i.test(name)){const text=new TextDecoder(encoding||'utf-8',{fatal:true}).decode(buffer);if(text.includes('\0'))throw Error('В таблице есть двоичные данные.');const parsed=Papa.parse(text,{skipEmptyLines:false});if(parsed.errors.length)throw Error('Проверьте кавычки и разделители в CSV.');if(parsed.data.length>MAX_ROWS+100||parsed.data.some(r=>r.length>MAX_COLS))throw Error('Максимум 5 000 строк данных и 100 колонок.');sheets=[{name:'Таблица',rows:parsed.data}];}
 else throw Error('Выберите XLSX, CSV или TSV. Старый XLS сохраните как XLSX.');
 if(!sheets.some(s=>s.rows.some(r=>r.some(v=>v!==''))))throw Error('Файл не содержит данных.');self.postMessage({sheets});
 }catch(e){self.postMessage({error:e.message||'Не удалось обработать файл.'});}};
