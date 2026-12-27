import {loadPyodide} from './vendor/pyodide.mjs';
const BASE = new URL('./', import.meta.url);
let runtime;
async function prepare() {
  if (!runtime) {
    runtime = (async()=>{
      const py = await loadPyodide({indexURL:new URL('vendor/',BASE).href});
      await py.loadPackage('cryptography');
      const bundle=await fetch(new URL('vendor/python-packages.zip',BASE));
      if(!bundle.ok) throw new Error('本地核对组件加载失败');
      py.unpackArchive(await bundle.arrayBuffer(),'zip',{extractDir:'/opt/workshop'});
      for(const name of ['audit.py','export_xlsx.py']){
        const r=await fetch(new URL(name,BASE));if(!r.ok)throw new Error('核对程序加载失败');
        py.FS.writeFile('/opt/workshop/'+name,new Uint8Array(await r.arrayBuffer()));
      }
      py.runPython("import sys; sys.path.insert(0, '/opt/workshop'); import audit, export_xlsx, json, gc");
      return py;
    })().catch(e=>{runtime=undefined;throw e;});
  }
  return runtime;
}
function deleteIfExists(py, path){try{py.FS.unlink(path)}catch{}}
self.onmessage=async event=>{
  const {id,action,data}=event.data;
  let py;
  try {
    self.postMessage({id,progress:'首次使用需加载本地核对组件，请稍候…'});
    py=await prepare();
    self.postMessage({id,progress:action==='compare'?'正在浏览器内读取、解密和核对 Excel…':'正在浏览器内生成 Excel…'});
    if(action==='compare'){
      const paths=['/tmp/final.xlsx','/tmp/draft.xlsx','/tmp/draft2.xlsx'];
      try{
        py.FS.writeFile(paths[0],new Uint8Array(data.final));
        py.FS.writeFile(paths[1],new Uint8Array(data.draft));
        if(data.second)py.FS.writeFile(paths[2],new Uint8Array(data.second));
        py.globals.set('_workshop_options',JSON.stringify(data.options));
        py.globals.set('_workshop_password',data.password);
        py.globals.set('_workshop_has_second',!!data.second);
        const result=py.runPython(`
import pathlib
def _workshop_compare():
    try:
        result = audit.compare(pathlib.Path('/tmp/final.xlsx').read_bytes(), pathlib.Path('/tmp/draft.xlsx').read_bytes(), json.loads(_workshop_options), pathlib.Path('/tmp/draft2.xlsx').read_bytes() if _workshop_has_second else None, final_password=_workshop_password)
        return json.dumps({'ok': True, 'result': result}, ensure_ascii=False)
    except audit.AuditError as exc:
        return json.dumps({'ok': False, 'error': str(exc)}, ensure_ascii=False)
    except Exception:
        return json.dumps({'ok': False, 'error': '解析失败，请确认文件能在 Excel 中打开并重新保存为 .xlsx 后重试。'}, ensure_ascii=False)
_workshop_compare()
`);
        const response=JSON.parse(result);
        self.postMessage({id,...response});
      } finally{
        paths.forEach(p=>deleteIfExists(py,p));
        for(const key of ['_workshop_options','_workshop_password','_workshop_has_second','_workshop_compare'])try{py.globals.delete(key)}catch{}
        data.password='';py.runPython('gc.collect()');
      }
    }else if(action==='export'){
      try{
        py.globals.set('_workshop_rows',JSON.stringify(data.rows));
        py.runPython("from pathlib import Path; Path('/tmp/output.xlsx').write_bytes(export_xlsx.build_workbook(json.loads(_workshop_rows)))");
        const content=py.FS.readFile('/tmp/output.xlsx');
        const result=content.buffer.slice(content.byteOffset,content.byteOffset+content.byteLength);
        self.postMessage({id,ok:true,result},[result]);
      }finally{
        deleteIfExists(py,'/tmp/output.xlsx');
        try{py.globals.delete('_workshop_rows')}catch{}
        py.runPython('gc.collect()');
      }
    }else throw new Error('未知核对操作');
  }catch(e){
    self.postMessage({id,ok:false,error:py?'生成或核对文件失败，请检查 Excel 格式后重试。':'首次加载核对组件失败。请刷新页面并等待加载完成后重试。'});
  }
};
