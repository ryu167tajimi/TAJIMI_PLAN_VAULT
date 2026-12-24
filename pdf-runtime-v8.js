/* PDF.js local asset loader. Manuals never leave the device. */
let runtimePromise;
export async function loadPDFRuntime(){
  if(!runtimePromise)runtimePromise=Promise.all([
    import('./pdf-engine-v8.js'),
    fetch(new URL('./pdf-assets-v8.json',import.meta.url)).then(async response=>{
      if(!response.ok)throw Error('PDF assets HTTP '+response.status);
      const pack=await response.json();
      for(const [kind,count] of Object.entries({cMapUrl:168,standardFontDataUrl:14,wasmUrl:3})){
        if(!pack[kind]||Object.keys(pack[kind]).length<count)throw Error('PDF assets incomplete: '+kind);
      }
      return pack;
    })
  ]).then(([engine,pack])=>({engine,options:pdfOptions(engine,pack)})).catch(error=>{
    runtimePromise=null;throw error;
  });
  return runtimePromise;
}
export function pdfOptions(engine,pack){
  const base=new URL('./',import.meta.url).href;
  engine.GlobalWorkerOptions.workerSrc=new URL('./pdf-worker-v8.js',import.meta.url).href;
  class PackedBinaryDataFactory {
    async fetch({kind,filename}){
      const group=pack[kind];
      if(!group||!Object.prototype.hasOwnProperty.call(group,filename))throw Error('Missing bundled PDF resource: '+filename);
      const raw=atob(group[filename]);
      return Uint8Array.from(raw,c=>c.charCodeAt(0));
    }
  }
  return {BinaryDataFactory:PackedBinaryDataFactory,useWorkerFetch:false,
    cMapUrl:base,standardFontDataUrl:base,wasmUrl:base,iccUrl:base,cMapPacked:true,
    isEvalSupported:false,enableXfa:false,useSystemFonts:true,disableFontFace:false,
    isOffscreenCanvasSupported:false,isImageDecoderSupported:false,enableWebGPU:false,
    canvasMaxAreaInBytes:32000000};
}
