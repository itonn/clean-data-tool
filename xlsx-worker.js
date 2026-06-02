importScripts(
  'https://cdn.jsdelivr.net/npm/xlsx/dist/xlsx.full.min.js'
);

self.onmessage = function(e){

  try{

    const buffer = e.data;

    const data = new Uint8Array(buffer);

    const wb = XLSX.read(data,{
      type:"array",
      dense:true,
      cellText:false,
      cellDates:false
    });

    let allSheets = {};

    wb.SheetNames.forEach(name=>{

      allSheets[name] =
        XLSX.utils.sheet_to_json(
          wb.Sheets[name],
          {
            header:1,
            defval:"",
            range:0
          }
        );

    });

    self.postMessage({
      success:true,
      allSheets
    });

  }catch(err){

    self.postMessage({
      success:false,
      error:String(err)
    });

  }

};