const Exceljs=require('exceljs');
async function writeExcelTest(searchText,replaceText,change,FilePath){
    
const workbook=new Exceljs.Workbook();
await workbook.xlsx.readFile(FilePath);
const workSheet=workbook.getWorksheet('Sheet1');
const output=await readExcel(workSheet,searchText);
const cell=workSheet.getCell(output.row,output.col+change.colChange);
cell.value=replaceText;
await workbook.xlsx.writeFile((FilePath));
}

async function readExcel(workSheet,searchText){
    let output={row:-1,col:-1};
    workSheet.eachRow((row,rowNumber)=>{
    row.eachCell((cell,colNumber)=>{
       if(cell.value==searchText){
        output.row=rowNumber;
        output.col=colNumber;
       };
   
})
})
return output;
}
//update mango price to 350
writeExcelTest('Mango',350,{rowChange:0,colChange:2},"C:/Users/sreek/OneDrive/Documents/ExcelDownloadTest.xlsx");
