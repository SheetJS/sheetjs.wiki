Limits: this code assumes that the column names are unique and are the first row of the spreadsheet

    var fs = require('fs');
    var XLSX = require('xlsx');
    function process_RS(stream/*:ReadStream*/, cb/*:(wb:Workbook)=>void*/)/*:void*/{
    var buffers = [];
    stream.on('data', function(data) { buffers.push(data); });
    stream.on('end', function() {
        var buffer = Buffer.concat(buffers);
        var workbook = XLSX.read(buffer, {type:"buffer"});
    
        /* DO SOMETHING WITH workbook IN THE CALLBACK */
        cb(workbook);
    });
    }

    function NumToCol(num) {
        for (var ret = '', a = 1, b = 26; (num -= a) >= 0; a = b, b *= 26) {
        ret = String.fromCharCode(parseInt((num % b) / a) + 65) + ret;
        }
        return ret;
    }

    function ColToNum(val){
        var base = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', i, j, result = 0;
        for (i = 0, j = val.length - 1; i < val.length; i += 1, j -= 1) {
            result += Math.pow(base.length, j) * (base.indexOf(val[i]) + 1);
        }
        return result;
    };

    function update_sheet_range(ws) {
        var range = {s:{r:Infinity, c:Infinity},e:{r:0,c:0}};
        Object.keys(ws).filter(function(x) { return x.charAt(0) != "!"; }).map(XLSX.utils.decode_cell).forEach(function(x) {
        range.s.c = Math.min(range.s.c, x.c); range.s.r = Math.min(range.s.r, x.r);
        range.e.c = Math.max(range.e.c, x.c); range.e.r = Math.max(range.e.r, x.r);
        });
        ws['!ref'] = XLSX.utils.encode_range(range);
    }

    function handle_workbook(workbook, resolve){
        let result=[];
        for (let i=0; i<workbook.SheetNames.length; i++)
        {
            let sheet=workbook.Sheets[workbook.SheetNames[i]];
            update_sheet_range(sheet);
            let range=sheet['!ref']
            if (!range)
            {
                throw new Error(workbook.SheetNames[i]+" is empty");
            }
            let rangeSplit=range.split(':');
            let rangeFrom=rangeSplit[0];
            let rangeTo=rangeSplit[1];
            let Col_Reg=RegExp("[A-Z]+");
            let colFrom=Col_Reg.exec(rangeFrom)[0];
            let colTo=Col_Reg.exec(rangeTo)[0];
        
            let Row_Reg=RegExp("[0-9]+");
            let rowFrom=Row_Reg.exec(rangeFrom)[0];
            let rowTo=Row_Reg.exec(rangeTo)[0];
            let columns=[null]
            for (let j=ColToNum(colFrom); j<=ColToNum(colTo); j++)
            {
                let index=NumToCol(j)+1;
                let data=sheet[index];
                if (data)
                {
                    columns.push(data.v);
                }
            }
            let table=[];
            for (let i=parseInt(rowFrom)+1; i<=parseInt(rowTo); i++)
            {
                let row={};
                for (let j=ColToNum(colFrom); j<=ColToNum(colTo); j++)
                {
                    let index=NumToCol(j)+i.toString();
                    let data=sheet[index];
                    if (data)
                    {
                        row[columns[j]]=data.v;
                    }
                }
                table.push(row);
            }
            result.push(table);
        }
        resolve(result);
    }

    function asyncReadExcel(filename)
    {
        return new Promise((resolve, reject)=>{
            ReadExcel(filename, resolve, reject);
        })
    }


    function ReadExcel(filename, resolve, reject)
    {
        try{
            process_RS(fs.createReadStream(filename), (wb)=>handle_workbook(wb,resolve));
        }
        catch(e)
        {
            if (reject)
            {
                reject(e);
            }
            console.log(e);
        }
    }

    module.exports.ReadExcel=ReadExcel;
    module.exports.asyncReadExcel=asyncReadExcel;