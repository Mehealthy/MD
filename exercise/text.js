// JSON.parse()	用于将一个 JSON 字符串转换为 JavaScript 对象。
// JSON.stringify()	用于将 JavaScript 值转换为 JSON 字符串。

// -g的 是无法require的 只有项目内局部安装的模块才可以require。
// var fs = require("fs");

// 异步读取
// fs.readFile('./exercise/1.json', function (err, data) {
//    if (err) {
//        return console.error(err);
//    }
//    console.log("异步读取: " +JSON.parse(data.toString()));
// });

// 从node.js 14版及以上版本中，require作为COMMONJS的一个命令已不再直接支持使用，所以我们需要导入createRequire命令才可以
import { createRequire } from 'module';
const require = createRequire(import.meta.url);

let fs = require('fs');

const ExcelJS = require('exceljs');

// import { readFileSync } from 'fs';

// import { Workbook } from 'exceljs';

const workbook = new ExcelJS.Workbook();
const worksheet = workbook.addWorksheet('密评八千题');
worksheet.columns = [
    { header: '题型', key: 'typeStr', width: 8 },
    { header: '题号', key: 'mark', width: 5 },
    { header: '章节', key: 'category', width: 10 },
    { header: '题目', key: 'name', width: 20 },
    { header: '答案', key: 'answer', width: 5 },
    { header: '选项A', key: 'optionsListA', width: 6 },
    { header: '选项B', key: 'optionsListB', width: 6 },
    { header: '选项C', key: 'optionsListC', width: 6 },
    { header: '选项D', key: 'optionsListD', width: 6 },
    { header: '选项E', key: 'optionsListE', width: 6 },
    { header: '选项F', key: 'optionsListF', width: 6 },
    { header: '解析', key: 'desc', width: 200 }
];



for (let index = 1; index <= 43; index++) {
    let stringfs = './exercise/' + index + '.json';
    // 同步读取
    var data = fs.readFileSync(stringfs);
    var dataMain = JSON.parse(data.toString()).data.data
    console.log(index+'-------------------------')

    dataMain.forEach(element => {
        console.log(element.id)
        if (element.optionsList.length == 2) {
            worksheet.addRow({
                typeStr: element.typeStr,
                mark: element.mark,
                category: element.category,
                name: element.name,
                answer: element.answer,
                optionsListA: element.optionsList[0].name,
                optionsListB: element.optionsList[1].name,
                desc: element.desc
            });
        }else if (element.optionsList.length == 3) {
            worksheet.addRow({
                typeStr: element.typeStr,
                mark: element.mark,
                category: element.category,
                name: element.name,
                answer: element.answer,
                optionsListA: element.optionsList[0].name,
                optionsListB: element.optionsList[1].name,
                optionsListC: element.optionsList[2].name,
                desc: element.desc
            });
        } else if (element.optionsList.length == 4) {
            worksheet.addRow({
                typeStr: element.typeStr,
                mark: element.mark,
                category: element.category,
                name: element.name,
                answer: element.answer,
                optionsListA: element.optionsList[0].name,
                optionsListB: element.optionsList[1].name,
                optionsListC: element.optionsList[2].name,
                optionsListD: element.optionsList[3].name,
                desc: element.desc
            });
        }else if (element.optionsList.length == 5) {
            worksheet.addRow({
                typeStr: element.typeStr,
                mark: element.mark,
                category: element.category,
                name: element.name,
                answer: element.answer,
                optionsListA: element.optionsList[0].name,
                optionsListB: element.optionsList[1].name,
                optionsListC: element.optionsList[2].name,
                optionsListD: element.optionsList[3].name,
                optionsListE: element.optionsList[4].name,
                desc: element.desc
            });
        }else if (element.optionsList.length == 6) {
            worksheet.addRow({
                typeStr: element.typeStr,
                mark: element.mark,
                category: element.category,
                name: element.name,
                answer: element.answer,
                optionsListA: element.optionsList[0].name,
                optionsListB: element.optionsList[1].name,
                optionsListC: element.optionsList[2].name,
                optionsListD: element.optionsList[3].name,
                optionsListE: element.optionsList[4].name,
                optionsListF: element.optionsList[5].name,
                desc: element.desc
            });
        }else{
            console.log(element.toString())
        }

    });
}




// 保存文件
await workbook.xlsx.writeFile('./密评八千题.xlsx');
