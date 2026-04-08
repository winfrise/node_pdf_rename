const ExcelJS = require('exceljs');
const fs = require('fs');
const path = require('path');
const dayjs = require('dayjs');

// ==========================================
// ⚙️ 配置区域 (请根据实际情况修改)
// ==========================================

// 1. 输入文件路径
// const INPUT_FILE_1 = './list_source.xlsx'; // 图1：包含“短名称”的文件
// const INPUT_FILE_2 = './pipe_target.xlsx'; // 图2：包含“管道编号”的文件
const INPUT_FILE_1 = '/Users/teacher/Desktop/pdf_command/node重命名文件/output/pdf_list_2026年04月08日21时28分54秒392.xlsx'
const INPUT_FILE_2 = '/Users/teacher/Downloads/百度网盘下载/数字化交付- 焊缝数据反再东(04.5修改).xlsx'

const outputExcelName = `rename_map_excel${dayjs().format('YYYY年MM月DD日HH时mm分ss秒SSS')}.xlsx`;
const OUTPUT_FILE = path.join(process.cwd(), './output', outputExcelName)


// 3. 列名配置 (必须与Excel第一行的文字完全一致)
const COL_SHORT_NAME = '短名称';   // 图1中的列头
const COL_PIPE_CODE = '管道编号'; // 图2中的列头

// ==========================================

async function run() {
    // 检查文件是否存在
    if (!fs.existsSync(INPUT_FILE_1) || !fs.existsSync(INPUT_FILE_2)) {
        console.error('❌ 错误：找不到输入文件，请检查文件名或路径。');
        return;
    }

    console.log('🚀 开始处理...');
    const workbook = new ExcelJS.Workbook();

    try {
        // 1. 读取两个Excel文件
        await workbook.xlsx.readFile(INPUT_FILE_1);
        const ws1 = workbook.worksheets[0]; // 默认读取第一个Sheet

        const workbook2 = new ExcelJS.Workbook();
        await workbook2.xlsx.readFile(INPUT_FILE_2);
        const ws2 = workbook2.worksheets[0];

        // 2. 安全获取列索引 (防止列名写错导致的 Out of bounds)
        const getColIndex = (worksheet, headerName) => {
            let colNum = 0;
            worksheet.getRow(1).eachCell((cell, number) => {
                if (cell.value === headerName) {
                    colNum = number;
                }
            });
            return colNum;
        };

        const idxShortName = getColIndex(ws1, COL_SHORT_NAME);
        const idxPipeCode = getColIndex(ws2, COL_PIPE_CODE);

        if (idxShortName === 0) throw new Error(`在文件1中未找到列名: "${COL_SHORT_NAME}"`);
        if (idxPipeCode === 0) throw new Error(`在文件2中未找到列名: "${COL_PIPE_CODE}"`);

        console.log(`✅ 列索引检测正常: ${COL_SHORT_NAME} -> ${idxShortName}, ${COL_PIPE_CODE} -> ${idxPipeCode}`);

        // 3. 提取图2的数据到内存 (优化性能，避免双重循环读文件)
        const pipeList = [];
        ws2.eachRow((row, rowNumber) => {
            if (rowNumber === 1) return; // 跳过表头
            const val = row.getCell(idxPipeCode).value;
            if (val) pipeList.push(String(val).trim());
        });
        console.log(`📚 已从图2加载 ${pipeList.length} 条管道编号`);

        // 4. 创建结果工作簿
        const resultWb = new ExcelJS.Workbook();
        const resultWs = resultWb.addWorksheet('匹配结果');

        // 添加结果表头
        resultWs.columns = [
            { header: '序号', key: 'id', width: 10 },
            { header: '名称(短名称)', key: 'shortName', width: 30 },
            { header: '新名称(匹配结果)', key: 'newName', width: 40 }
        ];

        // 5. 遍历图1进行匹配
        let matchCount = 0;

        ws1.eachRow((row, rowNumber) => {
            if (rowNumber === 1) return; // 跳过表头

            // 获取短名称
            const shortNameCell = row.getCell(idxShortName);
            const shortName = shortNameCell.value ? String(shortNameCell.value).trim() : '';

            if (!shortName) return;

            // 核心逻辑：查找以 shortName 开头的新名称
            // 注意：根据你的需求，是用“新名称”去匹配“短名称”的前缀
            let found = pipeList.find(newName => newName.startsWith(shortName));

            // 是否跳过未找到
            const skipNoFound = false

            if (!skipNoFound || found) {
                resultWs.addRow({
                    id: rowNumber - 1, // 简单计算序号
                    shortName: shortName,
                    newName: found
                });
                matchCount++;
            }
        });

        // 6. 写入文件
        await resultWb.xlsx.writeFile(OUTPUT_FILE);
        console.log('--------------------------------');
        console.log(`🎉 任务完成！`);
        console.log(`📊 共找到匹配项: ${matchCount} 条`);

    } catch (error) {
        console.error('❌ 发生错误:', error.message);
        // 如果是 Out of bounds 错误，提示用户检查列名
        if (error.message.includes('Out of bounds')) {
            console.error('💡 提示：请检查 Excel 表头是否为空，或者配置的列名是否正确。');
        }
    }
}

run();