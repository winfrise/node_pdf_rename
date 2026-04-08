const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');
const dayjs = require('dayjs');

// ================= 配置区域 =================
// 修改这里：填写你要读取的文件夹路径
// 如果是当前目录下的某个文件夹，可以使用相对路径，例如 './pdf_folder'
const FOLDER_PATH = '/Users/teacher/Downloads/百度网盘下载/数据化交付单线图整理';         // 修改这里：输出的 Excel 文件名

const outputExcelName = `pdf_list_${dayjs().format('YYYY年MM月DD日HH时mm分ss秒SSS')}.xlsx`;
const OUTPUT_FILE =  path.join(process.cwd(), './output', outputExcelName);

// ===========================================

async function generateExcelFromPdfs() {
    try {
        // 1. 读取文件夹内容
        const files = await fs.promises.readdir(FOLDER_PATH);

        // 2. 筛选 PDF 文件 (忽略大小写)
        const pdfFiles = files.filter(file => {
            return path.extname(file).toLowerCase() === '.pdf';
        });

        if (pdfFiles.length === 0) {
            console.log('⚠️ 该文件夹下没有找到 PDF 文件。');
            return;
        }

        console.log(`✅ 找到 ${pdfFiles.length} 个 PDF 文件，正在生成 Excel...`);

        // 3. 创建 Excel 工作簿
        const workbook = new ExcelJS.Workbook();
        const worksheet = workbook.addWorksheet('PDF 文件列表');

        // 4. 添加表头 (可选)
        worksheet.columns = [
            { header: '序号', key: 'id', width: 10 },
            { header: '文件名', key: 'fileName', width: 50 },
            { header: '短名称', key: 'nameWithoutExt', width: 50}
        ];

        // 5. 添加数据行
        pdfFiles.forEach((fileName, index) => {
            const nameWithoutExt = path.parse(fileName).name; // 使用 path.parse 去掉后缀名
            worksheet.addRow({
                id: index + 1,
                fileName: fileName,
                nameWithoutExt: nameWithoutExt
            });
        });

        // 6. 写入文件
        await workbook.xlsx.writeFile(OUTPUT_FILE);

        console.log(`🎉 成功！Excel 文件已生成：${OUTPUT_FILE}`);

    } catch (err) {
        console.error('❌ 发生错误：', err);
    }
}

// 执行函数
generateExcelFromPdfs();