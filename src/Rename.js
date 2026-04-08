const fs = require('fs');
const path = require('path');
const xlsx = require('xlsx');

// ================= 配置区域 =================
// Excel 文件的路径
const EXCEL_PATH = '/Users/teacher/Desktop/pdf_command/node重命名文件/output/rename_map_excel2026年04月08日21时29分34秒549.xlsx'; 

// 需要重命名的 PDF 文件所在的目录
const TARGET_DIR = '/Users/teacher/Downloads/百度网盘下载/数据化交付单线图整理'; 

// Excel 中列的对应关系（根据你的截图）
const COL_OLD_NAME = '名称(短名称)'; // B列的表头
const COL_NEW_NAME = '新名称(匹配结果)'; // C列的表头
// ===========================================

function startRename() {
    // 1. 检查文件和目录是否存在
    if (!fs.existsSync(EXCEL_PATH)) {
        console.error(`❌ 错误：未找到 Excel 文件 -> ${EXCEL_PATH}`);
        return;
    }
    if (!fs.existsSync(TARGET_DIR)) {
        console.error(`❌ 错误：未找到目标文件夹 -> ${TARGET_DIR}`);
        return;
    }

    // 2. 读取 Excel 数据
    console.log('📖 正在读取 Excel 数据...');
    const workbook = xlsx.readFile(EXCEL_PATH);
    const sheetName = workbook.SheetNames[0]; // 默认读取第一个工作表
    const worksheet = workbook.Sheets[sheetName];
    
    // 将 sheet 转为 JSON 数组，方便查找
    // defval: "" 确保空单元格也是空字符串而不是 undefined
    const jsonData = xlsx.utils.sheet_to_json(worksheet, { defval: "" });

    // 创建一个 Map 以加快查找速度：Key=旧名称, Value=新名称
    const renameMap = new Map();
    jsonData.forEach(row => {
        const oldName = String(row[COL_OLD_NAME]).trim();
        const newName = String(row[COL_NEW_NAME]).trim();
        
        if (oldName) {
            renameMap.set(oldName, newName);
        }
    });

    console.log(`✅ Excel 加载完成，共找到 ${renameMap.size} 条映射规则。`);

    // 3. 读取目标目录下的文件
    fs.readdir(TARGET_DIR, (err, files) => {
        if (err) {
            console.error('❌ 读取目录失败:', err);
            return;
        }

        // 过滤出 PDF 文件
        const pdfFiles = files.filter(file => path.extname(file).toLowerCase() === '.pdf');

        console.log(`📂 发现 ${pdfFiles.length} 个 PDF 文件，开始处理...`);

        let countRenamed = 0;
        let countSkipped = 0;

        pdfFiles.forEach(fileName => {
            // 去掉 .pdf 后缀，用于匹配 Excel 中的名称
            const nameWithoutExt = path.parse(fileName).name;

            // 在 Excel 数据中查找对应的新名称
            if (renameMap.has(nameWithoutExt)) {
                const targetNewName = renameMap.get(nameWithoutExt);

                if (targetNewName) {
                    // === 执行重命名 ===
                    const oldPath = path.join(TARGET_DIR, fileName);
                    const newPath = path.join(TARGET_DIR, targetNewName + '.pdf');

                    // 检查新文件名是否已存在，避免报错
                    if (fs.existsSync(newPath)) {
                        console.warn(`⚠️ 跳过 (目标已存在): ${fileName} -> ${targetNewName}.pdf`);
                    } else {
                        fs.renameSync(oldPath, newPath);
                        console.log(`✅ 重命名成功: ${fileName} -> ${targetNewName}.pdf`);
                        countRenamed++;
                    }
                } else {
                    // Excel 中有记录，但新名称列为空
                    console.log(`➖ 保持原名 (新名称为空): ${fileName}`);
                    countSkipped++;
                }
            } else {
                // Excel 中找不到对应的记录
                // console.log(`❓ 未找到匹配项 (保持原名): ${fileName}`);
            }
        });

        console.log('--------------------------------');
        console.log(`🎉 处理完成！重命名: ${countRenamed} 个, 保持不变: ${countSkipped} 个`);
    });
}

startRename();