const fs = require('fs');
const path = require('path');

function bundle() {
  let indexContent = fs.readFileSync(path.join(__dirname, 'index.html'), 'utf8');
  
  // ค้นหาแท็ก <?!= include('Filename'); ?> หรือ <?!= include("Filename"); ?>
  const includeRegex = /<\?\!=\s*include\(['"\s]([^'"]+?)['"\s]\);?\s*\?>/g;
  
  let hasReplacements = true;
  
  while (hasReplacements) {
    hasReplacements = false;
    indexContent = indexContent.replace(includeRegex, (rawMatch, filename) => {
      hasReplacements = true;
      // เติม .html หากไม่มี
      if (!filename.endsWith('.html')) {
        filename += '.html';
      }
      const filePath = path.join(__dirname, filename);
      if (fs.existsSync(filePath)) {
        console.log(`กำลังรวมไฟล์: ${filename}`);
        return fs.readFileSync(filePath, 'utf8');
      } else {
        console.warn(`คำเตือน: ไม่พบไฟล์ ${filename}`);
        return `<!-- ไม่พบไฟล์: ${filename} -->`;
      }
    });
    
    if (!indexContent.match(includeRegex)) {
      break;
    }
  }
  
  // สร้างโฟลเดอร์สำหรับผลลัพธ์
  if (!fs.existsSync(path.join(__dirname, 'dist'))) {
    fs.mkdirSync(path.join(__dirname, 'dist'));
  }
  fs.writeFileSync(path.join(__dirname, 'dist', 'index.html'), indexContent, 'utf8');
  console.log('รวมไฟล์สำเร็จ! ผลลัพธ์ถูกสร้างไว้ที่ dist/index.html');
}

bundle();
