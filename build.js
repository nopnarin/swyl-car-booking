const fs = require('fs');
const path = require('path');

function bundle() {
  let indexContent = fs.readFileSync(path.join(__dirname, 'index.html'), 'utf8');
  
  // 1. ดึงไฟล์ย่อย <?!= include(...) ?> มารวมใน index.html
  const includeRegex = /<\?\!=\s*include\(['"\s]([^'"]+?)['"\s]\);?\s*\?>/g;
  let hasReplacements = true;
  
  while (hasReplacements) {
    hasReplacements = false;
    indexContent = indexContent.replace(includeRegex, (rawMatch, filename) => {
      hasReplacements = true;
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

  // 2. ดึงค่า Web App URL และรหัสลับจาก Vercel Environment Variables มาใส่ในหน้าเว็บ
  const gasWebAppUrl = process.env.GAS_WEB_APP_URL || '';
  const gasProxySecret = process.env.GAS_PROXY_SECRET || '';

  const proxyMockScript = `
  <!-- INJECTED BY VERCEL BUNDLER: GOOGLE APPS SCRIPT PROXY MOCK -->
  <script>
    if (typeof google === 'undefined') {
      console.log('ตรวจพบสภาพแวดล้อม Vercel: กำลังติดตั้งระบบสับเปลี่ยนคำขอ (GasRunner Proxy)...');
      const GAS_WEB_APP_URL = "${gasWebAppUrl}";
      const GAS_PROXY_SECRET = "${gasProxySecret}";

      class GasRunner {
        constructor(successCb = null, failCb = null) {
          this.successCb = successCb;
          this.failCb = failCb;
          
          return new Proxy(this, {
            get(target, prop) {
              // รองรับ Chaining ทุกรูปแบบ (withSuccessHandler, withFailureHandler, withUserObject)
              if (prop === 'withSuccessHandler') {
                return (cb) => new GasRunner(cb, target.failCb);
              }
              if (prop === 'withFailureHandler') {
                return (cb) => new GasRunner(target.successCb, cb);
              }
              if (prop === 'withUserObject') {
                return (obj) => target;
              }
              
              // ทำงานจริงเมื่อเรียกฟังก์ชัน API ฝั่ง Apps Script
              return function(...args) {
                console.log(\`กำลังเรียก API: \${prop}\`, args);
                if (!GAS_WEB_APP_URL) {
                  console.error('ยังไม่ได้ตั้งค่าตัวแปร GAS_WEB_APP_URL บน Vercel Settings!');
                  if (target.failCb) target.failCb(new Error('GAS_WEB_APP_URL is missing'));
                  return;
                }
                
                fetch(GAS_WEB_APP_URL, {
                  method: 'POST',
                  headers: {
                    'Content-Type': 'text/plain;charset=utf-8'
                  },
                  body: JSON.stringify({
                    action: prop,
                    args: args,
                    secret: GAS_PROXY_SECRET,
                    clientOrigin: window.location.origin
                  })
                })
                .then(res => res.json())
                .then(res => {
                  if (res.ok) {
                    if (target.successCb) target.successCb(res.data);
                  } else {
                    console.error(\`API หลังบ้านขัดข้อง [\${prop}]:\`, res.error);
                    if (target.failCb) target.failCb(new Error(res.error));
                  }
                })
                .catch(err => {
                  console.error(\`การเชื่อมต่อโครงข่ายขัดข้อง [\${prop}]:\`, err);
                  if (target.failCb) target.failCb(err);
                });
              }
            }
          });
        }
      }

      window.google = {
        script: {
          run: new GasRunner()
        }
      };
    }
  </script>
  `;

  // นำ Script ไปวางไว้ที่หลังแท็ก <head>
  if (indexContent.includes('<head>')) {
    indexContent = indexContent.replace('<head>', `<head>\\n${proxyMockScript}`);
  } else {
    indexContent = proxyMockScript + indexContent;
  }

  // 3. บันทึกไฟล์ผลลัพธ์ลงโฟลเดอร์ dist
  if (!fs.existsSync(path.join(__dirname, 'dist'))) {
    fs.mkdirSync(path.join(__dirname, 'dist'));
  }
  fs.writeFileSync(path.join(__dirname, 'dist', 'index.html'), indexContent, 'utf8');
  console.log('รวมไฟล์และฝังโครงสร้าง Proxy สำเร็จแล้ว!');
}

bundle();
