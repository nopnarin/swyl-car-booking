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
      console.log('ตรวจพบสภาพแวดล้อม Vercel: กำลังจำลองระบบ google.script.run...');
      const GAS_WEB_APP_URL = "${gasWebAppUrl}";
      const GAS_PROXY_SECRET = "${gasProxySecret}";

      window.google = {
        script: {
          run: {
            withFailureHandler: function(failCb) {
              return {
                withSuccessHandler: function(successCb) {
                  return new Proxy({}, {
                    get(target, methodName) {
                      return function(...args) {
                        console.log(\`กำลังส่ง API ไปยังหลังบ้าน [Action: \${methodName}]\`, args);
                        if (!GAS_WEB_APP_URL) {
                          console.error('ยังไม่ได้ตั้งค่าตัวแปร GAS_WEB_APP_URL บน Vercel Settings!');
                          if (failCb) failCb(new Error('GAS_WEB_APP_URL is missing'));
                          return;
                        }
                        
                        fetch(GAS_WEB_APP_URL, {
                          method: 'POST',
                          headers: {
                            'Content-Type': 'text/plain;charset=utf-8'
                          },
                          body: JSON.stringify({
                            action: methodName,
                            args: args,
                            secret: GAS_PROXY_SECRET,
                            clientOrigin: window.location.origin
                          })
                        })
                        .then(res => res.json())
                        .then(res => {
                          if (res.ok) {
                            if (successCb) successCb(res.data);
                          } else {
                            console.error(\`API หลังบ้านเกิดข้อผิดพลาด [\${methodName}]:\`, res.error);
                            if (failCb) failCb(new Error(res.error));
                          }
                        })
                        .catch(err => {
                          console.error(\`การเชื่อมต่อโครงข่ายขัดข้อง [\${methodName}]:\`, err);
                          if (failCb) failCb(err);
                        });
                      }
                    }
                  });
                }
              };
            },
            withSuccessHandler: function(successCb) {
              return this.withFailureHandler(null).withSuccessHandler(successCb);
            }
          }
        }
      };
    }
  </script>
  `;

  // นำ Script จำลองระบบไปวางไว้หลังแท็ก <head> ของ index.html เพื่อให้เริ่มทำงานก่อนสคริปต์อื่น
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
  console.log('รวมไฟล์และฝัง Proxy สำเร็จ! เขียนไฟล์ลง dist/index.html เรียบร้อย');
}

bundle();
