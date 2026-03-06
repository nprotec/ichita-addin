/* global document, Office, Word, FileReader, console */

Office.onReady((info) => {
  if (info.host === Office.HostType.Word) {
    document.getElementById("run-plugin").onclick = run;
  }
});

async function run() {
  const fileInput = document.getElementById("templateFile");
  const status = document.getElementById("status");

  status.style.color = "#0078d4";
  if (fileInput.files.length === 0) {
    status.innerText = "❌ กรุณาเลือกไฟล์ Template ก่อน";
    return;
  }

  status.innerText = "กำลังจัดรูปแบบเอกสาร...";

  const reader = new FileReader();
  reader.onload = async function (e) {
    const templateBase64 = e.target.result.split(',')[1];

    try {
      // --------------------------------------------------------
      // โซนของ Word.run: ใช้สำหรับจัดการเอกสาร 
      // --------------------------------------------------------
      await Word.run(async (context) => {
        const doc = context.document;
        
        // --- 1. เก็บเนื้อหาต้นฉบับ ---
        status.innerText = "1/5 กำลังเก็บเนื้อหาต้นฉบับ...";
        const originalOOXML = doc.body.getOoxml();
        await context.sync();

        // --- 2. สวม Template ---
        status.innerText = "2/5 กำลังโหลด Template...";
        doc.body.insertFileFromBase64(templateBase64, Word.InsertLocation.replace);
        await context.sync();

        // --- 3. ลบ Section 3 ทิ้ง และปรับแก้หน้ากระดาษ ---
        status.innerText = "3/5 จัดการหน้าอ้างอิง Style...";
        let templateSections = doc.sections;
        templateSections.load("items");
        await context.sync();

        if (templateSections.items.length >= 3) {
          
          // 3.1 โหลดตั้งค่าหน้ากระดาษของ Section 2 (เนื้อหา) มาเก็บไว้
          let sec2Setup = templateSections.items[1].pageSetup;
          sec2Setup.load(["bottomMargin", "topMargin", "leftMargin", "rightMargin", "pageWidth", "pageHeight", "orientation"]);
          await context.sync();

          // 3.2 นำตั้งค่าหน้ากระดาษไปทับ Section 3 เพื่อป้องกัน Word เพี้ยนตอนลบหน้า
          for (let i = 2; i < templateSections.items.length; i++) {
            let targetSetup = templateSections.items[i].pageSetup;
            targetSetup.bottomMargin = sec2Setup.bottomMargin;
            targetSetup.topMargin = sec2Setup.topMargin;
            targetSetup.leftMargin = sec2Setup.leftMargin;
            targetSetup.rightMargin = sec2Setup.rightMargin;
            targetSetup.pageWidth = sec2Setup.pageWidth;
            targetSetup.pageHeight = sec2Setup.pageHeight;
            targetSetup.orientation = sec2Setup.orientation;
            
            // เคลียร์ข้อความข้างในทิ้ง
            templateSections.items[i].body.clear();
          }
          await context.sync();

          // 3.3 ค้นหา "ตัวแบ่ง Section" (^b) แล้วลบทิ้งเพื่อกำจัดหน้าเปล่าออกไป
          let breaks = doc.body.search("^b");
          breaks.load("items");
          await context.sync();

          if (breaks.items.length > 1) {
            // ลบตั้งแต่รอยต่ออันที่ 2 เป็นต้นไป (รักษาอันแรกระหว่างหน้าปกกับเนื้อหาไว้)
            for (let i = breaks.items.length - 1; i >= 1; i--) {
              breaks.items[i].delete();
            }
            await context.sync();
          }
        }

        // --- 4. วางเนื้อหาหลักลงในจุด [CONTENT] ---
        status.innerText = "4/5 กำลังรวมเนื้อหา...";
        const searchResults = doc.body.search("[CONTENT]", { matchCase: false });
        searchResults.load("items");
        await context.sync();

        if (searchResults.items.length > 0) {
          searchResults.items[0].insertOoxml(originalOOXML.value, Word.InsertLocation.replace);
        } else {
          doc.body.insertOoxml(originalOOXML.value, Word.InsertLocation.end);
        }
        await context.sync();

        // --- 5. จัดรูปแบบ Style ---
        status.innerText = "5/5 กำลังจัดสไตล์ตัวอักษรและตาราง...";
        
        let finalSections = doc.sections;
        finalSections.load("items");
        await context.sync();

        for (let s = 1; s < finalSections.items.length; s++) {
          let sectionBody = finalSections.items[s].body;

          // ====== 5.1 จัดรูปแบบข้อความปกติ ======
          let paras = sectionBody.paragraphs;
          paras.load("items");
          await context.sync();

          for (let p = 0; p < paras.items.length; p++) {
            paras.items[p].parentTableOrNullObject.load("isNullObject");
          }
          await context.sync();

          for (let p = 0; p < paras.items.length; p++) {
            let para = paras.items[p];
            let text = para.text.trim();

            if (text.length > 0 && para.parentTableOrNullObject.isNullObject) {
              try {
                if (/^\d+\.\d+/.test(text)) {
                  para.style = "ICHITA-Heading_2";
                } else if (/^\d+\./.test(text)) {
                  para.style = "ICHITA-Heading_1";
                } else {
                  para.style = "ICHITA-Normal";
                }
              } catch (e) {}
            }
          }

          // ====== 5.2 จัดรูปแบบตาราง ======
          let tables = sectionBody.tables;
          tables.load("items");
          await context.sync();

          for (let t = 0; t < tables.items.length; t++) {
            let table = tables.items[t];
            
            try {
              table.style = "ICHITA-Table_1"; 
              table.autoFitWindow();
            } catch (e) {}

            let rows = table.rows;
            rows.load("items");
            await context.sync();

            for (let r = 0; r < rows.items.length; r++) {
              let cells = rows.items[r].cells;
              cells.load("items");
              await context.sync();

              for (let c = 0; c < cells.items.length; c++) {
                let cellParas = cells.items[c].body.paragraphs;
                cellParas.load("items");
                await context.sync();

                for (let cp = 0; cp < cellParas.items.length; cp++) {
                  try {
                    if (r === 0) {
                      cellParas.items[cp].style = "ICHITA-Heading_Table"; 
                    } else {
                      cellParas.items[cp].style = "ICHITA-Normal"; 
                    }
                  } catch (e) {}
                }
              }
            }
          }
        }
        await context.sync();

        // ====== 5.3 เก็บกวาดบรรทัดสุดท้ายของเอกสาร ======
        let docParas = doc.body.paragraphs;
        docParas.load("items");
        await context.sync();

        if (docParas.items.length > 0) {
          try {
            let lastPara = docParas.items[docParas.items.length - 1];
            lastPara.style = "ICHITA-Normal";
          } catch (e) {}
        }
        await context.sync();
      }); 

      // --------------------------------------------------------
      // โซนของ UI Taskpane: แจ้งเตือนแบบนุ่มนวล
      // --------------------------------------------------------
      status.innerText = "✅ สำเร็จ! เอกสารสมบูรณ์แบบแล้ว";
      status.style.color = "green";

    } catch (error) {
      console.error(error);
      
      let errorMessage = error instanceof Error ? error.message : "เกิดข้อผิดพลาดที่ไม่ทราบสาเหตุ";
      
      status.innerText = "❌ เกิดข้อผิดพลาด: " + errorMessage;
      status.style.color = "red";
    }
  };
  
  reader.readAsDataURL(fileInput.files[0]);
}