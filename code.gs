function autoFillApplication(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var templateSheet = ss.getSheetByName("입사지원서 양식"); 
    
    if (!templateSheet) return;

    var responses = e.values; 
    var timestamp = responses[0];     // A열: 제출시간
    var applicantName = responses[2]; // C열: 이름
    
    // 1. 템플릿 시트 복사 및 탭 이름 변경
    var dateStr = timestamp ? timestamp.split(" ")[0] : "날짜없음";
    var newSheetName = applicantName + " (" + dateStr + ")"; 
    var newSheet = templateSheet.copyTo(ss);
    newSheet.setName(newSheetName);
    
    // =========================================================
    // ✍️ 2. 데이터 매핑 시작
    // =========================================================

    // [기본 인적사항]
    newSheet.getRange("C10").setValue(responses[1] || ""); // B열 -> 이메일
    newSheet.getRange("B5").setValue(responses[2] || "");  // C열 -> 이름
    newSheet.getRange("B7").setValue(responses[3] || "");  // D열 -> 주소
    newSheet.getRange("F9").setValue(responses[4] || "");  // E열 -> 휴대전화
    newSheet.getRange("C9").setValue(responses[5] || "");  // F열 -> 비상연락처
    
    // [주요경력사항 1~10]
    var expStartRow = 13; 
    for (var i = 0; i < 10; i++) {
      var baseIdx = 7 + (i * 8); 
      if (responses[baseIdx]) {  
        newSheet.getRange("B" + (expStartRow + i)).setValue(responses[baseIdx] || "");     
        newSheet.getRange("C" + (expStartRow + i)).setValue(responses[baseIdx + 1] || ""); 
        newSheet.getRange("D" + (expStartRow + i)).setValue(responses[baseIdx + 2] || ""); 
        newSheet.getRange("E" + (expStartRow + i)).setValue(responses[baseIdx + 3] || ""); 
        newSheet.getRange("G" + (expStartRow + i)).setValue(responses[baseIdx + 4] || ""); 
        newSheet.getRange("H" + (expStartRow + i)).setValue(responses[baseIdx + 5] || ""); 
      }
    }

    // [자격/면허 1~10]
    var certStartRow = 24; 
    for (var i = 0; i < 10; i++) {
      var baseIdx = 86 + (i * 5); 
      if (responses[baseIdx]) { 
        newSheet.getRange("B" + (certStartRow + i)).setValue(responses[baseIdx] || "");     
        newSheet.getRange("C" + (certStartRow + i)).setValue(responses[baseIdx + 3] || ""); 
        newSheet.getRange("D" + (certStartRow + i)).setValue(responses[baseIdx + 1] || ""); 
        newSheet.getRange("G" + (certStartRow + i)).setValue(responses[baseIdx + 2] || ""); 
      }
    }

    // [교육활동사항 1~10]
    var eduStartRow = 35; 
    for (var i = 0; i < 10; i++) {
      var baseIdx = 136 + (i * 5); 
      if (responses[baseIdx]) {
        newSheet.getRange("B" + (eduStartRow + i)).setValue(responses[baseIdx] || "");     
        newSheet.getRange("C" + (eduStartRow + i)).setValue(responses[baseIdx + 1] || ""); 
        newSheet.getRange("F" + (eduStartRow + i)).setValue(responses[baseIdx + 3] || ""); 
        newSheet.getRange("G" + (eduStartRow + i)).setValue(responses[baseIdx + 2] || ""); 
      }
    }

    // =========================================================
    // 🚨 열 밀림 문제 수정 구간 
    // =========================================================

    // [<선택항목> 체크박스 처리] - GE열(186) 하나에 여러 응답이 뭉쳐서 들어옵니다.
    var selections = responses[186] || ""; 
    newSheet.getRange("E47").setValue(selections.indexOf("보훈보상") !== -1 ? "☑" : "☐"); 
    newSheet.getRange("E48").setValue(selections.indexOf("장애인 여부") !== -1 ? "☑" : "☐"); 
    newSheet.getRange("E49").setValue(selections.indexOf("복지론") !== -1 ? "☑" : "☐"); 
    newSheet.getRange("E50").setValue(selections.indexOf("저소득층") !== -1 ? "☑" : "☐"); 

    // [<자기소개서>] - 열 번호가 3칸씩 앞으로 당겨졌습니다.
    newSheet.getRange("C58").setValue(responses[188] || ""); // GG열: 성격의 장단점
    newSheet.getRange("C59").setValue(responses[189] || ""); // GH열: 주간이용시설
    newSheet.getRange("C60").setValue(responses[190] || ""); // GI열: 미션 비전
    newSheet.getRange("C61").setValue(responses[191] || ""); // GJ열: 지원 분야 경험
    newSheet.getRange("C62").setValue(responses[192] || ""); // GK열: 받고 싶은 지원
    newSheet.getRange("C63").setValue(responses[193] || ""); // GL열: 추가로 하고 싶은 말

    // [<개인정보동의서>] - 열 번호가 3칸씩 앞으로 당겨졌습니다.
    if (responses[194] && responses[194].indexOf("동의합니다") !== -1) { // GM열
      newSheet.getRange("C98").setValue("☑");
    } else {
      newSheet.getRange("C98").setValue("☐");
    }
    newSheet.getRange("G98").setValue(responses[195] || ""); // GN열: 동의 이름

  } catch (error) {
    console.error("오류가 발생했습니다: " + error.toString());
  }
}
