function syncKaizenMonthlyData() {
  try {
    const sourceFolderId = "1mLpC_kpuYy5GdtafExL9TEY4nd8kem1C";
    const targetSpreadsheetId = "1eeG8wA9YbCZfNv6qndDKa3vs7VKs2MT2fFG12Tk-At4";
    const sourceSheetName = "Kaizen提名与评选";
    const targetSheetName = "MasterData";
    const logSheetName = "Log";
    
    const currentDate = new Date();
    const lastMonth = new Date(currentDate.getFullYear(), currentDate.getMonth() - 1, 1);
    const lastMonthStr = Utilities.formatDate(lastMonth, "Asia/Shanghai", "yyyyMM");
    
    const folder = DriveApp.getFolderById(sourceFolderId);
    const files = folder.getFilesByName(lastMonthStr);
    
    if (!files.hasNext()) {
      throw new Error(`未找到上个月的文件: ${lastMonthStr}`);
    }
    
    const sourceFile = files.next();
    const sourceSpreadsheet = SpreadsheetApp.open(sourceFile);
    const sourceSheet = sourceSpreadsheet.getSheetByName(sourceSheetName);
    
    if (!sourceSheet) {
      const allSheets = sourceSpreadsheet.getSheets();
      throw new Error(`源文件中无法找到工作表: ${sourceSheetName}。可用工作表: ${allSheets.map(s => s.getName()).join(", ")}`);
    }
    
    const targetSpreadsheet = SpreadsheetApp.openById(targetSpreadsheetId);
    const targetSheet = targetSpreadsheet.getSheetByName(targetSheetName);
    const logSheet = targetSpreadsheet.getSheetByName(logSheetName);
    
    if (!targetSheet) {
      throw new Error(`无法找到目标工作表: ${targetSheetName}`);
    }
    if (!logSheet) {
      throw new Error(`无法找到日志工作表: ${logSheetName}`);
    }
    
    const lastRow = sourceSheet.getLastRow();
    const lastCol = sourceSheet.getLastColumn();
    
    if (lastRow < 2 || lastCol < 1) {
      throw new Error(`源工作表数据不足: 行数=${lastRow}, 列数=${lastCol}`);
    }
    
    const sourceData = sourceSheet.getRange(1, 1, lastRow, lastCol).getValues();
    const headerRow = sourceData[0];
    const excellentColIndex = 0;
    
    let codeColIndex = -1;
    for (let i = 0; i < headerRow.length; i++) {
      if (headerRow[i] === "编号") {
        codeColIndex = i;
        break;
      }
    }
    
    if (codeColIndex === -1) {
      throw new Error("源数据中未找到【编号】列");
    }
    
    const existingCodes = new Set();
    const targetLastRow = targetSheet.getLastRow();
    if (targetLastRow > 1) {
      const targetData = targetSheet.getRange(2, codeColIndex + 1, targetLastRow - 1, 1).getValues();
      for (let i = 0; i < targetData.length; i++) {
        if (targetData[i][0]) {
          existingCodes.add(targetData[i][0].toString().trim());
        }
      }
    }
    
    const filteredData = [];
    let duplicateCount = 0;
    for (let i = 1; i < sourceData.length; i++) {
      const cellValue = sourceData[i][excellentColIndex];
      const trimmedValue = cellValue ? cellValue.toString().trim() : "";
      
      if (trimmedValue === "优秀") {
        const code = sourceData[i][codeColIndex] ? sourceData[i][codeColIndex].toString().trim() : "";
        if (code && !existingCodes.has(code)) {
          filteredData.push(sourceData[i]);
        } else if (code) {
          duplicateCount++;
        }
      }
    }
    
    if (filteredData.length > 0) {
      const startRow = targetLastRow > 0 ? targetLastRow + 1 : 2;
      targetSheet.getRange(startRow, 1, filteredData.length, filteredData[0].length).setValues(filteredData);
    }
    
    const nowTime = formatVariableAsDateHms(new Date());
    const logMessage = [
      nowTime,
      "Kaizen优秀项目数据同步",
      `月份: ${lastMonthStr}; 新增: ${filteredData.length}条, 重复跳过: ${duplicateCount}条`,
      "成功",
      `从 ${lastMonthStr}/${sourceSheetName} 同步到 ${targetSheetName}`
    ];
    
    const logLastRow = logSheet.getLastRow();
    const logStartRow = logLastRow > 0 ? logLastRow + 1 : 2;
    
    if (logLastRow === 0) {
      logSheet.getRange(1, 1, 1, 5).setValues([["执行时间", "操作描述", "数据量", "状态", "详情"]]);
      logSheet.getRange("A1:E1").setFontWeight("bold");
    }
    
    logSheet.getRange(logStartRow, 1, 1, 5).setValues([logMessage]);
    
    return {
      status: "success",
      month: lastMonthStr,
      filtered: filteredData.length,
      message: "数据同步完成"
    };
    
  } catch (error) {
    try {
      const targetSpreadsheet = SpreadsheetApp.openById("1eeG8wA9YbCZfNv6qndDKa3vs7VKs2MT2fFG12Tk-At4");
      const logSheet = targetSpreadsheet.getSheetByName("Log");
      
      if (logSheet) {
        const nowTime = formatVariableAsDateHms(new Date());
        const logMessage = [
          nowTime,
          "Kaizen优秀项目数据同步",
          "0",
          "失败",
          `错误: ${error.message}`
        ];
        
        const logLastRow = logSheet.getLastRow();
        const logStartRow = logLastRow > 0 ? logLastRow + 1 : 2;
        
        if (logLastRow === 0) {
          logSheet.getRange(1, 1, 1, 5).setValues([["执行时间", "操作描述", "数据量", "状态", "详情"]]);
          logSheet.getRange("A1:E1").setFontWeight("bold");
        }
        
        logSheet.getRange(logStartRow, 1, 1, 5).setValues([logMessage]);
      }
    } catch (logError) {
      console.log("无法记录错误日志: " + logError.message);
    }
    
    throw error;
  }
}
