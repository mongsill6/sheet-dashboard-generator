/**
 * Sheet Dashboard Generator
 * 시트 데이터를 자동으로 분석하여 차트 + 대시보드 시트를 생성합니다.
 * 
 * @author mongsill6
 * @license MIT
 */

// ─── 메뉴 ───────────────────────────────────────────

function onOpen() {
  SpreadsheetApp.getUi().createMenu('📊 대시보드')
    .addItem('🚀 전체 대시보드 생성', 'generateAllDashboards')
    .addItem('📄 현재 시트 대시보드', 'generateCurrentDashboard')
    .addSeparator()
    .addItem('⏰ 자동 갱신 켜기', 'enableAutoRefresh')
    .addItem('⏹ 자동 갱신 끄기', 'disableAutoRefresh')
    .addSeparator()
    .addItem('🗑 대시보드 모두 삭제', 'removeAllDashboards')
    .addToUi();
}

// ─── 메인 함수 ──────────────────────────────────────

/**
 * 모든 데이터 시트에 대해 대시보드를 생성합니다.
 */
function generateAllDashboards() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets().filter(s => !isExcludedSheet_(s.getName()));
  
  if (sheets.length === 0) {
    SpreadsheetApp.getUi().alert('대시보드를 생성할 데이터 시트가 없습니다.');
    return;
  }

  let count = 0;
  sheets.forEach(sheet => {
    try {
      generateDashboardForSheet_(ss, sheet);
      count++;
    } catch (e) {
      Logger.log(`시트 "${sheet.getName()}" 처리 실패: ${e.message}`);
    }
  });

  SpreadsheetApp.getUi().alert(`✅ ${count}개 시트의 대시보드를 생성했습니다.`);
}

/**
 * 현재 활성 시트의 대시보드를 생성합니다.
 */
function generateCurrentDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();

  if (isExcludedSheet_(sheet.getName())) {
    SpreadsheetApp.getUi().alert('이 시트는 대시보드 생성 대상이 아닙니다.');
    return;
  }

  generateDashboardForSheet_(ss, sheet);
  SpreadsheetApp.getUi().alert(`✅ "${sheet.getName()}" 대시보드를 생성했습니다.`);
}

// ─── 대시보드 생성 ──────────────────────────────────

/**
 * 개별 시트의 대시보드를 생성합니다.
 */
function generateDashboardForSheet_(ss, sourceSheet) {
  const name = sourceSheet.getName();
  const dashName = CONFIG.DASHBOARD_PREFIX + name;
  const data = sourceSheet.getDataRange().getValues();

  if (data.length < 2) return; // 헤더+데이터 최소 2행

  const headers = data[0];
  const bodyData = data.slice(1);

  // 기존 대시보드 삭제 후 재생성
  const existing = ss.getSheetByName(dashName);
  if (existing) ss.deleteSheet(existing);

  const dash = ss.insertSheet(dashName);

  // 타이틀
  dash.getRange('A1').setValue(`📊 ${name} 대시보드`)
    .setFontSize(16).setFontWeight('bold');
  dash.getRange('A2').setValue(`마지막 갱신: ${new Date().toLocaleString('ko-KR')}`)
    .setFontColor('#666666').setFontSize(9);

  let currentRow = 4;

  // 1) KPI 요약
  if (CONFIG.KPI.ENABLED) {
    currentRow = writeKpiSummary_(dash, headers, bodyData, currentRow);
    currentRow += 2;
  }

  // 2) 숫자 컬럼 분석 및 차트 생성
  const analysis = analyzeColumns_(headers, bodyData);
  currentRow = createCharts_(dash, sourceSheet, headers, bodyData, analysis, currentRow);

  // 3) 조건부 서식 적용 (원본 시트)
  if (CONFIG.CONDITIONAL_FORMAT.ENABLED) {
    applyConditionalFormatting_(sourceSheet, headers, bodyData);
  }

  // 대시보드 시트 정리
  dash.setColumnWidth(1, 300);
  dash.autoResizeColumns(2, Math.min(headers.length, 10));
}

// ─── KPI 요약 ───────────────────────────────────────

function writeKpiSummary_(dash, headers, bodyData, startRow) {
  const numericCols = getNumericColumnIndices_(headers, bodyData);
  if (numericCols.length === 0) return startRow;

  // 헤더
  dash.getRange(startRow, 1).setValue('📈 KPI 요약').setFontSize(13).setFontWeight('bold');
  startRow++;

  const kpiHeaders = ['지표', ...CONFIG.KPI.LABELS];
  const headerRange = dash.getRange(startRow, 1, 1, kpiHeaders.length);
  headerRange.setValues([kpiHeaders])
    .setBackground(CONFIG.KPI.HEADER_COLOR)
    .setFontColor(CONFIG.KPI.HEADER_FONT_COLOR)
    .setFontWeight('bold');
  startRow++;

  numericCols.forEach(colIdx => {
    const values = bodyData.map(r => r[colIdx]).filter(v => typeof v === 'number' && !isNaN(v));
    if (values.length === 0) return;

    const sum = values.reduce((a, b) => a + b, 0);
    const avg = sum / values.length;
    const max = Math.max(...values);
    const min = Math.min(...values);

    dash.getRange(startRow, 1, 1, 5).setValues([[
      headers[colIdx],
      Math.round(sum * 100) / 100,
      Math.round(avg * 100) / 100,
      max,
      min
    ]]);
    
    // 숫자 포맷
    dash.getRange(startRow, 2, 1, 4).setNumberFormat('#,##0.##');
    startRow++;
  });

  return startRow;
}

// ─── 컬럼 분석 ──────────────────────────────────────

function analyzeColumns_(headers, bodyData) {
  const result = { dateCol: -1, categoryCols: [], numericCols: [] };

  headers.forEach((h, i) => {
    const lower = String(h).toLowerCase();

    // 날짜 컬럼 감지
    if (result.dateCol === -1 && CONFIG.CHART.DATE_PATTERNS.some(p => lower.includes(p))) {
      result.dateCol = i;
      return;
    }
    if (result.dateCol === -1 && bodyData.length > 0 && bodyData[0][i] instanceof Date) {
      result.dateCol = i;
      return;
    }

    // 숫자 컬럼
    const numCount = bodyData.filter(r => typeof r[i] === 'number').length;
    if (numCount > bodyData.length * 0.7) {
      result.numericCols.push(i);
      return;
    }

    // 카테고리 컬럼
    if (CONFIG.CHART.CATEGORY_PATTERNS.some(p => lower.includes(p))) {
      result.categoryCols.push(i);
    }
  });

  // 카테고리가 없으면 첫 번째 문자열 컬럼 사용
  if (result.categoryCols.length === 0 && result.dateCol === -1) {
    const strCol = headers.findIndex((_, i) => 
      bodyData.filter(r => typeof r[i] === 'string').length > bodyData.length * 0.5
    );
    if (strCol >= 0) result.categoryCols.push(strCol);
  }

  return result;
}

/**
 * 차트 타입을 자동 선택합니다.
 */
function selectChartType_(analysis, bodyData) {
  if (analysis.dateCol >= 0) return Charts.ChartType.LINE;
  if (bodyData.length <= CONFIG.CHART.PIE_MAX_ROWS && analysis.categoryCols.length > 0) {
    return Charts.ChartType.PIE;
  }
  return Charts.ChartType.COLUMN;
}

// ─── 차트 생성 ──────────────────────────────────────

function createCharts_(dash, sourceSheet, headers, bodyData, analysis, startRow) {
  const numericCols = analysis.numericCols;
  if (numericCols.length === 0) return startRow;

  const chartType = selectChartType_(analysis, bodyData);
  const labelCol = analysis.dateCol >= 0 ? analysis.dateCol : 
                   (analysis.categoryCols.length > 0 ? analysis.categoryCols[0] : 0);

  // 데이터 범위 (원본 시트 기준)
  const totalRows = bodyData.length + 1; // 헤더 포함

  dash.getRange(startRow, 1).setValue('📉 차트').setFontSize(13).setFontWeight('bold');
  startRow++;

  let chartCol = 1;
  const chartsPerRow = 2;
  let chartCount = 0;

  numericCols.forEach((numCol, idx) => {
    const labelRange = sourceSheet.getRange(1, labelCol + 1, totalRows, 1);
    const dataRange = sourceSheet.getRange(1, numCol + 1, totalRows, 1);

    const chartBuilder = sourceSheet.newChart()
      .setChartType(chartType)
      .addRange(labelRange)
      .addRange(dataRange)
      .setPosition(startRow, chartCol, 0, 0)
      .setOption('title', `${headers[numCol]}`)
      .setOption('width', CONFIG.CHART.WIDTH)
      .setOption('height', CONFIG.CHART.HEIGHT)
      .setOption('legend', { position: 'bottom' });

    if (chartType === Charts.ChartType.PIE) {
      chartBuilder.setOption('pieHole', 0.4); // 도넛 차트
    }

    sourceSheet.insertChart(chartBuilder.build());

    chartCount++;
    if (chartCount % chartsPerRow === 0) {
      startRow += 20;
      chartCol = 1;
    } else {
      chartCol += 8;
    }
  });

  return startRow + (chartCount % chartsPerRow === 0 ? 0 : 20);
}

// ─── 조건부 서식 ────────────────────────────────────

function applyConditionalFormatting_(sheet, headers, bodyData) {
  const numericCols = getNumericColumnIndices_(headers, bodyData);

  numericCols.forEach(colIdx => {
    const values = bodyData.map(r => r[colIdx]).filter(v => typeof v === 'number');
    if (values.length < 3) return;

    values.sort((a, b) => a - b);
    const topThreshold = values[Math.floor(values.length * (1 - CONFIG.CONDITIONAL_FORMAT.TOP_PERCENT / 100))];
    const bottomThreshold = values[Math.floor(values.length * CONFIG.CONDITIONAL_FORMAT.BOTTOM_PERCENT / 100)];

    const range = sheet.getRange(2, colIdx + 1, bodyData.length, 1);

    // 상위 하이라이트
    const topRule = SpreadsheetApp.newConditionalFormatRule()
      .whenNumberGreaterThanOrEqualTo(topThreshold)
      .setBackground(CONFIG.CONDITIONAL_FORMAT.TOP_COLOR)
      .setRanges([range])
      .build();

    // 하위 하이라이트
    const bottomRule = SpreadsheetApp.newConditionalFormatRule()
      .whenNumberLessThanOrEqualTo(bottomThreshold)
      .setBackground(CONFIG.CONDITIONAL_FORMAT.BOTTOM_COLOR)
      .setRanges([range])
      .build();

    const rules = sheet.getConditionalFormatRules();
    rules.push(topRule, bottomRule);
    sheet.setConditionalFormatRules(rules);
  });
}

// ─── 자동 갱신 트리거 ───────────────────────────────

function enableAutoRefresh() {
  disableAutoRefresh(); // 기존 트리거 제거
  ScriptApp.newTrigger('generateAllDashboards')
    .timeBased()
    .everyMinutes(CONFIG.AUTO_REFRESH_MINUTES)
    .create();
  SpreadsheetApp.getUi().alert(`✅ ${CONFIG.AUTO_REFRESH_MINUTES}분마다 자동 갱신됩니다.`);
}

function disableAutoRefresh() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'generateAllDashboards')
    .forEach(t => ScriptApp.deleteTrigger(t));
}

// ─── 대시보드 삭제 ──────────────────────────────────

function removeAllDashboards() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const toDelete = ss.getSheets().filter(s => s.getName().startsWith(CONFIG.DASHBOARD_PREFIX));

  if (toDelete.length === 0) {
    SpreadsheetApp.getUi().alert('삭제할 대시보드가 없습니다.');
    return;
  }

  toDelete.forEach(s => ss.deleteSheet(s));
  SpreadsheetApp.getUi().alert(`🗑 ${toDelete.length}개 대시보드를 삭제했습니다.`);
}

// ─── 유틸리티 ───────────────────────────────────────

function getNumericColumnIndices_(headers, bodyData) {
  const indices = [];
  headers.forEach((_, i) => {
    const numCount = bodyData.filter(r => typeof r[i] === 'number' && !isNaN(r[i])).length;
    if (numCount > bodyData.length * 0.7) indices.push(i);
  });
  return indices;
}

function isExcludedSheet_(name) {
  return CONFIG.EXCLUDE_SHEETS.some(pattern => name.includes(pattern));
}
