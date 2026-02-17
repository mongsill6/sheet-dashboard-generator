/**
 * Sheet Dashboard Generator - Configuration
 * 대시보드 생성 설정
 */

const CONFIG = {
  // 대시보드 시트 접두사
  DASHBOARD_PREFIX: '📊 Dashboard - ',
  
  // KPI 요약 행 설정
  KPI: {
    ENABLED: true,
    METRICS: ['SUM', 'AVERAGE', 'MAX', 'MIN'],
    LABELS: ['합계', '평균', '최대', '최소'],
    HEADER_COLOR: '#1a73e8',
    HEADER_FONT_COLOR: '#ffffff'
  },

  // 차트 설정
  CHART: {
    WIDTH: 600,
    HEIGHT: 400,
    // 데이터 행 수 기준 차트 타입 자동 선택 임계값
    PIE_MAX_ROWS: 10,
    // 시계열 컬럼 감지 패턴
    DATE_PATTERNS: ['date', 'day', 'month', 'year', '날짜', '일자', '월', '연도'],
    // 카테고리 컬럼 감지 패턴
    CATEGORY_PATTERNS: ['name', 'category', 'type', 'status', '이름', '카테고리', '유형', '상태', '분류']
  },

  // 조건부 서식
  CONDITIONAL_FORMAT: {
    ENABLED: true,
    TOP_PERCENT: 10,      // 상위 10%
    BOTTOM_PERCENT: 10,   // 하위 10%
    TOP_COLOR: '#b7e1cd',    // 연두색
    BOTTOM_COLOR: '#f4c7c3'  // 연분홍
  },

  // 자동 갱신 트리거 (분 단위)
  AUTO_REFRESH_MINUTES: 60,

  // 제외할 시트 이름 패턴
  EXCLUDE_SHEETS: ['📊', 'Dashboard', 'dashboard', 'config', 'Config', '설정']
};
