// ================================================
// Personal History (아이폰) 설정
// ================================================
window.PH_CONFIG = {
  // Azure에서 받은 "애플리케이션(클라이언트) ID"를 따옴표 안에 붙여 넣으세요.
  CLIENT_ID: '5eddb3b0-c2f9-4818-ab50-7a046513f91d',

  // 원드라이브 안의 데이터 폴더 (PC 프로그램 config.py의 DATA_FOLDER와 같은 곳)
  DATA_PATH: 'PersonalHistory/data',

  // 쓰기 기능. COPY가 true면 이름 끝에 「_사본」이 붙은 파일에 저장(시험), false면 원본에 저장
  WRITE: { COPY: false, DIARY: '다이어리/다이어리', MEAL: '다이어리/식단기록', BACKUP: '다이어리_백업' }
};
