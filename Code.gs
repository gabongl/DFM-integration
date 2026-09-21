// ====================================================================
// [Code.gs] - 통합 웹 앱 Launcher (시트 기반 인증 통제 최종본)
// ====================================================================

// 1. 전역 상수 정의
const MASTER_SHEET_ID = "14aburm7tqqhfPPSEBA04CL_ySjJCKTn2j-MBH95glgo";
const DATA_SHEET_ID = "1nDTQ3pnIXTV7obtqnhH2TPUq1s9ospdINVKy7RtzkcE";

const SHEETS = {
    USER: "tbl_사용자"
};
const MASTER_SID_KEY = 'MASTER_SID'; // 중앙 세션 고정 키

// ✨ [신규 추가] 시트 객체 정의
const masterSs = SpreadsheetApp.openById(MASTER_SHEET_ID);

const MASTER_SS = SpreadsheetApp.openById(MASTER_SHEET_ID);

/**
 * [신규] Sheet의 인증 상태('tbl_사용자' 시트의 '인증' 필드)를 확인합니다.
 * @param {string} email - 확인 대상 사용자의 이메일
 * @returns {boolean} - 인증 상태가 1이면 true, 아니면 false
 */
function checkSheetAuthStatus(email) {
  if (!email) return false;
  
  try {
    const userSheet = MASTER_SS.getSheetByName(SHEETS.USER);
    if (!userSheet) return false;

    const data = userSheet.getDataRange().getValues();
    const headers = data[0];
    const emailIndex = headers.indexOf('이메일');
    const authIndex = headers.indexOf('인증');

    if (emailIndex === -1 || authIndex === -1) {
      Logger.log("Error: 'tbl_사용자' sheet is missing '이메일' or '인증' header.");
      return false;
    }

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][emailIndex] || '').toLowerCase().trim() === email.toLowerCase().trim()) {
        const authValue = data[i][authIndex];
        // '1' 또는 true 값인지 확인
        return (authValue === 1 || authValue === true || String(authValue).trim() === '1');
      }
    }
  } catch (e) {
    Logger.log(`[LAUNCHER AUTH CHECK ERROR] ${e.message}`);
  }
  return false; // 사용자를 찾지 못하거나 인증이 1이 아닌 경우
}


/**
 * [수정 완료] 유저 시트에서 특정 필드의 행/열 인덱스를 찾습니다. (문자열 정규화 및 인덱스 수정)
 * @param {string} email - 검색할 사용자의 이메일
 * @returns {Object} 시트 객체, 행 인덱스, 열 인덱스 정보를 포함
 */
function findUserRowAndColumns(email) {
    const userSheet = masterSs.getSheetByName(SHEETS.USER);
    if (!userSheet) throw new Error("'tbl_사용자' 시트를 찾을 수 없습니다.");
    
    const data = userSheet.getDataRange().getValues();
    const headers = data[0];
    
    const colIndex = {
        email: headers.indexOf('이메일'),
        name: headers.indexOf('이름'),
        role: headers.indexOf('역할'),
        auth: headers.indexOf('인증'),
        // ✨ [추가] Hash와 Salt 필드를 추가하여, 이메일 변경 후에도 안전하게 접근할 수 있도록 합니다.
        hash: headers.indexOf('PasswordHash'), 
        salt: headers.indexOf('PasswordSalt')

    };

    if (colIndex.email === -1 || colIndex.auth === -1) {
        throw new Error("'tbl_사용자' 시트에서 '이메일' 또는 '인증' 필드를 찾을 수 없습니다. 시트 헤더를 확인하세요.");
    }
    
    const searchEmailLower = email.toLowerCase().trim();

    // ⚠️ [수정] 0행(헤더)을 제외하고, 1행부터 끝까지 순회합니다.
    //      targetRowIndex는 시트 배열(data)의 실제 인덱스를 반환합니다. (0-based)
    const targetRowIndex = data.findIndex((row, i) => 
        // i > 0: 헤더 행(0) 제외 시작
        i > 0 && 
        // 1. 시트 값과 검색 값을 모두 trim()하고 소문자로 변환하여 비교합니다.
        String(row[colIndex.email] || '').toLowerCase().trim() === searchEmailLower
    );

    // targetRowIndex는 0부터 시작하는 배열 인덱스이므로, 찾지 못하면 -1이 반환됩니다.
    // 찾은 경우: 1부터 시작하는 시트 행 번호는 targetRowIndex + 1 입니다. 
    //            그러나 인증 로직에서는 이 값을 배열 인덱스로 사용하므로, 그대로 반환합니다.
    
    // 이 함수의 반환 값은 findIndex의 결과(0-based 배열 인덱스)이므로,
    // 실제 사용 시 sheet.getRange(rowIndex + 1, colIndex + 1)을 써야 합니다.
    
    return { sheet: userSheet, rowIndex: targetRowIndex, colIndex: colIndex };
}


/**
 * [수정] 32바이트 길이의 강력한 랜덤 바이트를 Base64 인코딩하여 반환합니다.
 * 'Utilities.randomBytes' 에러를 해결하기 위해 'Math.random' 기반의 SHA-256 해싱 로직으로 변경.
 * @returns {string} - Base64 인코딩된 랜덤 키
 */
function createRandomBase64Key() {
    // ⚠️ Utilities.randomBytes() 대신 범용적인 Math.random() + SHA-256 해싱 사용
    // 현재 시간과 랜덤 값을 조합하여 입력 데이터의 무작위성을 높입니다.
    const keyData = new Date().getTime().toString() + Math.random().toString() + 'master_key_salt';
    
    // SHA-256 다이제스트를 계산하여 강력한 32바이트 해시를 얻습니다.
    const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, keyData, Utilities.Charset.UTF_8);
    
    // Base64Url 인코딩 (토큰에서 사용되는 안전한 문자열 형식)
    return Utilities.base64Encode(digest)
                    .replace(/\+/g, '-') // + 를 - 로
                    .replace(/\//g, '_') // / 를 _ 로
                    .replace(/=/g, '');  // = 제거
}

/**
 * [신규] 주어진 이메일의 SessionKey를 'tbl_사용자' 시트에서 찾습니다.
 * @param {string} email - 검색할 사용자의 이메일
 * @returns {string|null} - SessionKey 값 또는 null
 */
function getSessionKey(email) {
    try {
        const userSheet = MASTER_SS.getSheetByName(SHEETS.USER);
        if (!userSheet) return null;
        
        const data = userSheet.getDataRange().getValues();
        const headers = data[0];
        const emailIndex = headers.indexOf('이메일');
        const keyIndex = headers.indexOf('SessionKey');
        
        if (emailIndex === -1 || keyIndex === -1) {
            Logger.log("Error: 'tbl_사용자' sheet is missing '이메일' or 'SessionKey' header.");
            return null;
        }

        const searchEmailLower = email.toLowerCase().trim();

        for (let i = 1; i < data.length; i++) {
            if (String(data[i][emailIndex] || '').toLowerCase().trim() === searchEmailLower) {
                let key = String(data[i][keyIndex] || '').trim();
                
                // SessionKey가 비어있으면 새로 생성하여 시트에 저장 (초기 등록)
                if (!key) {
                    key = createRandomBase64Key();
                    // 시트의 실제 행 번호 = i + 1, 열 번호 = keyIndex + 1
                    userSheet.getRange(i + 1, keyIndex + 1).setValue(key);
                    Logger.log(`[INIT] ${email}에 대한 SessionKey가 새로 생성되어 저장되었습니다.`);
                }
                return key;
            }
        }
    } catch (e) {
        Logger.log(`[GET KEY ERROR] ${e.message}`);
    }
    return null; 
}


// 2. 초기 화면 로드 (doGet)
function doGet(e) {
  const userCache = CacheService.getUserCache();
  const sid = userCache.get(MASTER_SID_KEY);

  if (sid && userCache.get(sid)) {
    // 1. 세션 유효: 사용자 정보 로드 및 Sheet 인증 상태 확인
    const userInfo = JSON.parse(userCache.get(sid));
    
    // ⚠️ [논리적 오류 해결] Sheet의 인증 상태를 확인합니다.
    if (!checkSheetAuthStatus(userInfo.email)) {
      // Sheet에서 인증 상태가 '0' 또는 false로 확인됨 (세션 강제 종료)
      
      userCache.remove(sid);
      userCache.remove(MASTER_SID_KEY);
      
      // 2. [로그인 화면 로드] 로그인 화면으로 리디렉션
      Logger.log(`[ACCESS DENIED - LOGOUT] 사용자 ${userInfo.email}의 시트 인증 상태가 1이 아니므로 세션을 삭제하고 로그인 화면으로 이동합니다.`);
      
      const template = HtmlService.createTemplateFromFile('login');
      // 🌟 [변수명 수정] login.html에 전달: appUrl
      template.appUrl = ScriptApp.getService().getUrl(); 
      
      return template.evaluate()
          .setTitle('로그인')
          .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
    }
    
    // 3. Sheet 인증 통과: 메인 메뉴 (index.html) 로드
    const template = HtmlService.createTemplateFromFile('index');
    template.userInfo = JSON.stringify(userInfo);
    
    // 🌟 [변수명 수정] index.html에 전달: launcherUrl
    template.launcherUrl = ScriptApp.getService().getUrl();

    // ✅ [신규 추가] 토큰을 생성하여 index.html에 전달
    const appToken = createAppToken(userInfo.email);
    template.appToken = appToken || ''; // 토큰이 없으면 빈 문자열 전달
    
    return template.evaluate()
        .setTitle('통합관리')
        .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
  } else {
    // 4. 세션 없음: 로그인 화면 (login.html) 로드
    const template = HtmlService.createTemplateFromFile('login');
    
    // 🌟 [변수명 수정] login.html에 전달: appUrl
    template.appUrl = ScriptApp.getService().getUrl();
    
    return template.evaluate()
        .setTitle('로그인')
        .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
  }
}

// 3. 중앙 로그인 처리 (verifyUser)
/**
 * HTML의 login.html에서 호출되는 실제 인증 함수입니다.
 * 사용자 인증을 수행하고, 성공 시 세션을 CacheService에 저장합니다.
 */
function verifyUser(email, password) {
  const emailLower = email.trim().toLowerCase();
  try { //
    const ss = SpreadsheetApp.openById(MASTER_SHEET_ID);
    const userSheet = ss.getSheetByName(SHEETS.USER);
    if (!userSheet) {
      return { success: false, message: "시스템 오류: 'tbl_사용자' 시트를 찾을 수 없습니다."
      };
    }

    const dataRange = userSheet.getDataRange();
    const values = dataRange.getValues();
    const headers = values[0];
    // 헤더 인덱스 찾기
    const colIndex = {
      email: headers.indexOf('이메일'),
      hash: headers.indexOf('PasswordHash'),
      salt: headers.indexOf('PasswordSalt'),
      name: headers.indexOf('이름'),
      role: headers.indexOf('역할') 
    };
    let userData = null;

    // 사용자 정보 및 해시 값 찾기
    for (let i = 1; i < values.length; i++) {
      // 이메일 주소가 일치하는지 확인
      if (values[i][colIndex.email] && values[i][colIndex.email].toLowerCase() === emailLower) {
        userData = {
          email: values[i][colIndex.email],
          hash: values[i][colIndex.hash],
          salt: values[i][colIndex.salt],
          name: values[i][colIndex.name],
          role: values[i][colIndex.role]
        };
        break;
      }
    }

    if (!userData || !userData.hash || !userData.salt) {
      return { success: false, message: "로그인 실패: 사용자 정보를 찾을 수 없거나 비밀번호가 설정되지 않았습니다."
      };
    }

    // 비밀번호 해시 검증
    const hashedAttempt = Utilities.base64Encode(
      Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, password + userData.salt)
    );
    if (hashedAttempt === userData.hash) {
      // ✅ 로그인 성공: 세션 생성

      // ✨ [신규 추가] 1. 시트의 인증 필드에 '1' 기록
      try {
          const { sheet, rowIndex, colIndex } = findUserRowAndColumns(emailLower);
          
          if (rowIndex > -1) {
              // 실제 시트의 행 번호 = rowIndex(0-base) + 2 (헤더 및 1-base)
              sheet.getRange(rowIndex + 1, colIndex.auth + 1).setValue(1); 
              Logger.log(`[AUTH SUCCESS] ${userData.name}의 인증 필드에 '1' 기록 완료.`);
          }
      } catch (e) {
          Logger.log(`[AUTH ERROR] 로그인 시 인증 필드 기록 중 오류 발생: ${e.message}`);
          // 인증 기록 실패해도 로그인은 성공으로 처리 (시스템 안정성 유지)
      }

      const userCache = CacheService.getUserCache();
      const newSid = Utilities.getUuid(); // 실제 세션 ID (토큰 역할)
      const userInfo = {
        email: userData.email,
        name: userData.name,
        role: userData.role
      };
      // 2. 고정 키에 새 세션 ID를 저장합니다.
      userCache.put(MASTER_SID_KEY, newSid, 21600); // 6시간 유효
      // 3. 새 세션 ID에 사용자 정보를 저장합니다.
      userCache.put(newSid, JSON.stringify(userInfo), 21600);
      
      // 성공 시 현재 앱의 URL을 반환하여 클라이언트 리디렉션에 사용
      return { 
          success: true, 
          message: "로그인 성공", 
          redirectUrl: ScriptApp.getService().getUrl() 
      };
    } else {
      // 비밀번호 불일치
      return { success: false, message: "로그인 실패: 비밀번호가 일치하지 않습니다."
      };
    }

  } catch (e) {
    Logger.log(e);
    return { success: false, message: `서버 오류 발생: ${e.message}` };
  }
}

// 4. 중앙 로그아웃 처리 (handleLogout)
function handleLogout() {
  const userCache = CacheService.getUserCache();
  const sid = userCache.get(MASTER_SID_KEY);

  // ✨ [신규 추가] 1. 시트의 인증 필드를 0으로 초기화
  if (sid) {
      try {
          // 세션 캐시에서 유저 정보를 먼저 가져와야 이메일을 알 수 있음
          const userInfo = JSON.parse(userCache.get(sid));
          
          const { sheet, rowIndex, colIndex } = findUserRowAndColumns(userInfo.email);
          
          if (rowIndex > -1) {
              // 실제 시트의 행 번호 = rowIndex(0-base) + 2
              sheet.getRange(rowIndex + 1, colIndex.auth + 1).setValue(0);
              Logger.log(`[AUTH LOGOUT] ${userInfo.name}의 인증 필드에 '0' 기록 완료.`);
          }
      } catch (e) {
          Logger.log(`[AUTH ERROR] 로그아웃 시 인증 필드 초기화 오류: ${e.message}`);
          // 캐시 삭제는 진행 (치명적 오류 방지)
      }
  }

  // 2. 캐시 세션 삭제 (기존 로직 유지)
  if (sid) {
    userCache.remove(sid); 
    userCache.remove(MASTER_SID_KEY); 
    
    // 개별 세션 키 삭제
    userCache.remove('inventory_sid'); 
    userCache.remove('sales_sid');
    userCache.remove('purchase_sid');
    userCache.remove('import_sid');
    userCache.remove('bom_sid');
  }
  // 단순하게 성공만 반환합니다. 리디렉션은 클라이언트에서 처리합니다.
  return { success: true };
}


/**
 * [신규] 개별 웹 앱으로 전달할 HMAC-Signed 토큰을 생성합니다.
 * 토큰 형식: Header.Payload.Signature
 * @param {string} email - 토큰에 포함할 사용자 이메일
 * @returns {string|null} - Base64Url 인코딩된 토큰 문자열
 */
function createAppToken(email) {
    const sessionKey = getSessionKey(email);
    if (!sessionKey) {
        Logger.log(`[TOKEN ERROR] SessionKey를 찾거나 생성할 수 없습니다: ${email}`);
        return null;
    }

    // 1. 헤더 (알고리즘 정보)
    const header = { alg: "HS256", typ: "JWT" };

    // 2. 페이로드 (사용자 정보 및 만료 시간)
    // 현재 시간(iat), 만료 시간(exp)은 초 단위 Unix 타임스탬프
    const now = Math.floor(Date.now() / 1000);
    const payload = {
        email: email,
        iat: now,                                // Issued At
        exp: now + (60 * 120)                     // Expiration (2시간 후 만료)
    };

    // Base64Url 인코딩을 위한 유틸리티 함수
    const base64UrlEncode = (obj) => {
        return Utilities.base64Encode(JSON.stringify(obj))
                        .replace(/\+/g, '-')
                        .replace(/\//g, '_')
                        .replace(/=/g, '');
    };

    const encodedHeader = base64UrlEncode(header);
    const encodedPayload = base64UrlEncode(payload);
    const dataToSign = `${encodedHeader}.${encodedPayload}`;

    // 3. 서명 (Signature) 생성 (HMAC SHA-256 사용)
    const signatureBytes = Utilities.computeHmacSha256Signature(dataToSign, sessionKey);
    const encodedSignature = Utilities.base64Encode(signatureBytes)
                                     .replace(/\+/g, '-')
                                     .replace(/\//g, '_')
                                     .replace(/=/g, '');
    
    // 최종 토큰 반환
    return `${dataToSign}.${encodedSignature}`;
}

// 5. HTML 파일 조각 포함 함수 (필요한 경우)
function include(filename) {
    return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// ------------------------------------------------------------------
// ✨ [신규 추가] 6. 시간 기반 트리거 함수 (세션 만료)
// ------------------------------------------------------------------

/**
 * [신규 함수] 시간 기반 트리거에 연결되어 모든 사용자의 '인증' 필드를 0으로 초기화합니다.
 */
function resetAuthStatusByTrigger() {
    try {
        const userSheet = masterSs.getSheetByName(SHEETS.USER);
        if (!userSheet) return;
        
        const dataRange = userSheet.getDataRange();
        const values = dataRange.getValues();
        const headers = values[0];
        const authColIndex = headers.indexOf('인증');
        
        if (authColIndex === -1) {
            Logger.log(`[TRIGGER ERROR] '인증' 필드를 찾을 수 없어 초기화에 실패했습니다.`);
            return;
        }

        let resetCount = 0;
        // 1행(헤더)을 제외하고 모든 '인증' 값을 0으로 변경
        for (let i = 1; i < values.length; i++) {
            // 현재 값이 1인 경우만 변경 (숫자 1 또는 문자열 '1')
            if (parseInt(values[i][authColIndex]) === 1) { 
                values[i][authColIndex] = 0;
                resetCount++;
            }
        }
        
        // 시트에 변경된 모든 값을 한 번에 씁니다.
        if (resetCount > 0) {
            dataRange.setValues(values);
            Logger.log(`[TRIGGER RESET] 총 ${resetCount}명의 사용자 인증 필드가 0으로 초기화되었습니다.`);
        } else {
             Logger.log(`[TRIGGER RESET] 변경할 '인증' 상태가 없습니다.`);
        }
        
    } catch (e) {
        Logger.log(`[TRIGGER ERROR] 인증 초기화 중 치명적 오류 발생: ${e.message}`);
    }
}


// ========================== [신규 추가] 사용자 정보 수정 기능 ============================

/**
 * 비밀번호 해싱 및 솔트 생성 유틸리티.
 * @param {string} password - 해싱할 비밀번호
 * @returns {{hash: string, salt: string}} - 해시와 솔트 객체
 */
function hashPassword(password) {
    // ❌ (기존: Utilities.randomBytes(16) 사용) 
    // ✅ [수정] Math.random().toString()을 사용하여 솔트 생성 (권한 문제 회피)
    const salt = Utilities.base64Encode(Math.random().toString());
    
    // 생성된 salt와 비밀번호를 합쳐 SHA-256 해시 생성
    const hash = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, password + salt));
    
    return { hash: hash, salt: salt };
}


/**
 * [신규] 현재 로그인 사용자의 비밀번호를 업데이트합니다.
 * @param {string} currentPassword - 현재 비밀번호 (검증용)
 * @param {string} newPassword - 새로운 비밀번호
 * @returns {object} - {success: boolean, message: string}
 */
function updateUserPassword(currentPassword, newPassword) {
    // 1. 유효성 검사 및 사용자 정보 확보
    const userEmail = Session.getActiveUser().getEmail().toLowerCase();
    if (!userEmail) return { success: false, message: '세션 이메일을 찾을 수 없습니다.' };
    if (!newPassword || newPassword.length < 4) return { success: false, message: '새 비밀번호는 4자 이상이어야 합니다.' };

    const userSheet = MASTER_SS.getSheetByName(SHEETS.USER);
    const values = userSheet.getDataRange().getValues();
    const headers = values[0];
    
    const emailIndex = headers.indexOf('이메일');
    const hashIndex = headers.indexOf('PasswordHash');
    const saltIndex = headers.indexOf('PasswordSalt');
    
    const rowIndex = values.findIndex((row, i) => i > 0 && String(row[emailIndex]).toLowerCase() === userEmail); 
    if (rowIndex === -1) return { success: false, message: '사용자 정보를 찾을 수 없습니다.' };
    
    const userRow = values[rowIndex];
    const storedHash = userRow[hashIndex];
    const storedSalt = userRow[saltIndex];

    // 2. 현재 비밀번호 검증 (기존 로그인 로직 재사용)
    const currentHashCheck = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, currentPassword + storedSalt));
    if (currentHashCheck !== storedHash) {
        return { success: false, message: '현재 비밀번호가 일치하지 않습니다.' };
    }

    // 3. 새 비밀번호 해싱 및 업데이트
    const newCredentials = hashPassword(newPassword);
    const sheetRowIndex = rowIndex + 1; // 시트 인덱스는 1부터 시작

    // LockService를 사용하여 동시 쓰기 방지 (권장)
    const lock = LockService.getScriptLock();
    lock.waitLock(10000); // 10초 대기
    try {
        userSheet.getRange(sheetRowIndex, hashIndex + 1).setValue(newCredentials.hash);
        userSheet.getRange(sheetRowIndex, saltIndex + 1).setValue(newCredentials.salt);
        lock.releaseLock();
        return { success: true, message: '비밀번호가 성공적으로 변경되었습니다.' };
    } catch (e) {
        if (lock.hasLock()) lock.releaseLock();
        return { success: false, message: '비밀번호 변경 중 데이터베이스 오류가 발생했습니다.' };
    }
}


/**
 * 통합 캘린더 이벤트 및 기한경과 알림 데이터 수집 함수
 * ✨ [개선] 구매: 담당자/요청자 직접 표시
 * ✨ [개선] 주문: '담당자이메일'로 'tbl_사용자' 시트 참조하여 이름 표시
 */
function getCentralizedCalendarEvents() {
  const today = new Date();
  today.setHours(0, 0, 0, 0); // 오늘 0시 기준
  
  const events = [];
  const alerts = [];

  // =======================================================
  // 🌟 [사전 준비] 사용자 이메일 -> 이름 매핑 데이터 만들기
  // 매번 검색하면 느려지므로, 처음에 한 번만 읽어서 객체(Map)에 저장합니다.
  // =======================================================
  const userMap = {};
  try {
      // MASTER_SHEET_ID와 SHEETS.USER 상수는 기존 코드 상단에 선언되어 있음
      const userSheet = SpreadsheetApp.openById(MASTER_SHEET_ID).getSheetByName("tbl_사용자");
      if (userSheet) {
          const userData = userSheet.getDataRange().getValues();
          const userHeaders = userData.shift(); // 헤더 분리
          const emailIdx = userHeaders.indexOf('이메일');
          const nameIdx = userHeaders.indexOf('이름');
          
          if (emailIdx > -1 && nameIdx > -1) {
              userData.forEach(row => {
                  const email = String(row[emailIdx] || '').trim().toLowerCase();
                  const name = String(row[nameIdx] || '').trim();
                  if (email) {
                      userMap[email] = name;
                  }
              });
          }
      }
  } catch (e) { Logger.log(`[USER MAP ERROR] 사용자 정보 로드 실패: ${e.message}`); }

  // =======================================================
  // 1-A. 구매 요청 단계
  // =======================================================
  try {
      const purchaseSs = SpreadsheetApp.openById(DATA_SHEET_ID);
      const reqSheet = purchaseSs.getSheetByName("tbl_구매요청");
      
      if (reqSheet) {
        const data = reqSheet.getDataRange().getValues();
        const headers = data.shift();
        
        let reqIdx = headers.indexOf('요청자');
        if (reqIdx === -1) reqIdx = headers.indexOf('담당자');

        const indices = { 
            date: headers.indexOf('납기요청일'), 
            item: headers.indexOf('품목명'), 
            status: headers.indexOf('상태'),
            requester: reqIdx
        };

        if (indices.date > -1) {
          data.forEach(row => {
              const reqDate = new Date(row[indices.date]);
              const status = String(row[indices.status]);
              
              const requesterName = (indices.requester > -1 && row[indices.requester]) ? String(row[indices.requester]) : '미상';
              const title = `[구매요청] ${row[indices.item]} / 👤${requesterName}`;
              
              if (isNaN(reqDate.getTime())) return;

              if (status === '요청') {
                  const isOverdue = reqDate.getTime() < today.getTime();
                  events.push({ title: title, start: Utilities.formatDate(reqDate, 'GMT+9', 'yyyy-MM-dd'), color: isOverdue ? '#dc3545' : '#007bff' });
                  if (isOverdue) alerts.push({ type: '구매요청', date: Utilities.formatDate(reqDate, 'GMT+9', 'yyyy-MM-dd'), title: title, status: status });
              }
          });
        }
      }
  } catch (e) { Logger.log(`[CALENDAR] 구매 요청 로드 실패: ${e.message}`); }

  // =======================================================
  // 1-B. 구매 발주(확정) 단계
  // =======================================================
  try {
      const purchaseSs = SpreadsheetApp.openById(DATA_SHEET_ID);
      const orderSheet = purchaseSs.getSheetByName("tbl_구매확정");
      if (orderSheet) {
          const data = orderSheet.getDataRange().getValues();
          const headers = data.shift();
          
          let managerIdx = headers.indexOf('담당자');
          if (managerIdx === -1) managerIdx = headers.indexOf('발주자');
          if (managerIdx === -1) managerIdx = headers.indexOf('요청자');

          const idx = {
              date: headers.indexOf('납기예정일'),
              item: headers.indexOf('품목명'),
              vendor: headers.indexOf('거래처명'),
              status: headers.indexOf('상태'),
              manager: managerIdx
          };

          if (idx.date > -1) {
            data.forEach(row => {
                const delivDate = new Date(row[idx.date]);
                const status = String(row[idx.status]);
                
                const managerName = (idx.manager > -1 && row[idx.manager]) ? String(row[idx.manager]) : '미상';
                const title = `[구매발주] ${row[idx.item]} / 👤${managerName}`;

                if (isNaN(delivDate.getTime())) return;

                const isCompleted = (status === '입고완료' || status === '자산취득완료' || status === '취소' || status === '종결');
                
                if (!isCompleted) {
                    const isOverdue = delivDate.getTime() < today.getTime();
                    events.push({ title: `${title} (${status})`, start: Utilities.formatDate(delivDate, 'GMT+9', 'yyyy-MM-dd'), color: isOverdue ? '#dc3545' : '#17a2b8' });
                    if (isOverdue) alerts.push({ type: '구매발주', date: Utilities.formatDate(delivDate, 'GMT+9', 'yyyy-MM-dd'), title: title, status: status });
                }
            });
          }
      }
  } catch (e) { Logger.log(`[CALENDAR] 구매 확정 로드 실패: ${e.message}`); }

  // =======================================================
  // 2. 주문/출하 관리 (납기 준수 여부)
  // ✨ [개선] '담당자이메일'을 읽어 userMap에서 이름 검색
  // =======================================================
  try {
      const shipmentSs = SpreadsheetApp.openById(DATA_SHEET_ID);
      const shipSheet = shipmentSs.getSheetByName("tbl_주문마스터");
      
      if (shipSheet) {
          const data = shipSheet.getDataRange().getValues();
          const headers = data.shift();

          const indices = { 
              id: headers.indexOf('주문ID'),
              date: headers.indexOf('요청납기일'),
              status: headers.indexOf('주문상태'), 
              email: headers.indexOf('담당자이메일') // ✨ 필드명 변경 적용
          };

          if (indices.status === -1) indices.status = headers.indexOf('진행상태');

          if (indices.date > -1) {
            data.forEach(row => {
                const reqDate = new Date(row[indices.date]);
                const status = String(row[indices.status]);
                const orderId = String(row[indices.id]);
                
                // ✨ [개선] 이메일로 이름 찾기 로직
                let managerName = '미상';
                if (indices.email > -1 && row[indices.email]) {
                    const rawEmail = String(row[indices.email]).trim();
                    const lowerEmail = rawEmail.toLowerCase();
                    
                    if (userMap[lowerEmail]) {
                        managerName = userMap[lowerEmail]; // 매핑된 이름 사용
                    } else {
                        managerName = rawEmail.split('@')[0]; // 이름이 없으면 이메일 아이디라도 표시
                    }
                }

                const title = `[주문] ${orderId} / 👤${managerName}`;
                
                if (isNaN(reqDate.getTime())) return;

                const isCompleted = status.includes('완료') || status.includes('취소') || status === '전체출하';
                const isOverdue = reqDate.getTime() < today.getTime() && !isCompleted;
                
                events.push({ title: title + ` (${status})`, start: Utilities.formatDate(reqDate, 'GMT+9', 'yyyy-MM-dd'), color: isCompleted ? '#28a745' : (isOverdue ? '#dc3545' : '#ffc107') });

                if (isOverdue) {
                    alerts.push({ type: '고객주문', date: Utilities.formatDate(reqDate, 'GMT+9', 'yyyy-MM-dd'), title: title, status: status });
                }
            });
          }
      }
  } catch (e) { Logger.log(`[CALENDAR] 주문 데이터 로드 실패: ${e.message}`); }
  
  // =======================================================
  // 3. 수입 관리 일정 (선적/입항)
  // =======================================================
  try {
      const importSs = SpreadsheetApp.openById(DATA_SHEET_ID);
      const importSheet = importSs.getSheetByName("tbl_수입마스터"); 

      if (importSheet) {
          const data = importSheet.getDataRange().getValues();
          const headers = data.shift();
          
          const idx = {
              blNo: headers.indexOf('B/L번호'),
              etd: headers.indexOf('선적일'), 
              eta: headers.indexOf('도착예정일'), 
              status: headers.indexOf('진행상태'),
              vendor: headers.indexOf('거래처명') 
          };

          if (idx.blNo > -1) {
              data.forEach(row => {
                  const status = String(row[idx.status]);
                  if (status === '종결' || status === 'Cancel') return;

                  const blNo = row[idx.blNo];
                  const vendorName = (idx.vendor > -1) ? row[idx.vendor] : blNo; 
                  const titleLabel = (idx.vendor > -1) ? vendorName : `B/L ${blNo}`;

                  if (idx.etd > -1 && row[idx.etd] instanceof Date) {
                      events.push({ title: `🚢 [수입선적] ${titleLabel}`, start: Utilities.formatDate(row[idx.etd], 'GMT+9', 'yyyy-MM-dd'), color: '#6f42c1', textColor: '#ffffff' });
                  }

                  if (idx.eta > -1 && row[idx.eta] instanceof Date) {
                      events.push({ title: `⚓ [수입입항] ${titleLabel}`, start: Utilities.formatDate(row[idx.eta], 'GMT+9', 'yyyy-MM-dd'), color: '#4a148c', textColor: '#ffffff' });
                  }
              });
          }
      }
  } catch (e) { Logger.log(`[CALENDAR] 수입 관리 로드 실패: ${e.message}`); }

  // =======================================================
  // 4. 수출 관리 일정 (출항)
  // =======================================================
  try {
      const exportSs = SpreadsheetApp.openById(DATA_SHEET_ID);
      const exportSheet = exportSs.getSheetByName("tbl_수출"); 

      if (exportSheet) {
          const data = exportSheet.getDataRange().getValues();
          const headers = data.shift();
          
          const idx = {
              orderId: headers.indexOf('주문ID'),
              vendor: headers.indexOf('거래처명'),
              etd: headers.indexOf('ETD'), 
              status: headers.indexOf('진행상태')
          };

          if (idx.etd > -1) {
              data.forEach(row => {
                  const status = String(row[idx.status]);
                  if (status === '종결' || status === 'Cancel') return;

                  const etdDate = new Date(row[idx.etd]);
                  const vendor = (idx.vendor > -1) ? row[idx.vendor] : row[idx.orderId];
                  
                  if (!isNaN(etdDate.getTime())) {
                      events.push({ title: `🛫 [수출선적] ${vendor}`, start: Utilities.formatDate(etdDate, 'GMT+9', 'yyyy-MM-dd'), color: '#fd7e14', textColor: '#ffffff' });
                  }
              });
          }
      }
  } catch (e) { Logger.log(`[CALENDAR] 수출 관리 로드 실패: ${e.message}`); }

  return { events: events, alerts: alerts };
}


// ====================================================================
// ✨ [신규] 권한 관리 공통 헬퍼 함수 (Multi-Role Support)
// ====================================================================

/**
 * 사용자의 역할 문자열(예: "회계/구매")을 분석하여 특정 권한 보유 여부를 판단합니다.
 * @param {string} userRoleStr - DB의 역할 값 (예: "관리자/회계")
 * @param {string|Array} targetRole - 필요한 권한 (예: "관리자" 또는 ["관리자", "총무"])
 * @returns {boolean} 권한 보유 여부
 */
function hasRole(userRoleStr, targetRole) {
  if (!userRoleStr) return false;
  
  // 1. 구분자(/ 또는 ,)로 분리하고 공백 제거 -> 배열화
  // 예: "관리자 / 회계" -> ["관리자", "회계"]
  const userRoles = String(userRoleStr).split(/[\/,]/).map(r => r.trim());
  
  // 2. targetRole이 배열인 경우 (하나라도 있으면 통과 - OR 조건)
  if (Array.isArray(targetRole)) {
    return targetRole.some(role => userRoles.includes(role));
  }
  
  // 3. targetRole이 문자열인 경우
  return userRoles.includes(targetRole);
}

/**
 * 품목코드를 입력받아 실제 재고 관리 코드를 반환합니다.
 * @param {string} itemCode - 입력된 품목코드 (예: BBB)
 * @returns {string} - 실제 관리 코드 (예: AAA)
 */
function getRealItemCode(itemCode) {
  const sheet = masterSs.getSheetByName("tbl_품목마스터");
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  
  const codeIdx = headers.indexOf("품목코드");
  const realCodeIdx = headers.indexOf("실제관리코드");

  if (codeIdx === -1 || realCodeIdx === -1) return itemCode;

  for (let i = 1; i < data.length; i++) {
    if (data[i][codeIdx] === itemCode) {
      // 실제관리코드가 입력되어 있으면 그것을 반환, 없으면 입력된 코드 그대로 반환
      const realCode = data[i][realCodeIdx];
      return realCode ? realCode.toString().trim() : itemCode;
    }
  }
  return itemCode;
}

/**
 * 입고 확정 대기(1/2 완료, 종결여부 'N') 리스트 조회
 * 수정사항: 거래처코드 제외 (2단계 확정 사항이므로)
 */
function getPendingInboundList() {
  try {
    const ss = SpreadsheetApp.openById(DATA_SHEET_ID); 
    const sheet = ss.getSheetByName("tbl_입고"); 
    
    if (!sheet) return [];

    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    
    // 컬럼 인덱스 찾기
    const idxStatus = headers.indexOf("종결여부"); // "N" 체크용
    const idxDate = headers.indexOf("입고일자");
    const idxItem = headers.indexOf("품목명");
    const idxQty = headers.indexOf("수량"); 

    // 필수 컬럼 확인
    if (idxStatus === -1 || idxDate === -1 || idxItem === -1) return [];

    // 데이터 필터링: 종결여부가 'N' 인 행만 추출
    const pendingList = data.slice(1)
      .filter(row => row[idxStatus] === "N") 
      .map(row => {
        // 날짜 포맷팅
        let dateStr = row[idxDate];
        if (row[idxDate] instanceof Date) {
          dateStr = Utilities.formatDate(row[idxDate], "Asia/Seoul", "yyyy-MM-dd");
        }
        
        return {
          date: dateStr,
          item: row[idxItem],
          qty: row[idxQty]
        };
      });

    return pendingList;

  } catch (e) {
    Logger.log("getPendingInboundList Error: " + e.toString());
    return [];
  }
}

/**
 * 🔒 마감 여부 확인 함수 (공통)
 * @param {string|Date} dateToCheck - 확인하려는 트랜잭션 날짜 (예: "2026-01-15")
 * @return {boolean} true면 마감됨(수정불가), false면 수정가능
 */
function isMonthClosed(dateToCheck) {
  try {
    const date = new Date(dateToCheck);
    const year = date.getFullYear();
    const month = date.getMonth() + 1;

    // 마감 관리 시트 접근 (모든 앱이 Master Spreadsheet에 접근 권한이 있어야 함)
    // MASTER_SHEET_ID는 전역 상수로 선언되어 있어야 합니다.
    const ss = SpreadsheetApp.openById(MASTER_SHEET_ID); 
    const sheet = ss.getSheetByName("tbl_마감관리");
    
    if (!sheet) return false; // 시트가 없으면 마감 통제 없음 (초기 단계)

    const data = sheet.getDataRange().getValues();
    const h = data[0].map(x => String(x).trim());
    const idxYear = h.indexOf('회계연도');
    const idxMonth = h.indexOf('대상월');
    const idxStatus = h.indexOf('마감여부');

    // 해당 연월의 마감 상태 확인
    const row = data.slice(1).find(r => 
      r[idxYear] == year && r[idxMonth] == month && String(r[idxStatus]) === 'Y'
    );

    if (row) {
      return true; // ⛔ 마감됨! 멈춰!
    }
    return false; // ✅ 통과

  } catch (e) {
    console.error("마감 체크 중 오류:", e);
    return true; // 안전을 위해 오류 나면 일단 막음
  }
}
//github 최신 업로드 상태 확인을 위한 추가 구문 //
//pc 변경에 따른 github assistant 적용 확인//