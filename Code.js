/**
 * 웹 앱 진입점
 */

function doGet() {
  var template = HtmlService.createTemplateFromFile('Index');
  template.image = Image_DATA;
  
  return template
    .evaluate()
    .setTitle('파사 리뷰 대시보드')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .setFaviconUrl('https://imgur.com/ZOc83Yc.png')
}

//POST Method 
function doPost(e) {
  var lock = LockService.getScriptLock();

  try{
    // 1. LockService: 동시 요청 줄 세우기 (Race Condition 방지)
    lock.waitLock(10000);
  
    var params = JSON.parse(e.postData.contents);
    var targetId = params.key; // n8n에서 보낸 'id' 키

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_NAME);

    var found = sheet.getRange(KEY_COLUMN)
      .createTextFinder(targetId)
      .matchEntireCell(true) // 정확히 일치하는 것만 찾기
    .findNext();

    var response = {};
    if (found) {
      response = { isNew: false }; 
    } else {
      response = { isNew: true };
    }

    return ContentService.createTextOutput(JSON.stringify(response))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    // 에러 발생 시에도 JSON 형식 유지
    return ContentService.createTextOutput(JSON.stringify({ error: found.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock(); // 락 해제
  }
}

function createJSONOutput(status, message, data) {
  var output = {
    status: status,
    message: message
  };
  if (data) output.data = data;
  
  return ContentService.createTextOutput(JSON.stringify(output))
    .setMimeType(ContentService.MimeType.JSON);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function callAIWebhook(reviewData) {
  const payload = {
    reviewData,
    mode: "generate"
  };
  const options = {
    'method': 'post',
    'contentType': 'application/json',
    'payload': JSON.stringify(payload),
    'muteHttpExceptions': true
  };

  try{
    const response =UrlFetchApp.fetch(N8N_WEBHOOK_URL, options);
    const responseCode = response.getResponseCode();
    const responseBody = response.getContentText();
    const id = reviewData.id;
    if(responseCode === 200){
      try{
        const json = JSON.parse(responseBody);
        json.id = id;
        return json || responseBody;
      } catch(e){
        return responseBody;
      }
    } 
    else{
      throw new Error(`Webhook Error: ${responseCode} - ${responseBody}`);
    }
  } catch(e){
    Logger.log(e);
    throw new Error("AI생성에서 오류가 생겼습니다."+ e.Message);
  }
}

/**
 * 2. 답변 실제 저장용 (n8n Webhook B 호출)
 */
function submitReplyWebhook(reviewId, finalReplyText,platform,ts) {
  const data={
    id:reviewId,
    reply:finalReplyText,
    platform:platform,
    ts:ts,
  };

  const payload = {
    data,
    mode: 'submit',
  };

  const options = {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload)
  };

  try {
    const response = UrlFetchApp.fetch(N8N_WEBHOOK_URL, options);
    const responseCode = response.getResponseCode();
    const responseBody = response.getContentText();
    
    if(responseCode === 200){
      CacheService.getScriptCache().remove('ALL_REVIEWS_DATA');
      CacheService.getScriptCache().remove('ALL_REVIEWS_DATA_chunks');
      return
    }  // 성공 시
    else{
      return false;
    }
  } catch (e) {
    Logger.log(e);
    return false; // 실패 시
  }
}
/** 
 * 3. 데이터 새로고침(동기화)용 n8n 웹훅 호출
 */
function callRefreshWebhook() {

  const data = {
    mode: 'refresh' // [수정 1] 따옴표 추가 (문자열)
  };

  const payload = data; 

  const options = {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true // 에러 발생 시에도 내용 확인을 위해 true 권장
  };
  try {
    const response = UrlFetchApp.fetch(N8N_WEBHOOK_URL, options);
    
    const responseCode = response.getResponseCode(); 
    const responseBody = response.getContentText();
    if (responseCode === 200) {
      // 캐시 삭제 (새로고침 했으니 기존 캐시 날림)
      CacheService.getScriptCache().remove('ALL_REVIEWS_DATA');
      CacheService.getScriptCache().remove('ALL_REVIEWS_DATA_chunks');
      return true; 
    } else {
    Logger.log("Webhook Error: " + responseCode + " / " + responseBody);
    return false;
    }
  } catch (e) {
    Logger.log(e);
    throw new Error("동기화 요청 실패: " + e.message);
  }
}

/**
 * [핵심] 리뷰 데이터 가져오기 (캐싱 적용 + 페이지네이션)
 */
function getReviewData() {
  const CACHE_KEY = 'ALL_REVIEWS_DATA';
  const CACHE_EXPIRATION = 600; // 10분간 캐시 유지
  const SPREADSHEET_ID = '14fINNQiX_Tl6YkV8hmfr4z9QZtR3MR7uZ4-Q0P495Ns'; // 필요시 ID 입력

  try {
    // 1. 캐시 확인 (메모리에 데이터가 있는지?)
    const cachedData = getLargeCache(CACHE_KEY);
    
    // 2. 캐시가 있으면 바로 반환 (시트 안 읽음 -> 속도 빠름)
    if (cachedData) {
      return JSON.stringify(cachedData);
    }

    // 3. 캐시가 없으면 시트에서 읽어옴 (느림)
    let ss;
    if (SPREADSHEET_ID && SPREADSHEET_ID !== '14fINNQiX_Tl6YkV8hmfr4z9QZtR3MR7uZ4-Q0P495Ns') {
        ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    } else {
        ss = SpreadsheetApp.getActiveSpreadsheet();
    }
    
    if (!ss) throw new Error("Spreadsheet not found.");

    const sheet = ss.getSheetByName('Reviews') || ss.getSheets()[0];
    const data = sheet.getDataRange().getValues();
    
    // 4. 읽어온 데이터를 캐시에 저장 (다음 사람을 위해)
    setLargeCache(CACHE_KEY, data, CACHE_EXPIRATION);

    return JSON.stringify(data);

  } catch (e) {
    Logger.log(e);
    return JSON.stringify([]); 
  }
}

/**
 * [유틸] 대용량 데이터 캐시 저장 (쪼개서 저장)
 */
function setLargeCache(key, value, expirationInSeconds) {
  const cache = CacheService.getScriptCache();
  const jsonString = JSON.stringify(value);
  const CHUNK_SIZE = 100000; // 100KB 제한 안전값
  
  if (jsonString.length < CHUNK_SIZE) {
    cache.put(key, jsonString, expirationInSeconds);
    return;
  }

  const chunks = [];
  let index = 0;
  while (index < jsonString.length) {
    chunks.push(jsonString.substr(index, CHUNK_SIZE));
    index += CHUNK_SIZE;
  }

  cache.put(key + "_chunks", String(chunks.length), expirationInSeconds);
  chunks.forEach((chunk, i) => {
    cache.put(key + "_" + i, chunk, expirationInSeconds);
  });
}

/**
 * [유틸] 대용량 데이터 캐시 불러오기 (합쳐서 반환)
 */
function getLargeCache(key) {
  const cache = CacheService.getScriptCache();
  
  const singleValue = cache.get(key);
  if (singleValue) return JSON.parse(singleValue);

  const chunkCountStr = cache.get(key + "_chunks");
  if (!chunkCountStr) return null;

  const chunkCount = parseInt(chunkCountStr);
  const chunks = [];
  
  for (let i = 0; i < chunkCount; i++) {
    const chunk = cache.get(key + "_" + i);
    if (!chunk) return null;
    chunks.push(chunk);
  }

  return JSON.parse(chunks.join(""));
}