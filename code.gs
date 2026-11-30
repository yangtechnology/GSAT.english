// ===============================================
// 🚀 VocabMaster 後端核心引擎 (相容舊帳號升級版 - 全方位修復版)
// ===============================================
const QUIZ_DATA_SHEET_NAME = 'Words';
const USERS_SHEET_NAME = 'Users';
const USER_SUMMARY_SHEET_NAME = 'UserSummary'; 
const FAVORITES_SHEET_NAME = 'Favorites'; 
const AI_CACHE_SHEET_NAME = 'AiCache'; 
const SYSTEM_CONFIG_SHEET_NAME = 'SystemConfig'; 
const PROMO_CODES_SHEET_NAME = 'PromoCodes';
const INCORRECT_WORDS_SHEET_NAME = 'IncorrectWords';
const INCORRECT_WORDS_HEADERS = ['Username', 'Question', 'UserAnswer', 'CorrectAnswer', 'FirstErrorDate', 'NextReviewDate', 'Repetitions', 'EFactor', 'Interval'];
const ss = SpreadsheetApp.getActiveSpreadsheet();

const scriptProps = PropertiesService.getScriptProperties();
const SYSTEM_GEMINI_KEY = scriptProps.getProperty('GEMINI_KEY');
const SYSTEM_SALT = scriptProps.getProperty('SYSTEM_SALT') || "VocabMaster_Secret_v1";

function getTaipeiNow() {
    const taipeiString = Utilities.formatDate(new Date(), "Asia/Taipei", "MM/dd/yyyy HH:mm:ss");
    return new Date(taipeiString);
}

function getTaipeiDateString() { 
    return Utilities.formatDate(new Date(), "Asia/Taipei", "yyyy-MM-dd"); 
}

function getCurrentSeason() {
    let now = getTaipeiNow(); 
    return (now.getMonth() >= 1) ? (now.getFullYear() - 1911) + 1 : (now.getFullYear() - 1911);
}

function initializeSheets() {
    let summarySheet = ss.getSheetByName(USER_SUMMARY_SHEET_NAME);
    if (!summarySheet) summarySheet = ss.insertSheet(USER_SUMMARY_SHEET_NAME);
    
    const currentHeaders = summarySheet.getRange('A1:U1').getValues()[0];
    if (!currentHeaders[16]) {
        summarySheet.getRange('A1:U1').setValues([['Username', 'TotalAnswered', 'TotalCorrect', 'LastQuizTime', 'Avatar', 'Streak_Obsolete', 'Medal_Obsolete', 'CustomAPIKey', 'TutorCount', 'EssayCount', 'LastApiDate', 'TotalXP', 'TargetYear', 'HistoricalBadges', 'AvatarFrame', 'ActivityLog', 'TeamName', 'VocabProgress', 'Plan', 'Cycle', 'PlanExpiry']]).setFontWeight('bold');
    }

    ['Words', 'Users', 'Favorites', 'AiCache', 'SystemConfig', 'Feedback', PROMO_CODES_SHEET_NAME].forEach(name => {
        if (!ss.getSheetByName(name)) ss.insertSheet(name);
    });

    let promoSheet = ss.getSheetByName(PROMO_CODES_SHEET_NAME);
    if (promoSheet && promoSheet.getLastRow() < 1) {
        promoSheet.getRange('A1:F1').setValues([['折扣碼 (Code)', '類型 (FREE/AMOUNT/PERCENT)', '折扣數值 (Value)', '可使用次數 (MaxUses)', '使用期限 (YYYY/MM/DD)', '已使用次數 (CurrentUses)']]).setFontWeight('bold');
    }

    let feedbackSheet = ss.getSheetByName('Feedback');
    if (feedbackSheet && feedbackSheet.getLastRow() < 1) {
        feedbackSheet.getRange('A1:C1').setValues([['Timestamp', 'Username', 'Message']]).setFontWeight('bold');
    }

    let teamsSheet = ss.getSheetByName('Teams');
    if (!teamsSheet) {
        teamsSheet = ss.insertSheet('Teams');
        teamsSheet.getRange('A1:D1').setValues([['TeamCode', 'TeamName', 'Creator', 'CreatedAt']]).setFontWeight('bold');
    }

    // 🚀 聊天室改用 JSON 儲存，方便擴充回覆與表情
    let teamChatSheet = ss.getSheetByName('TeamChat');
    if (!teamChatSheet) {
        teamChatSheet = ss.insertSheet('TeamChat');
        teamChatSheet.getRange('A1:E1').setValues([['TeamName', 'MessageID', 'Sender', 'MessageJSON', 'Timestamp']]).setFontWeight('bold');
    }

    let wordsSheet = ss.getSheetByName(QUIZ_DATA_SHEET_NAME);
    if (wordsSheet.getLastRow() < 1) wordsSheet.getRange('A1:D1').setValues([['單字 (Word)', '詞義/中文解釋 (Meaning)', '級數 (Level)', '單字ID (ID)']]).setFontWeight('bold');
    
    let usersSheet = ss.getSheetByName(USERS_SHEET_NAME);
    if (usersSheet.getLastRow() < 1) usersSheet.getRange('A1:I1').setValues([['Username', 'Password (Hashed)', 'Session Token', 'Registration Date', 'Avatar', 'Email', 'TokenExpiry', 'LineUID', 'PushPref']]).setFontWeight('bold');
    
    let favSheet = ss.getSheetByName(FAVORITES_SHEET_NAME);
    if (favSheet.getLastRow() < 1) favSheet.getRange('A1:C1').setValues([['Username', 'Word', 'Meaning']]).setFontWeight('bold');
    
    let aiCacheSheet = ss.getSheetByName(AI_CACHE_SHEET_NAME);
    if (aiCacheSheet.getLastRow() < 1) aiCacheSheet.getRange('A1:E1').setValues([['Word', 'Primary', 'Derived', 'Example', 'Confused']]).setFontWeight('bold');
    
    let configSheet = ss.getSheetByName(SYSTEM_CONFIG_SHEET_NAME);
    if (configSheet.getLastRow() < 1) {
        configSheet.getRange('A1:B1').setValues([['賽季 (Season)', '學測日期 (YYYY/MM/DD)']]).setFontWeight('bold');
        configSheet.getRange('A2:B2').setValues([[115, '2026/01/19']]); 
        configSheet.getRange('A3:B3').setValues([[116, '2027/01/16']]); 
        configSheet.getRange('A4:B4').setValues([[117, '2028/01/15']]); 
    }

    let incSheet = ss.getSheetByName(INCORRECT_WORDS_SHEET_NAME);
    if (!incSheet) {
        incSheet = ss.insertSheet(INCORRECT_WORDS_SHEET_NAME);
        incSheet.getRange(1, 1, 1, INCORRECT_WORDS_HEADERS.length).setValues([INCORRECT_WORDS_HEADERS]).setFontWeight('bold');
    } else if (incSheet.getLastRow() < 1) {
        incSheet.getRange(1, 1, 1, INCORRECT_WORDS_HEADERS.length).setValues([INCORRECT_WORDS_HEADERS]).setFontWeight('bold');
    }
}

function getOrCreateIncorrectWordsSheet() {
    let sheet = ss.getSheetByName(INCORRECT_WORDS_SHEET_NAME);
    if (!sheet) {
        sheet = ss.insertSheet(INCORRECT_WORDS_SHEET_NAME);
        sheet.getRange(1, 1, 1, INCORRECT_WORDS_HEADERS.length).setValues([INCORRECT_WORDS_HEADERS]).setFontWeight('bold');
    } else if (sheet.getLastRow() < 1) {
        sheet.getRange(1, 1, 1, INCORRECT_WORDS_HEADERS.length).setValues([INCORRECT_WORDS_HEADERS]).setFontWeight('bold');
    }
    return sheet;
}

function migrateLegacyIncorrectSheet(username, skipLock) {
    if (!username) return;
    const legacyName = `Incorrect_${username}`;
    if (!ss.getSheetByName(legacyName)) return;

    const lock = skipLock ? null : LockService.getScriptLock();
    try {
        if (lock) lock.waitLock(10000);
        const legacySheet = ss.getSheetByName(legacyName);
        if (!legacySheet) return;

        const targetSheet = getOrCreateIncorrectWordsSheet();
        const legacyData = legacySheet.getDataRange().getValues();
        const now = getTaipeiNow();
        const rowsToAppend = [];

        for (let i = 1; i < legacyData.length; i++) {
            const r = legacyData[i];
            if (r[0] && r[0].toString().trim() !== '' && r[0] !== 'DELETE_ME') {
                rowsToAppend.push([
                    username,
                    r[0],
                    r[1] || '',
                    r[2] || '',
                    r[3] || now,
                    r[4] || now,
                    parseInt(r[5], 10) || 0,
                    parseFloat(r[6]) || 2.5,
                    parseInt(r[7], 10) || 1
                ]);
            }
        }

        if (rowsToAppend.length > 0) {
            targetSheet.getRange(targetSheet.getLastRow() + 1, 1, rowsToAppend.length, INCORRECT_WORDS_HEADERS.length).setValues(rowsToAppend);
        }
        ss.deleteSheet(legacySheet);
    } catch (e) {
        console.error('migrateLegacyIncorrectSheet error:', e);
    } finally {
        if (lock) lock.releaseLock();
    }
}

function getCachedPureWordsList() {
    try {
        const cache = CacheService.getScriptCache();
        const part1 = cache.get('pureWords_v1_1');
        const part2 = cache.get('pureWords_v1_2');
        if (part1 && part2) {
            return JSON.parse(part1).concat(JSON.parse(part2));
        }
        const pureList = getCleanWordsData().map(row => getPureWordBackend(row[0]));
        const half = Math.ceil(pureList.length / 2);
        try {
            cache.put('pureWords_v1_1', JSON.stringify(pureList.slice(0, half)), 21600);
            cache.put('pureWords_v1_2', JSON.stringify(pureList.slice(half)), 21600);
        } catch (ce) {}
        return pureList;
    } catch (e) {
        return getCleanWordsData().map(row => getPureWordBackend(row[0]));
    }
}

function encodeVocabBitmask(viewedWords, allWordsData) {
    const wordsArr = Array.isArray(allWordsData) ? allWordsData : getCachedPureWordsList();
    const viewedSet = new Set();
    (viewedWords || []).forEach(w => {
        const norm = getPureWordBackend(w).toLowerCase();
        if (norm) viewedSet.add(norm);
    });
    const byteLen = Math.ceil(wordsArr.length / 8);
    const unsignedBytes = new Array(byteLen).fill(0);
    for (let i = 0; i < wordsArr.length; i++) {
        const rawItem = wordsArr[i];
        const pure = getPureWordBackend(Array.isArray(rawItem) ? rawItem[0] : rawItem).toLowerCase();
        if (pure && viewedSet.has(pure)) {
            unsignedBytes[i >> 3] |= (1 << (i & 7));
        }
    }
    const signedBytes = unsignedBytes.map(b => (b > 127 ? b - 256 : b));
    return 'BM1:' + Utilities.base64Encode(signedBytes);
}

function decodeVocabBitmask(storedStr, allWordsData) {
    if (!storedStr) return [];
    const raw = String(storedStr).trim();
    if (!raw) return [];
    if (raw.indexOf('BM1:') === 0) {
        try {
            const wordsArr = Array.isArray(allWordsData) ? allWordsData : getCachedPureWordsList();
            const bytes = Utilities.base64Decode(raw.substring(4));
            const result = [];
            const maxBits = Math.min(wordsArr.length, bytes.length * 8);
            for (let i = 0; i < maxBits; i++) {
                const byteVal = bytes[i >> 3] & 0xFF;
                if (byteVal & (1 << (i & 7))) {
                    const rawItem = wordsArr[i];
                    const pure = Array.isArray(rawItem) ? getPureWordBackend(rawItem[0]) : String(rawItem || '').trim();
                    if (pure) result.push(pure);
                }
            }
            return result;
        } catch (e) {
            return [];
        }
    }
    try {
        const parsed = JSON.parse(raw);
        return Array.isArray(parsed) ? parsed : [];
    } catch (e) {
        return [];
    }
}

function clearLeaderboardCache() {
    try {
        CacheService.getScriptCache().remove('leaderboard_cache_v1');
    } catch (e) {}
}

function searchVocab(keyword) {
    const kw = String(keyword || '').trim().toLowerCase();
    if (!kw) return { success: true, results: [] };

    const allWordsData = getCleanWordsData();
    const prefixMatches = [];
    const otherMatches = [];

    for (let i = 0; i < allWordsData.length; i++) {
        const row = allWordsData[i];
        const rawWord = row[0] ? row[0].toString().trim() : '';
        if (!rawWord) continue;
        const pure = getPureWordBackend(rawWord);
        const pureLower = pure.toLowerCase();
        const meaning = row[1] ? row[1].toString().trim() : '';
        const meaningLower = meaning.toLowerCase();
        const level = parseInt(String(row[2] || '').replace(/\D/g, ''), 10) || 1;

        if (pureLower.indexOf(kw) === 0) {
            prefixMatches.push({ word: rawWord, pureWord: pure, meaning: meaning, level: level });
        } else if (pureLower.indexOf(kw) !== -1 || meaningLower.indexOf(kw) !== -1) {
            otherMatches.push({ word: rawWord, pureWord: pure, meaning: meaning, level: level });
        }
    }

    const combined = prefixMatches.concat(otherMatches).slice(0, 20);
    return { success: true, results: combined };
}

// ==========================================
// 🚀 整合版 doGet (處理系統載入 & LINE 登入回傳)
// ==========================================
function doGet(e) {
  return HtmlService.createTemplateFromFile('Redirect')
    .evaluate()
    .setTitle('Vocab Nexus')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL); 
}

function findUserRow(sheetName, username) {
    if (!username) return -1;
    const cache = CacheService.getScriptCache();
    const cacheKey = `row_${sheetName}_${username}`;
    const cachedRow = cache.get(cacheKey);
    const sheet = ss.getSheetByName(sheetName);
    
    if (cachedRow) {
        let r = parseInt(cachedRow, 10);
        if (r <= sheet.getLastRow() && String(sheet.getRange(r, 1).getValue()).trim() === String(username).trim()) {
            return r;
        }
        cache.remove(cacheKey);
    }
    
    const data = sheet.getRange('A:A').getValues();
    const target = String(username).trim();
    for (let i = 0; i < data.length; i++) {
        if (String(data[i][0]).trim() === target) {
            cache.put(cacheKey, (i + 1).toString(), 3600);
            return i + 1;
        }
    }
    return -1;
}

function hashPassword(username, plainPassword) { 
    return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, username + plainPassword + SYSTEM_SALT)); 
}

// 升級 verifyToken 加入時間驗證
function verifyToken(username, token) {
    if (!username || username === '訪客') return true; 
    if (!token) return false;
    const row = findUserRow(USERS_SHEET_NAME, username);
    if (row === -1) return false;
    
    // 抓取 Token 與 Expiry Date (第 3 與第 7 欄)
    const data = ss.getSheetByName(USERS_SHEET_NAME).getRange(row, 3, 1, 5).getValues()[0];
    const savedToken = data[0];
    const expiryDate = new Date(data[4]); // G 欄為資料陣列索引 4
    
    if (token !== savedToken) return false;
    // 驗證是否過期
    if (data[4] && new Date() > expiryDate) return false; 
    
    return true;
}

function generateEcpayCheckMacValue(paramsObj, hashKey, hashIV) {
    const keys = Object.keys(paramsObj)
        .filter(k => k !== 'CheckMacValue')
        .sort((a, b) => {
            const al = a.toLowerCase();
            const bl = b.toLowerCase();
            return al < bl ? -1 : (al > bl ? 1 : 0);
        });
    let str = 'HashKey=' + hashKey;
    for (let i = 0; i < keys.length; i++) {
        str += '&' + keys[i] + '=' + paramsObj[keys[i]];
    }
    str += '&HashIV=' + hashIV;

    let encodedStr = encodeURIComponent(str).replace(/%20/g, '+').toLowerCase();
    encodedStr = encodedStr
        .replace(/%2d/g, '-')
        .replace(/%5f/g, '_')
        .replace(/%2e/g, '.')
        .replace(/%21/g, '!')
        .replace(/%2a/g, '*')
        .replace(/%28/g, '(')
        .replace(/%29/g, ')');

    const signature = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, encodedStr, Utilities.Charset.UTF_8);
    return signature.map(function(byte) {
        const v = (byte < 0) ? 256 + byte : byte;
        return ('0' + v.toString(16)).slice(-2);
    }).join('').toUpperCase();
}

function doPost(e) {
    try {
        const initCache = CacheService.getScriptCache();
        if (!initCache.get('sheets_initialized_v1')) {
            initializeSheets();
            initCache.put('sheets_initialized_v1', '1', 21600);
        }

        // 攔截綠界 ECPay 伺服器付款結果通知 (Form URL-Encoded 格式)
        if (e && e.parameter && e.parameter.MerchantID && e.parameter.RtnCode !== undefined) {
            const props = PropertiesService.getScriptProperties();
            const expectedMerchantId = props.getProperty('ECPAY_MERCHANT_ID');
            const hashKey = props.getProperty('ECPAY_HASH_KEY');
            const hashIV = props.getProperty('ECPAY_HASH_IV');

            if (!expectedMerchantId || !hashKey || !hashIV) {
                console.error('ECPay 回調驗證失敗：缺少 Script Properties 設定 (ECPAY_MERCHANT_ID / ECPAY_HASH_KEY / ECPAY_HASH_IV)');
                return ContentService.createTextOutput('0|ErrorMessage').setMimeType(ContentService.MimeType.TEXT);
            }

            const receivedMac = String(e.parameter.CheckMacValue || '').trim().toUpperCase();
            const expectedMac = generateEcpayCheckMacValue(e.parameter, hashKey, hashIV);

            if (String(e.parameter.MerchantID) !== String(expectedMerchantId) || !receivedMac || receivedMac !== expectedMac) {
                console.error('ECPay 回調 CheckMacValue 驗簽失敗');
                return ContentService.createTextOutput('0|ErrorMessage').setMimeType(ContentService.MimeType.TEXT);
            }

            if (String(e.parameter.RtnCode) === '1') {
                const username = e.parameter.CustomField1;
                const plan = e.parameter.CustomField2;
                const cycle = e.parameter.CustomField3;
                const promoRow = parseInt(e.parameter.CustomField4, 10);
                
                if (username && plan && cycle) {
                    updateUserPlanBackend(username, plan, cycle);
                }
                if (promoRow && !isNaN(promoRow)) {
                    const promoSheet = ss.getSheetByName(PROMO_CODES_SHEET_NAME);
                    if (promoSheet) {
                        const currentUses = parseInt(promoSheet.getRange(promoRow, 6).getValue(), 10) || 0;
                        promoSheet.getRange(promoRow, 6).setValue(currentUses + 1);
                    }
                }
            }
            return ContentService.createTextOutput('1|OK').setMimeType(ContentService.MimeType.TEXT);
        }

        const output = ContentService.createTextOutput(); 
        output.setMimeType(ContentService.MimeType.JSON);

        const request = JSON.parse(e.postData.contents);
        const action = request.action; 
        const data = request.data || {};
        let result = {};

        const protectedActions = ['saveQuizResult', 'updateUserCredentials', 'bindEmail', 'bindLine', 'unbindLine', 'updateApiKey', 'toggleFavorite', 'uploadAvatarToDrive', 'aiDictionary', 'aiEssayGrading', 'aiMockExamGrading', 'aiTutor', 'createTeam', 'joinTeam', 'leaveTeam', 'syncChat', 'syncDM', 'sendDM', 'syncVocabProgress', 'createOrder', 'createPost', 'likePost', 'commentPost', 'toggleCommentLike', 'getMyInbox', 'manageTeamAdmin', 'kickTeamMember', 'togglePushPref', 'getProfileData', 'getIncorrectQuestions', 'getFavorites', 'getReviewQuestions', 'removeIncorrectQuestion'];
        if (protectedActions.includes(action)) {
            if (!verifyToken(data.username, data.sessionToken)) { 
                return output.setContent(JSON.stringify({ success: false, message: '登入驗證失效，請重新登入。' })); 
            }
        }

        switch (action) {
            case 'handleLineCallback': result = handleLineCallback(data.code, data.state, data.username); break;
            case 'getPosts': result = getPosts(); break;
            case 'createPost': result = createPost(data.username, data.content); break;
            case 'likePost': result = likePost(data.postId, data.username); break;
            case 'commentPost': result = commentPost(data.postId, data.username, data.content, data.replyToId); break;
            case 'toggleCommentLike': result = toggleCommentLike(data.postId, data.commentId, data.username); break;
            case 'getMyInbox': result = getMyInbox(data.username); break;
            case 'syncDM': result = syncDM(data.username, data.otherUser, data.type, data.payload); break;
            case 'manageTeamAdmin': result = manageTeamAdmin(data.teamName, data.username, data.targetUser, data.adminAction); break;
            case 'kickTeamMember': result = kickTeamMember(data.teamName, data.username, data.targetUser); break;
            case 'createOrder': result = createOrder(data.username, data.plan, data.cycle, data.promoCode); break;
            case 'getSystemInfo': result = getSystemInfo(); break; 
            case 'registerUser': result = registerUser(data.username, data.password, data.targetYear, data.email, data.lineUid); break; 
            case 'forgotPassword': result = forgotPassword(data.username, data.email); break;
            case 'bindEmail': result = bindEmail(data.username, data.email); break;
            case 'bindLine': result = bindLine(data.username, data.lineUid); break;
            case 'unbindLine': result = unbindLine(data.username); break;
            case 'submitFeedback': result = submitFeedback(data.username, data.message); break; 
            case 'loginUser': result = loginUser(data.username, data.password, data.lineUid); break;
            case 'getAllQuestions': result = getAllQuestions(data.numQuestions, data.mode, data.quizType, data.customRange, data.rangeStart, data.rangeEnd, data.viewedWords, data.username); break;
            case 'getReviewQuestions': result = getReviewQuestions(data.username, data.amount, data.category); break;
            case 'saveQuizResult': result = saveQuizResult(data.username, data.quizSubmissionData, data.isReviewMode); break; 
            case 'getIncorrectQuestions': result = getIncorrectQuestions(data.username); break;
            case 'removeIncorrectQuestion': result = removeIncorrectQuestion(data.username, data.questionText); break;
            case 'getProfileData': result = getProfileData(data.username); break;
            case 'getFavorites': result = getFavorites(data.username); break;
            case 'toggleFavorite': result = toggleFavorite(data.username, data.word, data.meaning, data.isAdding); break;
            case 'aiDictionary': result = aiDictionary(data.username, data.word); break;
            case 'aiEssayGrading': result = aiEssayGrading(data.username, data.topic, data.essayText); break;
            case 'aiTutor': result = aiTutor(data.username, data.question, data.doubt); break;
            case 'updateUserCredentials': result = updateUserCredentials(data.username, data.newUsername, data.newPassword, data.newTargetYear); break;
            case 'togglePushPref': result = togglePushPref(data.username, data.isEnabled); break;
            case 'updateApiKey': result = updateApiKey(data.username, data.apiKey); break;
            case 'uploadAvatarToDrive': result = uploadAvatarToDrive(data.username, data.base64Img); break;
            case 'getLeaderboardData': result = getLeaderboardData(); break; 
            case 'createTeam': result = createTeam(data.username, data.teamName); break; 
            case 'joinTeam': result = joinTeam(data.username, data.teamCode); break; 
            case 'leaveTeam': result = leaveTeam(data.username); break;
            case 'syncChat': result = syncChat(data.username, data.teamName, data.type, data.payload); break;
            case 'getVocabByLevel': result = getVocabByLevel(data.level); break;
            case 'searchVocab': result = searchVocab(data.keyword); break;
            case 'syncVocabProgress': result = syncVocabProgress(data.username, data.viewedWords); break;
            default: result = { success: false, message: '未知的請求' };
        }
        return output.setContent(JSON.stringify(result));
    } catch (error) { 
        return ContentService.createTextOutput(JSON.stringify({ success: false, message: '伺服器錯誤：' + error.toString() })).setMimeType(ContentService.MimeType.JSON); 
    }
}

// ==========================================
// 綠界真實金流 API
// ==========================================
function getGsatDaysRemainingBackend() {
    const sysInfo = getSystemInfo();
    const now = getTaipeiNow();
    let season = sysInfo && sysInfo.season ? parseInt(sysInfo.season, 10) : getCurrentSeason();
    const parseGsatDate = (rawStr, fallbackSeason) => {
        if (rawStr) {
            const parts = String(rawStr).replace(/-/g, '/').split('/');
            if (parts.length === 3) {
                const d = new Date(parseInt(parts[0], 10), parseInt(parts[1], 10) - 1, parseInt(parts[2], 10));
                if (!isNaN(d.getTime())) return d;
            }
            const parsed = new Date(rawStr);
            if (!isNaN(parsed.getTime())) return parsed;
        }
        return new Date(fallbackSeason === 116 ? 2027 : fallbackSeason + 1911, 0, fallbackSeason === 116 ? 22 : 16);
    };

    let examDate = parseGsatDate(sysInfo ? sysInfo.gsatDate : null, season);
    let diffDays = Math.floor((examDate.getTime() - now.getTime()) / (1000 * 60 * 60 * 24));

    if (diffDays < 0) {
        const nextSeason = season + 1;
        let nextDateStr = null;
        const configSheet = ss.getSheetByName(SYSTEM_CONFIG_SHEET_NAME);
        if (configSheet) {
            const rows = configSheet.getDataRange().getValues();
            for (let i = 1; i < rows.length; i++) {
                if (parseInt(rows[i][0], 10) === nextSeason) {
                    const rawDate = rows[i][1];
                    if (rawDate instanceof Date) {
                        const m = rawDate.getMonth() + 1;
                        const day = rawDate.getDate();
                        nextDateStr = rawDate.getFullYear() + '/' + (m < 10 ? '0' + m : m) + '/' + (day < 10 ? '0' + day : day);
                    } else if (rawDate) {
                        nextDateStr = rawDate.toString();
                    }
                    break;
                }
            }
        }
        examDate = parseGsatDate(nextDateStr, nextSeason);
        diffDays = Math.floor((examDate.getTime() - now.getTime()) / (1000 * 60 * 60 * 24));
    }
    return Math.max(1, diffDays);
}

function createOrder(username, plan, cycle, promoCode) {
    let targetNameTW = '';
    let targetPrice = 0;
    const isShortGsatSprint = (cycle === 'gsat') ? (getGsatDaysRemainingBackend() <= 75) : false;
    
    if (plan === 'Pro') {
        if (cycle === 'year' || cycle === 'yearly') { targetNameTW = 'Pro 專業版 (年繳)'; targetPrice = 1650; }
        else if (cycle === 'gsat') { targetNameTW = 'Pro 專業版 (學測衝刺)'; targetPrice = isShortGsatSprint ? 249 : 499; }
        else { targetNameTW = 'Pro 專業版 (月繳)'; targetPrice = 150; }
    } else { 
        if (cycle === 'year' || cycle === 'yearly') { targetNameTW = 'Ultra 旗艦版 (年繳)'; targetPrice = 2990; }
        else if (cycle === 'gsat') { targetNameTW = 'Ultra 旗艦版 (學測衝刺)'; targetPrice = isShortGsatSprint ? 499 : 990; }
        else { targetNameTW = 'Ultra 旗艦版 (月繳)'; targetPrice = 299; }
    }
    
    // 🎁 折扣碼處理邏輯 (改由試算表動態讀取)
    let isFreeUpgrade = false;
    let promoMatched = false;
    let promoRowToUpdate = null;
    
    if (promoCode) {
        const promoSheet = ss.getSheetByName(PROMO_CODES_SHEET_NAME);
        if (promoSheet) {
            const data = promoSheet.getDataRange().getValues();
            // A欄: 折扣碼 | B欄: 類型 (FREE/AMOUNT/PERCENT) | C欄: 折扣數值 | D欄: 可使用次數 | E欄: 使用期限 | F欄: 已使用次數
            for (let i = 1; i < data.length; i++) {
                const codeInSheet = String(data[i][0]).toUpperCase().trim();
                if (codeInSheet === promoCode.toUpperCase().trim()) {
                    promoMatched = true;
                    
                    const type = String(data[i][1]).toUpperCase().trim();
                    const value = parseFloat(data[i][2]) || 0;
                    const maxUses = data[i][3] !== '' ? parseInt(data[i][3], 10) : null;
                    const expiryDate = data[i][4] ? new Date(data[i][4]) : null;
                    const currentUses = parseInt(data[i][5], 10) || 0;
                    
                    // 檢查使用期限
                    if (expiryDate && new Date() > expiryDate) {
                        return { success: false, message: '此折扣碼已超過使用期限，無法使用！' };
                    }
                    // 檢查使用次數
                    if (maxUses !== null && !isNaN(maxUses) && currentUses >= maxUses) {
                        return { success: false, message: '此折扣碼已被使用完畢！' };
                    }

                    promoRowToUpdate = i + 1; // 記錄列號以便後續增加使用次數
                    
                    if (type === 'FREE') {
                        targetPrice = 0;
                        isFreeUpgrade = true;
                    } else if (type === 'AMOUNT') {
                        targetPrice = Math.max(0, targetPrice - value);
                        targetNameTW += ` (折扣碼 -${value})`;
                    } else if (type === 'PERCENT') {
                        targetPrice = Math.floor(targetPrice * (100 - value) / 100);
                        targetNameTW += ` (折扣碼 ${value}% Off)`;
                    }
                    break;
                }
            }
        }
    }
    
    if (promoCode && !promoMatched) {
        return { success: false, message: '無效的折扣碼，請重新確認！' };
    }
    
    // 如果折扣後為 0 元 (或觸發免費試用神券)，直接回傳免費升級，免走綠界
    if (targetPrice <= 0 || isFreeUpgrade) {
        if (promoRowToUpdate) {
            const promoSheet = ss.getSheetByName(PROMO_CODES_SHEET_NAME);
            const currentUses = parseInt(promoSheet.getRange(promoRowToUpdate, 6).getValue()) || 0;
            promoSheet.getRange(promoRowToUpdate, 6).setValue(currentUses + 1); // 增加使用次數
        }
        updateUserPlanBackend(username, plan, cycle); // 真實寫入試算表
        return { success: true, isFreeUpgrade: true, finalPrice: 0 };
    }
                            
    // 綠界機密金鑰：嚴格由 Google Apps Script 指令碼屬性讀取（不保留明文預設值）
    const props = PropertiesService.getScriptProperties();
    const merchantID = props.getProperty('ECPAY_MERCHANT_ID');
    const hashKey = props.getProperty('ECPAY_HASH_KEY');
    const hashIV = props.getProperty('ECPAY_HASH_IV');

    if (!merchantID || !hashKey || !hashIV) {
        console.error('createOrder 失敗：缺少 ECPay 指令碼屬性 (ECPAY_MERCHANT_ID / ECPAY_HASH_KEY / ECPAY_HASH_IV)');
        return { success: false, message: '金流系統尚未完成設定，請聯絡系統管理員。' };
    }
    
    const tradeNo = "VM" + new Date().getTime(); 
    const tradeDate = Utilities.formatDate(new Date(), "Asia/Taipei", "yyyy/MM/dd HH:mm:ss");
    
    const params = {
      MerchantID: merchantID,
      MerchantTradeNo: tradeNo,
      MerchantTradeDate: tradeDate,
      PaymentType: 'aio',
      TotalAmount: targetPrice.toString(),
      TradeDesc: 'Vocab Nexus ' + targetNameTW,
      ItemName: targetNameTW,
      ReturnURL: 'https://script.google.com/macros/s/AKfycbyyjXQY6TfvKy8BLp5N3kv328Om9yZav_eQADKHUfxrNl7KOatJP_RmgKzA94DJiogJ/exec',
      ClientBackURL: 'https://vocab.yangtechnology.com/', 
      ChoosePayment: 'Credit',
      EncryptType: '1',
      CustomField1: String(username || ''),
      CustomField2: String(plan || ''),
      CustomField3: String(cycle || ''),
      CustomField4: promoRowToUpdate ? String(promoRowToUpdate) : ''
    };
    
    let keys = Object.keys(params).sort();
    let str = "HashKey=" + hashKey;
    for (let i = 0; i < keys.length; i++) {
      str += "&" + keys[i] + "=" + params[keys[i]];
    }
    str += "&HashIV=" + hashIV;
    
    let encodedStr = encodeURIComponent(str).replace(/%20/g, '+').toLowerCase();
    encodedStr = encodedStr.replace(/%2d/g, '-').replace(/%5f/g, '_').replace(/%2e/g, '.').replace(/%21/g, '!');
    encodedStr = encodedStr.replace(/%2a/g, '*').replace(/%28/g, '(').replace(/%29/g, ')');
    
    let signature = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, encodedStr, Utilities.Charset.UTF_8);
    let mac = signature.map(function(byte) {
      let v = (byte < 0) ? 256 + byte : byte;
      return ("0" + v.toString(16)).slice(-2);
    }).join("").toUpperCase();
    
    params.CheckMacValue = mac;
    
    return { success: true, ecpayParams: params };
}

function getRandomElements(arr, count) {
    let result = new Array(count), len = arr.length, taken = new Array(len);
    if (count > len) count = len;
    while (count--) {
        let x = Math.floor(Math.random() * len);
        result[count] = arr[x in taken ? taken[x] : x];
        taken[x] = --len in taken ? taken[len] : len;
    }
    return result;
}

function getSystemInfo() {
    let season = getCurrentSeason(); 
    let configSheet = ss.getSheetByName(SYSTEM_CONFIG_SHEET_NAME); 
    let gsatDateStr = null;
    if (configSheet) {
        let data = configSheet.getDataRange().getValues();
        for (let i = 1; i < data.length; i++) {
            if (parseInt(data[i][0]) === season) {
                let rawDate = data[i][1];
                if (rawDate instanceof Date) {
                    let m = rawDate.getMonth() + 1; let d = rawDate.getDate();
                    gsatDateStr = rawDate.getFullYear() + '/' + (m<10?'0'+m:m) + '/' + (d<10?'0'+d:d);
                } else if (rawDate) { gsatDateStr = rawDate.toString(); }
                break;
            }
        }
    }
    return { success: true, season: season, gsatDate: gsatDateStr };
}

// 🚀 強力剝除詞性標籤 (精準升級版，不誤刪 saving(s))
function getPureWordBackend(rawWord) {
    if (!rawWord) return '';
    let w = rawWord.toString().trim();
    const pos = '(?:aux|interj|int|prep|conj|pron|adj|adv|det|num|art|phr|abbr|vi|vt|pl|sb|sth|n|v|a|u|c)';
    const parenRe = new RegExp('\\s*\\(' + pos + '(?:[\\.\\/\\s,;]*' + pos + ')*[\\.\\/]*\\)\\s*$', 'i');
    const tailRe = new RegExp('\\s+' + pos + '[\\.\\/]+(?:\\s*[,\\/]?\\s*' + pos + '[\\.\\/]*)*\\s*$', 'i');
    w = w.replace(parenRe, '').replace(tailRe, '');
    return w.trim();
}

function getPureMeaningBackend(rawMeaning) {
    if (!rawMeaning) return '';
    let m = rawMeaning.toString();
    return m.replace(/\s*[\(（].*?[\)）]\s*/g, '').trim();
}

function getCleanWordsData() { 
    const wordsSheet = ss.getSheetByName(QUIZ_DATA_SHEET_NAME); 
    const lastRow = wordsSheet.getLastRow(); 
    if (lastRow < 2) return []; 
    return wordsSheet.getRange(2, 1, lastRow - 1, 4).getValues()
        .map(row => [row[0] ? row[0].toString().trim() : '', row[1], row[2], row[3]]); 
}

// LINE 登入與綁定回傳處理
function handleLineCallback(code, state, currentUsername) {
    try {
        var redirectUri = "https://vocab.yangtechnology.com/";
        var lineClientSecret = PropertiesService.getScriptProperties().getProperty('LINE_CLIENT_SECRET');
        if (!lineClientSecret) {
            console.error('handleLineCallback 失敗：尚未設定 Script Properties 中的 LINE_CLIENT_SECRET');
            return { success: false, message: 'LINE 登入服務尚未完成設定，請聯絡系統管理員。' };
        }
        
        // 取得 LINE 的 Token
        var tokenResponse = UrlFetchApp.fetch("https://api.line.me/oauth2/v2.1/token", {
            "method": "post",
            "payload": {
                "grant_type": "authorization_code",
                "code": code,
                "redirect_uri": redirectUri,
                "client_id": "2011878497",
                "client_secret": lineClientSecret
            }
        });
        var tokenData = JSON.parse(tokenResponse.getContentText());
        
        // 取得 userId (UID)
        var profileResponse = UrlFetchApp.fetch("https://api.line.me/v2/profile", {
            "method": "get",
            "headers": {
                "Authorization": "Bearer " + tokenData.access_token
            }
        });
        var profileData = JSON.parse(profileResponse.getContentText());
        var userUID = profileData.userId; 

        // 🔧 修復：當 state === 'bind' 時，直接在後端完成綁定寫入試算表
        if (state === 'bind') {
            if (!currentUsername) return { success: false, message: '找不到欲綁定的登入帳號，請先登入後再試！' };
            return bindLine(currentUsername, userUID);
        }
        
        var sheet = ss.getSheetByName(USERS_SHEET_NAME);
        var data = sheet.getDataRange().getValues();
        var foundUser = null;
        var foundToken = null;
        
        for (var i = 1; i < data.length; i++) {
            if (String(data[i][7]) === String(userUID)) {
                foundUser = data[i][0]; // 抓對應的 Username
                foundToken = data[i][2]; // 抓既有的 Token，不重新產生以免踢掉其他裝置
                
                // 如果沒有 Token 才重新產生
                if (!foundToken) {
                    foundToken = Utilities.base64Encode(Utilities.getUuid());
                    sheet.getRange(i + 1, 3).setValue(foundToken);
                }
                
                // 更新過期時間
                var expiryDate = new Date();
                expiryDate.setDate(expiryDate.getDate() + 14); 
                sheet.getRange(i + 1, 7).setValue(expiryDate);
                break;
            }
        }

        if (foundUser) {
            return { success: true, user: foundUser, token: foundToken, lineUid: userUID };
        } else {
            return { success: false, isNewLine: true, lineUid: userUID };
        }
    } catch(err) {
        return { success: false, message: 'LINE API 驗證失敗: ' + err.toString() };
    }
}

// 🚀 新增支援寫入 lineUid
function registerUser(username, password, targetYear, email, lineUid) { 
    const usersSheet = ss.getSheetByName(USERS_SHEET_NAME); 
    const summarySheet = ss.getSheetByName(USER_SUMMARY_SHEET_NAME); 
    const lock = LockService.getScriptLock(); 
    try { 
        lock.waitLock(10000); 
        if (findUserRow(USERS_SHEET_NAME, username) !== -1) return { success: false, message: '帳號已註冊。' }; 
        const serverHash = hashPassword(username, password); 
        const token = Utilities.base64Encode(Utilities.getUuid()); 
        
        let expiryDate = new Date();
        expiryDate.setDate(expiryDate.getDate() + 14);
        
        // 寫入 Users，格式為 Username, Password, Token, RegDate, Avatar, Email, TokenExpiry, LineUID
        usersSheet.appendRow([username, serverHash, token, new Date(), '👤', email || '', expiryDate, lineUid || '']); 
        
        let safeYear = parseInt(targetYear) || getCurrentSeason(); 
        // 寫入 UserSummary，包含 VocabProgress 的空陣列
        summarySheet.appendRow([username, 0, 0, new Date(0), '👤', 0, false, '', 0, 0, new Date(), 0, safeYear, '', '', '{}', '', '[]']); 
        return { success: true, message: '註冊成功！' }; 
    } catch (e) { return { success: false, message: '註冊發生錯誤：' + e.message }; 
    } finally { lock.releaseLock(); } 
}

// 🚀 支援自動綁定 LINE
function loginUser(username, password, lineUid) { 
    const row = findUserRow(USERS_SHEET_NAME, username); 
    if (row === -1) return { success: false, message: '帳號不存在。' }; 
    const usersSheet = ss.getSheetByName(USERS_SHEET_NAME);
    // 抓取到第 8 欄
    const userData = usersSheet.getRange(row, 1, 1, 8).getValues()[0]; 
    const unSaltedHash = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, password));
    const saltedHash = hashPassword(username, password);
    
    if (unSaltedHash === userData[1] || saltedHash === userData[1]) { 
        if (unSaltedHash === userData[1]) { usersSheet.getRange(row, 2).setValue(saltedHash); }
        
        let finalToken = userData[2];
        let expiryDate = new Date(userData[6]);
        
        // 多裝置登入管理
        if (!finalToken || new Date() > expiryDate) {
            finalToken = Utilities.base64Encode(Utilities.getUuid());
            expiryDate = new Date();
            expiryDate.setDate(expiryDate.getDate() + 14); 
            
            usersSheet.getRange(row, 3).setValue(finalToken);
            usersSheet.getRange(row, 7).setValue(expiryDate);
        }
        
        // 若帶有 pendingLineUid 且目前資料庫沒綁定，就在背景幫他綁好 (第 8 欄)
        if (lineUid && !userData[7]) {
            usersSheet.getRange(row, 8).setValue(lineUid);
        }
        
        let hasEmail = userData[5] ? true : false;
        return { success: true, user: username, token: finalToken, needsEmail: !hasEmail }; 
    } else { 
        return { success: false, message: '密碼錯誤。' }; 
    }
}

// 🚀 新增同步單字進度 API（Bitmask + Base64 壓縮格式 BM1:）
function syncVocabProgress(username, viewedWords) {
    try {
        const row = findUserRow(USER_SUMMARY_SHEET_NAME, username);
        if (row === -1) return { success: false, message: '找不到使用者' };
        const sheet = ss.getSheetByName(USER_SUMMARY_SHEET_NAME);
        const encoded = encodeVocabBitmask(viewedWords || []);
        // 將壓縮後進度寫入第 18 欄
        sheet.getRange(row, 18).setValue(encoded);
        return { success: true };
    } catch(e) {
        return { success: false, message: e.toString() };
    }
}

function generateTeamCode() { return Math.random().toString(36).substring(2, 8).toUpperCase(); }

function pushSystemMessage(teamName, text) {
    const chatSheet = ss.getSheetByName('TeamChat');
    const msgObj = { id: 'sys_' + Date.now() + Math.floor(Math.random()*1000), sender: 'System', text: text, time: Utilities.formatDate(new Date(), "Asia/Taipei", "HH:mm"), rawTime: new Date().toISOString() };
    chatSheet.appendRow([teamName, msgObj.id, 'System', JSON.stringify(msgObj), new Date()]);
}

function createTeam(username, teamName) {
    const lock = LockService.getScriptLock();
    try {
        lock.waitLock(5000);
        const teamsSheet = ss.getSheetByName('Teams');
        const summarySheet = ss.getSheetByName(USER_SUMMARY_SHEET_NAME);
        const teamData = teamsSheet.getDataRange().getValues();
        for(let i = 1; i < teamData.length; i++) {
            if(teamData[i][1] === teamName) return { success: false, message: "戰隊名稱已被使用！" };
        }
        const code = generateTeamCode();
        teamsSheet.appendRow([code, teamName, username, new Date()]);
        const row = findUserRow(USER_SUMMARY_SHEET_NAME, username);
        if (row !== -1) summarySheet.getRange(row, 17).setValue(teamName);
        
        pushSystemMessage(teamName, `${username} 已建立戰隊「${teamName}」。`);
        clearLeaderboardCache();
        return { success: true, message: `戰隊「${teamName}」建立成功！`, code: code, teamName: teamName };
    } catch(e) { return { success: false, message: e.message }; 
    } finally { lock.releaseLock(); }
}

function joinTeam(username, teamCode) {
    const lock = LockService.getScriptLock();
    try {
        lock.waitLock(5000);
        const teamsSheet = ss.getSheetByName('Teams');
        const summarySheet = ss.getSheetByName(USER_SUMMARY_SHEET_NAME);
        const teamData = teamsSheet.getDataRange().getValues();
        let targetTeamName = "";
        for(let i = 1; i < teamData.length; i++) {
            if(teamData[i][0] === teamCode.toUpperCase()) { targetTeamName = teamData[i][1]; break; }
        }
        if (!targetTeamName) return { success: false, message: "找不到此代碼的戰隊！" };
        const row = findUserRow(USER_SUMMARY_SHEET_NAME, username);
        if (row === -1) return { success: false, message: "找不到使用者" };
        summarySheet.getRange(row, 17).setValue(targetTeamName); 
        
        pushSystemMessage(targetTeamName, `${username} 已加入戰隊。`);
        clearLeaderboardCache();
        return { success: true, message: `成功加入戰隊：${targetTeamName}`, teamName: targetTeamName };
    } catch(e) { return { success: false, message: e.message }; 
    } finally { lock.releaseLock(); }
}

function cleanupEmptyTeams() {
    const teamsSheet = ss.getSheetByName('Teams');
    const summarySheet = ss.getSheetByName(USER_SUMMARY_SHEET_NAME);
    const chatSheet = ss.getSheetByName('TeamChat');

    const usersData = summarySheet.getDataRange().getValues();
    const teamCounts = {};
    for (let i = 1; i < usersData.length; i++) {
        let t = usersData[i][16] ? usersData[i][16].toString().trim() : '';
        if (t) teamCounts[t] = (teamCounts[t] || 0) + 1;
    }

    const teamsData = teamsSheet.getDataRange().getValues();
    const newTeamsData = [teamsData[0]]; 
    const validTeamNames = new Set();
    
    for (let i = 1; i < teamsData.length; i++) {
        let tName = teamsData[i][1];
        if (teamCounts[tName] > 0) {
            newTeamsData.push(teamsData[i]);
            validTeamNames.add(tName); 
        }
    }
    
    if (newTeamsData.length !== teamsData.length) {
        teamsSheet.clearContents();
        teamsSheet.getRange(1, 1, newTeamsData.length, newTeamsData[0].length).setValues(newTeamsData);
    }

    const chatData = chatSheet.getDataRange().getValues();
    if (chatData.length > 1) {
        const newChatData = [chatData[0]]; 
        for (let i = 1; i < chatData.length; i++) {
            if (validTeamNames.has(chatData[i][0])) {
                newChatData.push(chatData[i]);
            }
        }
        if (newChatData.length !== chatData.length) {
            chatSheet.clearContents();
            chatSheet.getRange(1, 1, newChatData.length, newChatData[0].length).setValues(newChatData);
        }
    }
}

function leaveTeam(username) {
    const lock = LockService.getScriptLock();
    try {
        lock.waitLock(5000);
        const summarySheet = ss.getSheetByName(USER_SUMMARY_SHEET_NAME);
        const row = findUserRow(USER_SUMMARY_SHEET_NAME, username);
        if (row !== -1) {
            const teamName = summarySheet.getRange(row, 17).getValue();
            summarySheet.getRange(row, 17).setValue('');
            if(teamName) pushSystemMessage(teamName, `${username} 已退出戰隊。`);
            cleanupEmptyTeams();
            clearLeaderboardCache();
            return { success: true, message: "已成功退出戰隊。" };
        }
        return { success: false, message: "找不到使用者" };
    } catch(e) { return { success: false, message: e.message }; 
    } finally { lock.releaseLock(); }
}

function syncChat(username, teamName, type, payload) {
    if (!teamName) return { success: false };
    const chatSheet = ss.getSheetByName('TeamChat');
    const cache = CacheService.getScriptCache();
    const cacheKey = `chat_${teamName}`;
    const lock = LockService.getScriptLock();
    
    try {
        if (type === 'get') {
            const cachedChat = cache.get(cacheKey);
            if (cachedChat) {
                return { success: true, messages: JSON.parse(cachedChat) };
            }

            const summarySheet = ss.getSheetByName(USER_SUMMARY_SHEET_NAME);
            const usersData = summarySheet.getDataRange().getValues();
            const avatarMap = {};
            for(let i=1; i<usersData.length; i++) { avatarMap[usersData[i][0]] = usersData[i][4] || '👤'; }

            const data = chatSheet.getDataRange().getValues();
            let msgs = [];
            for (let i = 1; i < data.length; i++) {
                if (data[i][0] === teamName) {
                    let m = JSON.parse(data[i][3]);
                    m.avatar = m.sender === 'System' ? '🤖' : (avatarMap[m.sender] || '👤');
                    let senderRow = usersData.find(ud => ud[0] === m.sender);
                    if (senderRow) {
                        let senderLog = {};
                        try { senderLog = JSON.parse(senderRow[15] || '{}'); } catch(e) {}
                        m.streak = getStreak(senderLog);
                    } else { m.streak = 0; }
                    msgs.push(m);
                }
            }
            
            const finalMsgs = msgs.slice(-60);
            cache.put(cacheKey, JSON.stringify(finalMsgs), 60);
            return { success: true, messages: finalMsgs };
        }
        
        lock.waitLock(5000);
        
        cache.remove(cacheKey);
        
        if (type === 'send') {
            chatSheet.appendRow([teamName, payload.id, username, JSON.stringify(payload), new Date()]);
            return { success: true };
        }
        
        if (type === 'replace') {
            const data = chatSheet.getDataRange().getValues();
            for (let i = data.length - 1; i >= 1; i--) {
                if (data[i][0] === teamName && data[i][1] === payload.id) {
                    chatSheet.getRange(i+1, 4).setValue(JSON.stringify(payload));
                    return { success: true };
                }
            }
            return { success: false, message: '找不到該訊息' };
        }

        if (type === 'unsend') {
            const data = chatSheet.getDataRange().getValues();
            for (let i = data.length - 1; i >= 1; i--) {
                if (data[i][0] === teamName && data[i][1] === payload.id) {
                    let msgObj = JSON.parse(data[i][3]);
                    if (msgObj.sender !== username) return { success: false, message: '無權限' };
                    let msgTime = new Date(msgObj.rawTime).getTime();
                    if (new Date().getTime() - msgTime <= 2 * 60 * 60 * 1000) { 
                        msgObj.text = '此訊息已收回';
                        msgObj.reactions = {};
                        chatSheet.getRange(i+1, 4).setValue(JSON.stringify(msgObj));
                        return { success: true };
                    } else { return { success: false, message: '超過兩小時無法收回喔！' }; }
                }
            }
            return { success: false, message: '找不到該訊息' };
        }
        
    } catch(e) { return { success: false, message: e.message }; 
    } finally { lock.releaseLock(); }
}

// 🚀 自訂範圍測驗更新（含後端配額與方案權限驗證）
function getAllQuestions(numQuestions, mode, quizTypeStr, customRange, rangeStart, rangeEnd, viewedWords, username) { 
    customRange = customRange || 'all';
    const qTypeNormalized = String(quizTypeStr || '1');
    const reqCount = parseInt(numQuestions, 10) || 10;

    if (username && username !== 'Guest' && username !== '訪客') {
        const summarySheet = ss.getSheetByName(USER_SUMMARY_SHEET_NAME);
        const uRow = findUserRow(USER_SUMMARY_SHEET_NAME, username);
        if (uRow !== -1 && summarySheet) {
            const uData = summarySheet.getRange(uRow, 1, 1, 21).getValues()[0];
            let plan = uData[18] || 'Basic';
            const expiryDate = uData[20];
            if (plan !== 'Basic' && expiryDate) {
                let toleranceDate = new Date(expiryDate);
                toleranceDate.setDate(toleranceDate.getDate() + 1);
                if (new Date() > toleranceDate) {
                    plan = 'Basic';
                }
            }

            if (plan === 'Basic') {
                if (qTypeNormalized === '3' || customRange !== 'all') {
                    return { success: false, error: '此為 PRO 專屬功能，升級方案即可解鎖。' };
                }
                let actLog = {};
                try { actLog = JSON.parse(uData[15] || '{}'); } catch(e) {}
                const todayQKey = '_q_' + getTaipeiDateString();
                const todayAnswered = parseInt(actLog[todayQKey], 10) || 0;
                if (todayAnswered + reqCount > 50) {
                    return { success: false, error: '今日基本版測驗額度已達 50 題上限，升級 PRO 即可無限刷題。' };
                }
            }
        }
    }

    const allWordsData = getCleanWordsData(); 
    if (allWordsData.length < 5) return { error: "資料庫單字不足", totalQuestions: 0 }; 
    
    let pool = [];

    if (customRange === 'favorites') {
        if (!username || username === 'Guest' || username === '訪客') {
            return { error: "請先登入帳號才能測驗不熟單字！", totalQuestions: 0 };
        }
        const favSheet = ss.getSheetByName(FAVORITES_SHEET_NAME);
        if (!favSheet || favSheet.getLastRow() < 2) {
            return { error: "目前尚未收藏任何不熟單字！", totalQuestions: 0 };
        }
        const wordLookup = {};
        allWordsData.forEach(row => {
            const key = getPureWordBackend(row[0]).toLowerCase();
            if (key && !wordLookup[key]) wordLookup[key] = row;
        });
        const favData = favSheet.getRange(2, 1, favSheet.getLastRow() - 1, 3).getValues();
        const seenFav = new Set();
        favData.forEach(fRow => {
            if (String(fRow[0]) !== String(username)) return;
            const rawFavWord = String(fRow[1] || '').trim();
            const pureFav = getPureWordBackend(rawFavWord);
            const normKey = pureFav.toLowerCase();
            if (!normKey || seenFav.has(normKey)) return;
            seenFav.add(normKey);

            const matched = wordLookup[normKey];
            const rawFavMeaning = String(fRow[2] || '').trim();
            if (matched) {
                const useMeaning = !isPlaceholderMeaningBackend(rawFavMeaning) ? rawFavMeaning : matched[1];
                pool.push([matched[0], useMeaning, matched[2] ? matched[2].toString() : "1"]);
            } else if (rawFavMeaning && !isPlaceholderMeaningBackend(rawFavMeaning)) {
                pool.push([rawFavWord, rawFavMeaning, "1"]);
            } else {
                const lookedUp = lookupRealMeaningBackend(rawFavWord, {});
                pool.push([rawFavWord, lookedUp || rawFavMeaning || "自訂單字", "1"]);
            }
        });
        if (pool.length === 0) return { error: "目前尚未收藏任何不熟單字！", totalQuestions: 0 };
        let finalFavCount = Math.min(reqCount, pool.length);
        let finalFavQuizWords = getRandomElements(pool, finalFavCount);
        return buildQuizResponse(finalFavQuizWords, allWordsData, qTypeNormalized);
    }
    
    allWordsData.forEach(row => {
        let lvl = row[2] ? row[2].toString() : "1";
        if (mode && mode !== 'mixed' && lvl !== mode) return;
        
        let rawWord = row[0].toString().trim();
        let pureWord = getPureWordBackend(rawWord);
        
        if (customRange === 'today') {
            if (!viewedWords || viewedWords.indexOf(pureWord) === -1) return;
        } else if (customRange === 'range') {
            let sChar = (rangeStart || 'A').toUpperCase();
            let eChar = (rangeEnd || 'Z').toUpperCase();
            let fChar = pureWord.charAt(0).toUpperCase();
            if (fChar < sChar || fChar > eChar) return;
        }
        pool.push(row);
    });

    let finalCount = (customRange === 'today') ? Math.min(reqCount, pool.length) : reqCount;
    if (pool.length === 0) return { error: "沒有符合範圍的單字", totalQuestions: 0 };
    
    let finalQuizWords = getRandomElements(pool, finalCount); 
    return buildQuizResponse(finalQuizWords, allWordsData, qTypeNormalized); 
}

function getReviewQuestions(username, amount, category) { 
    migrateLegacyIncorrectSheet(username);
    const sheet = getOrCreateIncorrectWordsSheet(); 
    if (!sheet || sheet.getLastRow() < 2) return { error: "沒有待複習錯題！", totalQuestions: 0 }; 
    const data = sheet.getDataRange().getValues(); 
    const now = getTaipeiNow(); 
    
    let dueQuestions = data.slice(1).filter(row => { 
        if (String(row[0]) !== String(username)) return false;
        let nextDate = new Date(row[5]); 
        if (isNaN(nextDate.getTime())) nextDate = now; 
        
        let isDue = (nextDate <= now && row[1] && row[1].toString().trim() !== '' && row[1] !== 'DELETE_ME');
        if (!isDue) return false;
        
        let stage = parseInt(row[6]) || 0;
        if (category === '1' && stage > 1) return false;
        if (category === '2' && stage !== 2) return false;
        if (category === '3' && stage !== 3) return false;
        
        return true;
    }); 
    
    if (dueQuestions.length === 0) return { error: "此類別無待複習單字！", totalQuestions: 0 }; 
    
    // 隨機打亂並取指定數量
    dueQuestions.sort(() => 0.5 - Math.random());
    let fetchAmount = parseInt(amount) || 20;
    if (fetchAmount === 9999) fetchAmount = dueQuestions.length; // 全部
    dueQuestions = dueQuestions.slice(0, fetchAmount);
    
    const allWordsData = getCleanWordsData(); 
    let finalQuizWords = []; 
    dueQuestions.forEach(item => { 
        const historyWord = item[1] ? item[1].toString().trim() : ''; 
        const cleanHistoryItem = getPureWordBackend(historyWord); 
        const historyMeaning = item[3] ? item[3].toString().trim() : ''; 
        let match = allWordsData.find(w => w[0] === cleanHistoryItem || w[1] === historyWord || w[0] === historyWord); 
        if (!match && historyMeaning) { match = allWordsData.find(w => w[1] === historyMeaning); } 
        if (match) finalQuizWords.push(match); 
    }); 
    if(finalQuizWords.length === 0) return { error: "匹配資料失敗：單字可能已被刪除", totalQuestions: 0 }; 
    return buildQuizResponse(finalQuizWords, allWordsData, '1'); 
}

function buildQuizResponse(finalQuizWords, allWordsData, quizTypeStr) { 
    const allMeanings = allWordsData.map(row => getPureMeaningBackend(row[1])).filter(Boolean); 
    const allWords = allWordsData.map(row => getPureWordBackend(row[0])).filter(Boolean); 
    const uniqueMeanings = Array.from(new Set(allMeanings)); 
    const uniqueWords = Array.from(new Set(allWords)); 
    
    const questions = finalQuizWords.map((wordData, index) => { 
        const correctWord = getPureWordBackend(wordData[0]); 
        const correctMeaning = getPureMeaningBackend(wordData[1]); 
        const level = wordData[2];
        
        let availableTypes = ['en2ch', 'ch2en']; 
        if (quizTypeStr === '2') availableTypes = ['en2ch', 'ch2en', 'listen']; 
        if (quizTypeStr === '3') availableTypes = ['en2ch', 'ch2en', 'listen', 'spell']; 
        
        const qType = availableTypes[index % availableTypes.length]; 
        let questionText, correctAnswer, instruction; 
        let options = []; 
        
        if (qType === 'en2ch') { 
            questionText = correctWord; correctAnswer = correctMeaning; instruction = '請選出正確的中文意思'; 
            let incorrectOptions = getRandomElements(uniqueMeanings.filter(item => item !== correctAnswer), 3); 
            options = getRandomElements([correctAnswer].concat(incorrectOptions), 4); 
        } else if (qType === 'ch2en') { 
            questionText = correctMeaning; correctAnswer = correctWord; instruction = '請選出正確的英文單字'; 
            let incorrectOptions = getRandomElements(uniqueWords.filter(item => item !== correctAnswer), 3); 
            options = getRandomElements([correctAnswer].concat(incorrectOptions), 4); 
        } else if (qType === 'listen') { 
            questionText = 'AUDIO_ONLY'; correctAnswer = correctMeaning; instruction = '請聽發音並選出正確的中文意思'; 
            let incorrectOptions = getRandomElements(uniqueMeanings.filter(item => item !== correctAnswer), 3); 
            options = getRandomElements([correctAnswer].concat(incorrectOptions), 4); 
        } else if (qType === 'spell') { 
            questionText = correctMeaning; correctAnswer = correctWord; instruction = '請依據中文，拼寫出完整的英文單字'; options = []; 
        } 
        
        return { id: index, qType: qType, questionText: questionText, correctWord: correctWord, correctMeaning: correctMeaning, level: level, instruction: instruction, options: options, correctAnswer: correctAnswer }; 
    }); 
    return { success: true, questions: getRandomElements(questions, questions.length), totalQuestions: questions.length }; 
}

function isStreakDayCompleted(activityLog, dateStr) {
    if (!activityLog) return false;
    const qKey = '_q_' + dateStr;
    if (activityLog[qKey] !== undefined) {
        return (parseInt(activityLog[qKey], 10) || 0) >= 10;
    }
    return (parseInt(activityLog[dateStr], 10) || 0) > 0;
}

// 🚀 計算打卡天數（每日完成 10 題以上，含錯題複習；無 _q_ 舊資料維持相容）
function getStreak(activityLog) {
    let checkInDays = 0;
    let d = getTaipeiNow();
    let todayStr = Utilities.formatDate(d, "Asia/Taipei", "yyyy-MM-dd");
    
    if (isStreakDayCompleted(activityLog, todayStr)) {
        checkInDays++;
        d.setDate(d.getDate() - 1);
        while (true) {
            let dateStr = Utilities.formatDate(d, "Asia/Taipei", "yyyy-MM-dd");
            if (isStreakDayCompleted(activityLog, dateStr)) { checkInDays++; d.setDate(d.getDate() - 1); } else break;
        }
    } else {
        d.setDate(d.getDate() - 1);
        let dateStr = Utilities.formatDate(d, "Asia/Taipei", "yyyy-MM-dd");
        if (isStreakDayCompleted(activityLog, dateStr)) {
            checkInDays++;
            d.setDate(d.getDate() - 1);
            while (true) {
                let ds = Utilities.formatDate(d, "Asia/Taipei", "yyyy-MM-dd");
                if (isStreakDayCompleted(activityLog, ds)) { checkInDays++; d.setDate(d.getDate() - 1); } else break;
            }
        }
    }
    return checkInDays;
}

function saveQuizResult(username, quizSubmissionData, isReviewMode) { 
    const wrongQs = quizSubmissionData.filter(q => !q.isCorrect); 
    const rightQs = quizSubmissionData.filter(q => q.isCorrect); 
    let addAns = quizSubmissionData.length; 
    let addCorr = rightQs.length; 
    let addXP = 0;

    if (!isReviewMode) {
        rightQs.forEach(q => { 
            let baseXP = parseInt(q.level) || 1; 
            let bonus = q.qType === 'listen' ? 2 : (q.qType === 'spell' ? 5 : 0); 
            addXP += (baseXP + bonus); 
        });
        if (rightQs.length === quizSubmissionData.length && quizSubmissionData.length >= 10) { addXP += 20; }
    }

    const summarySheet = ss.getSheetByName(USER_SUMMARY_SHEET_NAME); 
    const lock = LockService.getScriptLock(); 
    let row = findUserRow(USER_SUMMARY_SHEET_NAME, username);
    let streakRewardFlag = 0;
    let isTeamBuffActive = false;
    
    try { 
        lock.waitLock(5000); 
        if (row === -1) {
            summarySheet.appendRow([username, 0, 0, new Date(0), '👤', 0, false, '', 0, 0, new Date(), 0, getCurrentSeason(), '', '', '{}', '', '[]']);
            row = summarySheet.getLastRow();
            const cache = CacheService.getScriptCache();
            cache.put(`row_${USER_SUMMARY_SHEET_NAME}_${username}`, row.toString(), 21600);
        }
        
        let allData = summarySheet.getDataRange().getValues();
        let oldData = allData[row - 1]; 
        let [totalAns, totalCorr, lastQuizDate, avatar, obsoleteStreak, obsoleteMedal, , , , , currentXP, , , , activityLogStr, teamNameStr] = oldData.slice(1);
        let teamName = teamNameStr ? teamNameStr.toString().trim() : '';

        // --- 戰隊連擊 Buff 1.3x ---
        if (!isReviewMode && teamName) {
            let teamStreakCount = 0;
            for (let i = 1; i < allData.length; i++) {
                if (allData[i][16] === teamName) {
                    let actLog = {};
                    try { actLog = JSON.parse(allData[i][15] || '{}'); } catch(e) {}
                    if (getStreak(actLog) >= 7) teamStreakCount++;
                }
            }
            if (teamStreakCount >= 3) {
                isTeamBuffActive = true;
                addXP = Math.floor(addXP * 1.3);
            }
        }

        let activityLog = {}; 
        try { activityLog = JSON.parse(activityLogStr || '{}'); } catch(e) {}
        let todayStr = getTaipeiDateString(); 
        let wasCompletedToday = isStreakDayCompleted(activityLog, todayStr);
        let todayQKey = '_q_' + todayStr;

        if (addXP > 0) { activityLog[todayStr] = (activityLog[todayStr] || 0) + addXP; }
        if (addAns > 0) {
            activityLog[todayQKey] = (parseInt(activityLog[todayQKey], 10) || 0) + addAns;
        }

        // 記錄真實各題型作答數與答對數
        if (!activityLog._modeStats || typeof activityLog._modeStats !== 'object') {
            activityLog._modeStats = {};
        }
        const trackedModes = ['en2ch', 'ch2en', 'listen', 'spell'];
        quizSubmissionData.forEach(q => {
            const qt = q && q.qType ? String(q.qType) : '';
            if (trackedModes.indexOf(qt) !== -1) {
                if (!activityLog._modeStats[qt]) activityLog._modeStats[qt] = { a: 0, c: 0 };
                activityLog._modeStats[qt].a = (parseInt(activityLog._modeStats[qt].a, 10) || 0) + 1;
                if (q.isCorrect) {
                    activityLog._modeStats[qt].c = (parseInt(activityLog._modeStats[qt].c, 10) || 0) + 1;
                }
            }
        });

        let newAns = (parseInt(totalAns) || 0) + addAns; 
        let newCorr = (parseInt(totalCorr) || 0) + addCorr; 
        let newXP = (parseInt(currentXP) || 0) + addXP;

        // --- 連續打卡方案獎勵（當日首次達 10 題門檻觸發；若已是 Ultra 方案則保留原方案並僅展延到期日） ---
        if (!wasCompletedToday && isStreakDayCompleted(activityLog, todayStr)) {
            let currentStreak = getStreak(activityLog); 
            if (currentStreak === 7 || currentStreak % 25 === 0) {
                 let nowDate = new Date();
                 let currentPlan = allData[row - 1][18] || 'Basic'; 
                 let currentCycle = allData[row - 1][19] || '';
                 let currentExpiry = allData[row - 1][20]; 
                 let newExpiry = new Date(nowDate.getTime());

                 if (currentPlan !== 'Basic' && currentExpiry) {
                     let parsedExpiry = new Date(currentExpiry);
                     if (!isNaN(parsedExpiry.getTime()) && parsedExpiry > nowDate) {
                         newExpiry = parsedExpiry;
                     }
                 }
                 
                 if (currentStreak === 7) {
                     streakRewardFlag = 7;
                     newExpiry.setDate(newExpiry.getDate() + 1); // 延長 24 小時
                 } else if (currentStreak % 25 === 0) {
                     streakRewardFlag = 25;
                     newExpiry.setDate(newExpiry.getDate() + 30); // 延長 30 天
                 }

                 let isUltra = (currentPlan === 'Ultra' || currentPlan === '旗艦版');
                 let nextPlan = isUltra ? currentPlan : 'Pro';
                 let nextCycle = isUltra ? (currentCycle || 'streak_reward') : 'streak_reward';
                 summarySheet.getRange(row, 19, 1, 3).setValues([[nextPlan, nextCycle, newExpiry]]);
            }
        }

        summarySheet.getRange(row, 2, 1, 6).setValues([[newAns, newCorr, new Date(), avatar, obsoleteStreak, obsoleteMedal]]); 
        summarySheet.getRange(row, 12).setValue(newXP); 
        summarySheet.getRange(row, 16).setValue(JSON.stringify(activityLog)); 
    } catch (e) { 
        return { success: false, message: e.message }; 
    } finally { lock.releaseLock(); } 

    manageIncorrectQuestionsSM2(username, quizSubmissionData, isReviewMode); 
    return { success: true, streakReward: streakRewardFlag, teamBuff: isTeamBuffActive }; 
}

function manageIncorrectQuestionsSM2(username, submissionData, isReviewMode) { 
    if (!submissionData || submissionData.length === 0) return; 
    const lock = LockService.getScriptLock();
    try {
        lock.waitLock(10000);
        migrateLegacyIncorrectSheet(username, true);
        const sheet = getOrCreateIncorrectWordsSheet();
        const data = sheet.getDataRange().getValues();
        const qMap = {};
        for (let i = 1; i < data.length; i++) {
            if (String(data[i][0]) !== String(username)) continue;
            if (data[i][1] && data[i][1] !== 'DELETE_ME') qMap[getPureWordBackend(data[i][1])] = i;
            if (data[i][3]) qMap[data[i][3]] = i;
        }

        const now = getTaipeiNow();
        const modifiedRowIndices = new Set();
        const newRows = [];
        const newRowMap = {};

        submissionData.forEach(q => {
            if (!q.correctWord) return;
            const pureWord = getPureWordBackend(q.correctWord);
            let rowIdx = qMap[pureWord];
            if (rowIdx === undefined) rowIdx = qMap[q.correctMeaning];

            let quality = q.isCorrect ? 4 : 0;
            if (rowIdx !== undefined) {
                let reps = parseInt(data[rowIdx][6]) || 0;
                let ef = parseFloat(data[rowIdx][7]) || 2.5;
                let interval = parseInt(data[rowIdx][8]) || 0;
                if (quality >= 3) {
                    if (reps === 0) interval = 1; else if (reps === 1) interval = 6; else interval = Math.round(interval * ef);
                    reps++;
                } else { reps = 0; interval = 1; }
                ef = ef + (0.1 - (5 - quality) * (0.08 + (5 - quality) * 0.02));
                if (ef < 1.3) ef = 1.3;
                let nextDate = new Date(now);
                nextDate.setDate(nextDate.getDate() + interval);
                nextDate.setHours(0, 0, 0, 0);

                data[rowIdx][2] = q.userAnswer || '未作答';
                data[rowIdx][5] = nextDate;
                data[rowIdx][6] = reps;
                data[rowIdx][7] = ef;
                data[rowIdx][8] = interval;
                modifiedRowIndices.add(rowIdx);
            } else if (!q.isCorrect && !isReviewMode) {
                if (newRowMap[pureWord]) return;
                newRowMap[pureWord] = true;
                let nextDate = new Date(now);
                nextDate.setDate(nextDate.getDate() + 1);
                nextDate.setHours(0, 0, 0, 0);
                newRows.push([username, q.correctWord, q.userAnswer || '未作答', q.correctMeaning, now, nextDate, 0, 2.5, 1]);
            }
        });

        modifiedRowIndices.forEach(idx => {
            sheet.getRange(idx + 1, 1, 1, INCORRECT_WORDS_HEADERS.length).setValues([data[idx].slice(0, INCORRECT_WORDS_HEADERS.length)]);
        });

        if (newRows.length > 0) {
            sheet.getRange(sheet.getLastRow() + 1, 1, newRows.length, INCORRECT_WORDS_HEADERS.length).setValues(newRows);
        }
    } catch (e) {
        console.error('manageIncorrectQuestionsSM2 error:', e);
    } finally {
        lock.releaseLock();
    }
}

function getIncorrectQuestions(username) { 
    migrateLegacyIncorrectSheet(username);
    const sheet = getOrCreateIncorrectWordsSheet(); 
    if (!sheet || sheet.getLastRow() < 2) return { success: true, questions: [] }; 
    const data = sheet.getDataRange().getValues(); 
    const validData = data.slice(1).filter(row => String(row[0]) === String(username) && row[1] && row[1].toString().trim() !== '' && row[1] !== 'DELETE_ME'); 
    const now = getTaipeiNow(); 
    const questions = validData.map(row => { 
        let nextDate = new Date(row[5]); 
        if (isNaN(nextDate.getTime())) nextDate = now; 
        return { question: row[1], correctAnswer: row[3], stage: parseInt(row[6]) || 0, nextReview: nextDate, isDue: nextDate <= now }; 
    }); 
    return { success: true, questions: questions.reverse() }; 
}

function removeIncorrectQuestion(username, questionText) {
    const cleanTarget = String(questionText || '').trim();
    if (!username || !cleanTarget) return { success: false, message: '缺少必要參數' };
    const targetPureLower = getPureWordBackend(cleanTarget).toLowerCase();
    const lock = LockService.getScriptLock();
    try {
        lock.waitLock(10000);
        migrateLegacyIncorrectSheet(username, true);
        const sheet = getOrCreateIncorrectWordsSheet();
        if (!sheet || sheet.getLastRow() < 2) return { success: true };
        const data = sheet.getDataRange().getValues();
        for (let i = data.length - 1; i >= 1; i--) {
            if (String(data[i][0]) !== String(username)) continue;
            const rowQ = String(data[i][1] || '').trim();
            const rowPureLower = getPureWordBackend(rowQ).toLowerCase();
            if (rowQ === cleanTarget || (targetPureLower && rowPureLower === targetPureLower)) {
                sheet.deleteRow(i + 1);
            }
        }
        return { success: true };
    } catch (e) {
        return { success: false, message: e.toString() };
    } finally {
        lock.releaseLock();
    }
}

function getLeaderboardData() { 
    const cache = CacheService.getScriptCache();
    const cachedLb = cache.get('leaderboard_cache_v1');
    if (cachedLb) {
        try { return JSON.parse(cachedLb); } catch (e) {}
    }

    const summarySheet = ss.getSheetByName(USER_SUMMARY_SHEET_NAME); 
    const teamsSheet = ss.getSheetByName('Teams');
    if (!summarySheet || summarySheet.getLastRow() < 2) return { success: true, data: [], teamData: [] }; 
    const data = summarySheet.getRange(2, 1, summarySheet.getLastRow() - 1, 21).getValues(); 
    
    // Load Teams metadata
    let teamMetaMap = {};
    if (teamsSheet && teamsSheet.getLastRow() >= 1) {
        const tData = teamsSheet.getDataRange().getValues();
        for (let i = 1; i < tData.length; i++) {
            let tName = tData[i][1];
            let admin1 = tData[i][2] || '';
            let admin2 = tData[i][4] || ''; // Col 5 is Admin2
            let kickReqRaw = tData[i][5]; // Col 6 is KickRequests JSON
            let kickReq = {};
            if (kickReqRaw) {
                try { kickReq = JSON.parse(kickReqRaw); } catch(e) {}
            }
            teamMetaMap[tName] = { admin1: admin1, admin2: admin2, kickRequests: kickReq };
        }
    }

    let now = getTaipeiNow(); 
    let currentSeason = getCurrentSeason(); 
    let allPlayers = []; 
    let teamMap = {};

    data.forEach(r => {
        let username = r[0]; 
        if (!username || username === '訪客') return;
        let targetYear = parseInt(r[12]) || currentSeason; 
        let lastActive = new Date(r[10] || r[3]); 
        if (isNaN(lastActive.getTime())) lastActive = now;
        if (targetYear < currentSeason && (now - lastActive) / (1000 * 60 * 60 * 24) > 180) return; 

        let av = r[4] || '🎓'; 
        if (av.startsWith('data:image') || av.startsWith('http')) { av = `<img src="${av}" style="width:25px;height:25px;border-radius:50%;object-fit:cover;vertical-align:middle;">`; }
        let xp = parseInt(r[11]) || 0; 
        let lvl = Math.floor(Math.sqrt(xp / 10)) + 1;
        let team = r[16] ? r[16].toString().trim() : '';
        let plan = r[18] || 'Basic';

        let actLog = {}; try { actLog = JSON.parse(r[15] || '{}'); } catch(e) {}
        let strk = getStreak(actLog);
        allPlayers.push({ username: username, avatar: av, totalXP: xp, level: lvl, badges: r[13] || '', targetYear: targetYear, teamName: team, streak: strk, plan: plan });

        if (team) {
            if (!teamMap[team]) teamMap[team] = { xp: 0, members: 0 };
            teamMap[team].xp += xp; teamMap[team].members += 1;
        }
    });

    allPlayers.sort((a, b) => b.totalXP - a.totalXP);
    let teamLeaderboard = Object.keys(teamMap).map(k => {
        let meta = teamMetaMap[k] || { admin1: '', admin2: '', kickRequests: {} };
        return { 
            teamName: k, 
            totalXP: teamMap[k].xp, 
            members: teamMap[k].members,
            admin1: meta.admin1,
            admin2: meta.admin2,
            kickRequests: meta.kickRequests
        };
    }).sort((a, b) => b.totalXP - a.totalXP);
    
    const resultObj = { success: true, data: allPlayers.slice(0, 50), teamData: teamLeaderboard.slice(0, 20) };
    try { cache.put('leaderboard_cache_v1', JSON.stringify(resultObj), 180); } catch (e) {}
    return resultObj;
}

function updateUserPlanBackend(username, plan, cycle) {
    const lock = LockService.getScriptLock();
    try {
        lock.waitLock(15000);
        const summarySheet = ss.getSheetByName(USER_SUMMARY_SHEET_NAME);
        const row = findUserRow(USER_SUMMARY_SHEET_NAME, username);
        if (row !== -1) {
            let expiryDate = new Date();
            const currentPlan = summarySheet.getRange(row, 19).getValue();
            const currentExpiry = summarySheet.getRange(row, 21).getValue();
            
            // 如果原本就是付費會員且還沒到期，就從原本到期日往後展延
            if (currentPlan === plan && currentExpiry && currentExpiry instanceof Date && currentExpiry > expiryDate) {
                expiryDate = currentExpiry;
            }

            if (cycle === 'monthly') {
                expiryDate.setMonth(expiryDate.getMonth() + 1);
            } else if (cycle === 'year' || cycle === 'yearly') {
                expiryDate.setFullYear(expiryDate.getFullYear() + 1);
            } else if (cycle === 'gsat') {
                let year = expiryDate.getFullYear();
                // 假設學測日期在每年 1/20。如果當前已經過了 1 月，學測就是明年的
                if (expiryDate.getMonth() > 0 || (expiryDate.getMonth() === 0 && expiryDate.getDate() > 25)) {
                    year += 1;
                }
                expiryDate = new Date(year, 0, 25); // 設定至目標年的 1/25
            }

            // 第 19 欄 (S) 存 Plan，第 20 欄 (T) 存 Cycle，第 21 欄 (U) 存到期日
            summarySheet.getRange(row, 19).setValue(plan);
            summarySheet.getRange(row, 20).setValue(cycle);
            summarySheet.getRange(row, 21).setValue(expiryDate);
        }
        return { success: true };
    } catch (e) {
        return { success: false, message: e.toString() };
    } finally {
        lock.releaseLock();
    }
}

function bindLine(username, lineUid) {
    const lock = LockService.getScriptLock();
    try {
        lock.waitLock(15000);
        const usersSheet = ss.getSheetByName(USERS_SHEET_NAME);
        
        // 檢查這個 LINE UID 是否已經綁定過別人
        const data = usersSheet.getRange('H:H').getValues();
        for (let i = 1; i < data.length; i++) {
            if (String(data[i][0]) === String(lineUid)) {
                const existingUser = usersSheet.getRange(i + 1, 1).getValue();
                if (String(existingUser).trim() === String(username).trim()) {
                    return { success: true, message: '成功綁定 LINE 帳號！' };
                }
                return { success: false, message: '此 LINE 帳號已綁定過其他 Vocab Nexus 帳號！' };
            }
        }
        
        const row = findUserRow(USERS_SHEET_NAME, username);
        if (row === -1) return { success: false, message: '找不到帳號。' };
        
        usersSheet.getRange(row, 8).setValue(lineUid);
        return { success: true, message: '成功綁定 LINE 帳號！' };
    } catch (e) { return { success: false, message: e.toString() }; } finally { lock.releaseLock(); }
}

function unbindLine(username) {
    const lock = LockService.getScriptLock();
    try {
        lock.waitLock(15000);
        const usersSheet = ss.getSheetByName(USERS_SHEET_NAME);
        const row = findUserRow(USERS_SHEET_NAME, username);
        if (row === -1) return { success: false, message: '找不到帳號。' };
        
        usersSheet.getRange(row, 8).setValue('');
        return { success: true, message: '已解除 LINE 綁定。' };
    } catch (e) { return { success: false, message: e.toString() }; } finally { lock.releaseLock(); }
}

function updateUserCredentials(oldUsername, newUsername, newPassword, newTargetYear) { 
    const lock = LockService.getScriptLock(); 
    try { 
        lock.waitLock(15000); 
        const usersSheet = ss.getSheetByName(USERS_SHEET_NAME); 
        const summarySheet = ss.getSheetByName(USER_SUMMARY_SHEET_NAME); 
        const favSheet = ss.getSheetByName(FAVORITES_SHEET_NAME); 
        const row = findUserRow(USERS_SHEET_NAME, oldUsername); 
        if (row === -1) return { success: false, message: '找不到原帳號' }; 
        
        if (newUsername && newUsername !== oldUsername) { 
            if (findUserRow(USERS_SHEET_NAME, newUsername) !== -1) return { success: false, message: '此帳號名稱已被使用' }; 

            // 先遷移舊的個人錯題表，再統一更新 IncorrectWords
            migrateLegacyIncorrectSheet(oldUsername, true);

            usersSheet.getRange(row, 1).setValue(newUsername); 
            const sRow = findUserRow(USER_SUMMARY_SHEET_NAME, oldUsername); 
            if (sRow !== -1) summarySheet.getRange(sRow, 1).setValue(newUsername); 

            if (favSheet && favSheet.getLastRow() >= 2) {
                const favData = favSheet.getDataRange().getValues(); 
                for (let i = 1; i < favData.length; i++) {
                    if (favData[i][0] === oldUsername) favSheet.getRange(i + 1, 1).setValue(newUsername);
                }
            }

            // 同步更新 IncorrectWords 第 1 欄
            const incSheet = ss.getSheetByName(INCORRECT_WORDS_SHEET_NAME);
            if (incSheet && incSheet.getLastRow() >= 2) {
                const incData = incSheet.getDataRange().getValues();
                for (let i = 1; i < incData.length; i++) {
                    if (incData[i][0] === oldUsername) incSheet.getRange(i + 1, 1).setValue(newUsername);
                }
            }

            // 同步更新 Teams 的 Creator (col 3)、Admin2 (col 5) 與 KickRequests (col 6)
            const teamsSheet = ss.getSheetByName('Teams');
            if (teamsSheet && teamsSheet.getLastRow() >= 2) {
                const tData = teamsSheet.getDataRange().getValues();
                for (let i = 1; i < tData.length; i++) {
                    if (tData[i][2] === oldUsername) teamsSheet.getRange(i + 1, 3).setValue(newUsername);
                    if (tData[i][4] === oldUsername) teamsSheet.getRange(i + 1, 5).setValue(newUsername);
                    if (tData[i][5]) {
                        try {
                            const kr = JSON.parse(tData[i][5]);
                            let krChanged = false;
                            if (kr && typeof kr === 'object') {
                                if (kr[oldUsername]) {
                                    kr[newUsername] = kr[oldUsername];
                                    delete kr[oldUsername];
                                    krChanged = true;
                                }
                                Object.keys(kr).forEach(k => {
                                    if (Array.isArray(kr[k])) {
                                        const idx = kr[k].indexOf(oldUsername);
                                        if (idx !== -1) { kr[k][idx] = newUsername; krChanged = true; }
                                    }
                                });
                                if (krChanged) teamsSheet.getRange(i + 1, 6).setValue(JSON.stringify(kr));
                            }
                        } catch (e) {}
                    }
                }
            }

            // 同步更新 Posts 的 Author (col 2)
            const postsSheet = ss.getSheetByName('Posts');
            if (postsSheet && postsSheet.getLastRow() >= 2) {
                const pData = postsSheet.getDataRange().getValues();
                for (let i = 1; i < pData.length; i++) {
                    if (pData[i][1] === oldUsername) postsSheet.getRange(i + 1, 2).setValue(newUsername);
                }
            }

            // 同步更新 DMs 的 Sender (col 2) 與 Receiver (col 3)
            const dmsSheet = ss.getSheetByName('DMs');
            if (dmsSheet && dmsSheet.getLastRow() >= 2) {
                const dData = dmsSheet.getDataRange().getValues();
                for (let i = 1; i < dData.length; i++) {
                    if (dData[i][1] === oldUsername) dmsSheet.getRange(i + 1, 2).setValue(newUsername);
                    if (dData[i][2] === oldUsername) dmsSheet.getRange(i + 1, 3).setValue(newUsername);
                }
            }

            // 清除舊帳號的 CacheService 行號快取與排行榜快取
            try {
                const cache = CacheService.getScriptCache();
                cache.remove(`row_${USERS_SHEET_NAME}_${oldUsername}`);
                cache.remove(`row_${USER_SUMMARY_SHEET_NAME}_${oldUsername}`);
            } catch (e) {}
            clearLeaderboardCache();
        } 
        if (newPassword) { usersSheet.getRange(row, 2).setValue(hashPassword(newUsername || oldUsername, newPassword)); } 
        if (newTargetYear) { 
            const sRow = findUserRow(USER_SUMMARY_SHEET_NAME, newUsername || oldUsername); 
            if (sRow !== -1) summarySheet.getRange(sRow, 13).setValue(parseInt(newTargetYear)); 
            clearLeaderboardCache();
        } 
        return { success: true, newUsername: newUsername || oldUsername }; 
    } catch(e) { return { success: false, message: e.message }; } finally { lock.releaseLock(); } 
}

// 🔧 修復：同步支援 Pro 與 Ultra 會員的 AI 配額判斷
function checkAndConsumeQuota(username, actionType) {
    if (!username || username === '訪客') return { allowed: false, message: "請註冊登入後使用 AI 功能！" };
    const summarySheet = ss.getSheetByName(USER_SUMMARY_SHEET_NAME); 
    const row = findUserRow(USER_SUMMARY_SHEET_NAME, username);
    if (row === -1) return { allowed: false, message: "找不到使用者資料" };
    
    const data = summarySheet.getRange(row, 1, 1, 21).getValues()[0];
    const customKey = data[7] ? data[7].toString().trim() : '';
    let tutorCnt = parseInt(data[8]) || 0; 
    let essayCnt = parseInt(data[9]) || 0;
    const parsedApiDate = data[10] ? new Date(data[10]) : null;
    const lastDateStr = (parsedApiDate && !isNaN(parsedApiDate.getTime())) ? Utilities.formatDate(parsedApiDate, "Asia/Taipei", "yyyy-MM-dd") : '';
    const todayStr = getTaipeiDateString();

    if (customKey && customKey.startsWith('AIza')) return { allowed: true, apiKey: customKey };

    let plan = data[18] || 'Basic';
    const expiryDate = data[20];
    if (plan !== 'Basic' && expiryDate) {
        let toleranceDate = new Date(expiryDate);
        toleranceDate.setDate(toleranceDate.getDate() + 1);
        if (new Date() > toleranceDate) {
            plan = 'Basic';
        }
    }

    if (plan === 'Ultra' || plan === '旗艦版') {
        return { allowed: true, apiKey: SYSTEM_GEMINI_KEY };
    }

    const isPro = (plan === 'Pro' || plan === '專業版');
    const maxTutor = isPro ? 50 : 2;
    const maxEssay = isPro ? 5 : 1;

    if (lastDateStr !== todayStr) { tutorCnt = 0; essayCnt = 0; }
    if (actionType === 'tutor') { 
        if (tutorCnt >= maxTutor) return { allowed: false, message: "今日 AI 解題額度已達上限！升級方案即可解鎖更多次數。" }; 
        tutorCnt++; 
    } else if (actionType === 'essay') { 
        if (essayCnt >= maxEssay) return { allowed: false, message: "今日 AI 作文批改額度已達上限！升級方案即可解鎖更多次數。" }; 
        essayCnt++; 
    }
    summarySheet.getRange(row, 9, 1, 3).setValues([[tutorCnt, essayCnt, new Date()]]);
    return { allowed: true, apiKey: SYSTEM_GEMINI_KEY };
}

function refundQuota(username, actionType) {
    if (!username || username === '訪客') return;
    const summarySheet = ss.getSheetByName(USER_SUMMARY_SHEET_NAME); const row = findUserRow(USER_SUMMARY_SHEET_NAME, username); if (row === -1) return;
    if (actionType === 'tutor') { let cnt = parseInt(summarySheet.getRange(row, 9).getValue()) || 0; if (cnt > 0) summarySheet.getRange(row, 9).setValue(cnt - 1); } 
    else if (actionType === 'essay') { let cnt = parseInt(summarySheet.getRange(row, 10).getValue()) || 0; if (cnt > 0) summarySheet.getRange(row, 10).setValue(cnt - 1); }
}

function callGeminiAPI(prompt, apiKey, isJsonMode = false) {
    if (!apiKey) {
        console.error('callGeminiAPI 失敗：未設定 GEMINI_KEY');
        throw new Error('AI 服務尚未完成設定，請聯絡系統管理員。');
    }
    const url = `https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key=${apiKey}`;
    const payload = { contents: [{ parts: [{ text: prompt }] }] };
    if (isJsonMode) payload.generationConfig = { responseMimeType: "application/json" };
    const options = { method: "post", contentType: "application/json", payload: JSON.stringify(payload), muteHttpExceptions: true };
    for (let retry = 0; retry < 3; retry++) {
        const response = UrlFetchApp.fetch(url, options); const json = JSON.parse(response.getContentText());
        if (json.error) { if (json.error.code === 429 || json.error.code === 503) { Utilities.sleep(3000 * (retry + 1)); continue; } throw new Error(json.error.message); }
        if (!json.candidates || json.candidates.length === 0 || !json.candidates[0].content) throw new Error("AI 無法產生回應，請稍後再試。");
        let text = json.candidates[0].content.parts[0].text;
        if (isJsonMode) { try { return JSON.parse(text); } catch(e) { throw new Error("JSON 格式解析失敗：" + e.message); } }
        return text;
    } throw new Error("AI 請求過於頻繁，請稍後再試。");
}

function aiDictionary(username, word) { 
    const lock = LockService.getScriptLock();
    try { 
        const pureWord = getPureWordBackend(word).toLowerCase(); let cacheSheet = ss.getSheetByName(AI_CACHE_SHEET_NAME); const cacheData = cacheSheet.getDataRange().getValues(); 
        for (let i = 1; i < cacheData.length; i++) { if (cacheData[i][0].toString().toLowerCase() === pureWord) { return { success: true, cached: true, data: { word: cacheData[i][0], primary: cacheData[i][1], derived: cacheData[i][2], example: cacheData[i][3], confused: cacheData[i][4] } }; } } 
        const quotaCheck = checkAndConsumeQuota(username, 'dict'); if(!quotaCheck.allowed && quotaCheck.message.includes("訪客")) return {success:false, message: quotaCheck.message}; 
        const apiKeyToUse = quotaCheck.apiKey || SYSTEM_GEMINI_KEY; 
        const prompt = `你是學測專業英文辭典。查詢字彙： "${pureWord}"。
⚠️ 防護：若不是合理的單字，在 primary 回傳：「這不是有效的英文單字！」，其餘填「無」。
⚠️ 回傳 JSON 格式：
{"word": "單字", 
 "primary": "中文與詞性(15字)", 
 "derived": "衍生意(限20字)", 
 "example": "短例句與翻譯", 
 "confused": "形近易混字及中文(限30字)"}`; 
        const aiResult = callGeminiAPI(prompt, apiKeyToUse, true); 
        lock.waitLock(5000);
        if (aiResult.primary !== "這不是有效的英文單字！") cacheSheet.appendRow([pureWord, aiResult.primary, aiResult.derived, aiResult.example, aiResult.confused]); 
        return { success: true, cached: false, data: aiResult }; 
    } catch (e) { return { success: false, message: e.message }; } finally { lock.releaseLock(); }
}

function aiEssayGrading(username, topic, essayText) { 
    try { 
        const quotaCheck = checkAndConsumeQuota(username, 'essay'); if (!quotaCheck.allowed) return { success: false, message: quotaCheck.message }; 
        const prompt = `你是台灣大考中心超嚴格的英文作文閱卷老師。批改此高中英文作文，滿分 20 分。
【題目】：${topic || '未提供'}
【內容】：
${essayText}
⚠️ 必須嚴格回傳以下 JSON 格式：
{
"scores": {
"total": 數字,
"content": {"score": 數字, "analysis": "內容分析"},
"organization": {"score": 數字, "analysis": "組織分析"},
"language": {"score": 數字, "analysis": "語言分析"},
"grammar": {"score": 數字, "analysis": "文法分析"},
"spelling": {"score": 數字, "analysis": "拼字分析"}
},
"level": "優/可/差",
"overallComment": "整體評語",
"suggestions": "修改建議",
"keyImprovements": "改寫重點(條列式)"
}`; 
        return { success: true, data: callGeminiAPI(prompt, quotaCheck.apiKey, true) }; 
    } catch (e) { refundQuota(username, 'essay'); return { success: false, message: "AI 錯誤：" + e.message }; } 
}

function aiTutor(username, question, doubt) { 
    try { 
        const quotaCheck = checkAndConsumeQuota(username, 'tutor'); if (!quotaCheck.allowed) return { success: false, message: quotaCheck.message }; 
        const prompt = `你是高中英文補教名師。用繁體中文100字內精準解答。
題目：
"${question}"
學生盲點：
"${doubt}"`; 
        return { success: true, data: callGeminiAPI(prompt, quotaCheck.apiKey, false) }; 
    } catch (e) { refundQuota(username, 'tutor'); return { success: false, message: "AI 錯誤：" + e.message }; } 
}

function uploadAvatarToDrive(username, base64Data) { 
    const lock = LockService.getScriptLock(); 
    try { 
        lock.waitLock(15000); 
        const folderName = "VocabMaster_Avatars"; 
        let folders = DriveApp.getFoldersByName(folderName); 
        let folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName); 
        folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); 
        
        const splitBase = base64Data.split(','); 
        const type = splitBase[0].split(';')[0].replace('data:', ''); 
        const byteCharacters = Utilities.base64Decode(splitBase[1]); 
        const blob = Utilities.newBlob(byteCharacters, type, username + "_avatar.jpg"); 
        const file = folder.createFile(blob); 
        
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); 
        const directUrl = `https://lh3.googleusercontent.com/d/${file.getId()}`; 
        
        const summarySheet = ss.getSheetByName(USER_SUMMARY_SHEET_NAME); 
        const row = findUserRow(USER_SUMMARY_SHEET_NAME, username); 
        if (row !== -1) { summarySheet.getRange(row, 5).setValue(directUrl); } 
        return { success: true, url: directUrl, message: "大頭貼已上傳並轉換為 URL！" }; 
    } catch(e) { 
        return { success: false, message: "上傳失敗：" + e.message }; 
    } finally { 
        lock.releaseLock(); 
    } 
}

function getVocabByLevel(level) { 
    const allWordsData = getCleanWordsData(); 
    const targetLvl = String(level).replace(/\D/g, '');
    const filtered = allWordsData.filter(row => String(row[2]).replace(/\D/g, '') === targetLvl).map(row => { const pure = getPureWordBackend(row[0]); return { word: row[0], pureWord: pure, meaning: row[1], firstLetter: pure.charAt(0).toUpperCase() }; }); 
    return { success: true, words: filtered }; 
}

function isPlaceholderMeaningBackend(meaning) {
    const m = String(meaning || '').trim();
    return !m || m === '點擊展開 AI 解析' || m === '自訂單字';
}

function lookupRealMeaningBackend(word, lookupMaps) {
    const pureLower = getPureWordBackend(word).toLowerCase();
    if (!pureLower) return '';
    const maps = lookupMaps || {};

    if (!maps.wordsMap) {
        maps.wordsMap = {};
        try {
            const allWords = getCleanWordsData();
            for (let i = 0; i < allWords.length; i++) {
                const k = getPureWordBackend(allWords[i][0]).toLowerCase();
                const m = String(allWords[i][1] || '').trim();
                if (k && m && !maps.wordsMap[k]) maps.wordsMap[k] = m;
            }
        } catch (e) {}
    }
    if (maps.wordsMap[pureLower]) return maps.wordsMap[pureLower];

    if (!maps.aiMap) {
        maps.aiMap = {};
        try {
            const cacheSheet = ss.getSheetByName(AI_CACHE_SHEET_NAME);
            if (cacheSheet && cacheSheet.getLastRow() >= 2) {
                const cData = cacheSheet.getRange(2, 1, cacheSheet.getLastRow() - 1, 2).getValues();
                for (let i = 0; i < cData.length; i++) {
                    const k = getPureWordBackend(cData[i][0]).toLowerCase();
                    const m = String(cData[i][1] || '').trim();
                    if (k && m && m !== '這不是有效的英文單字！' && !maps.aiMap[k]) {
                        maps.aiMap[k] = m;
                    }
                }
            }
        } catch (e) {}
    }
    return maps.aiMap[pureLower] || '';
}

function getFavorites(username) { 
    const favSheet = ss.getSheetByName(FAVORITES_SHEET_NAME); const lastRow = favSheet.getLastRow(); 
    if (lastRow < 2) return { success: true, words: [] }; 
    const data = favSheet.getRange(2, 1, lastRow - 1, 3).getValues(); 
    const lookupMaps = {};
    const userFavs = [];
    for (let i = 0; i < data.length; i++) {
        const row = data[i];
        if (row[0] !== username) continue;
        const wordVal = row[1];
        const pure = getPureWordBackend(wordVal);
        let meaningVal = String(row[2] || '').trim();
        if (!meaningVal || meaningVal === '點擊展開 AI 解析') {
            const repaired = lookupRealMeaningBackend(wordVal, lookupMaps);
            if (repaired) {
                meaningVal = repaired;
                try { favSheet.getRange(i + 2, 3).setValue(repaired); } catch (e) {}
            } else if (meaningVal === '點擊展開 AI 解析') {
                meaningVal = '';
            }
        }
        userFavs.push({ word: wordVal, pureWord: pure, meaning: meaningVal, firstLetter: pure.charAt(0).toUpperCase() });
    }
    const uniqueFavs = []; const map = new Set(); 
    for (const item of userFavs) { if (!map.has(item.word)) { map.add(item.word); uniqueFavs.push(item); } } 
    return { success: true, words: uniqueFavs.reverse() }; 
}

function toggleFavorite(username, word, meaning, isAdding) { 
    const lock = LockService.getScriptLock(); 
    try { 
        lock.waitLock(10000);
        const favSheet = ss.getSheetByName(FAVORITES_SHEET_NAME);
        const data = favSheet.getDataRange().getValues();
        let rowIndex = -1;
        for (let i = 1; i < data.length; i++) {
            if (data[i][0] === username && data[i][1] === word) { rowIndex = i + 1; break; }
        }

        const rawIncoming = String(meaning || '').trim();
        const sanitizedIncoming = (rawIncoming === '點擊展開 AI 解析') ? '' : rawIncoming;

        if (isAdding && rowIndex === -1) {
            let finalMeaning = sanitizedIncoming;
            if (isPlaceholderMeaningBackend(finalMeaning)) {
                const lookedUp = lookupRealMeaningBackend(word, {});
                finalMeaning = lookedUp || '自訂單字';
            }
            favSheet.appendRow([username, word, finalMeaning]);
        } else if (isAdding && rowIndex !== -1) {
            const existingMeaning = String(data[rowIndex - 1][2] || '').trim();
            if (isPlaceholderMeaningBackend(existingMeaning)) {
                let updatedMeaning = !isPlaceholderMeaningBackend(sanitizedIncoming) ? sanitizedIncoming : lookupRealMeaningBackend(word, {});
                if (updatedMeaning && !isPlaceholderMeaningBackend(updatedMeaning)) {
                    favSheet.getRange(rowIndex, 3).setValue(updatedMeaning);
                }
            }
        } else if (!isAdding && rowIndex !== -1) {
            favSheet.deleteRow(rowIndex);
        }
        return { success: true }; 
    } catch (e) { return { success: false, message: e.toString() }; } finally { lock.releaseLock(); } 
}

// 🚀 更新：加入動態計算打卡天數與防呆機制
function getProfileData(username) { 
    const summarySheet = ss.getSheetByName(USER_SUMMARY_SHEET_NAME); 
    let row = findUserRow(USER_SUMMARY_SHEET_NAME, username);
    
    // 💡 防呆：如果找不到這名使用者的資料行 (可能是不小心被刪除了，或是舊帳號未同步)，自動幫他補建一行
    if (row === -1) {
        summarySheet.appendRow([username, 0, 0, new Date(0), '👤', 0, false, '', 0, 0, new Date(), 0, getCurrentSeason(), '', '', '{}', '', '[]']);
        row = summarySheet.getLastRow();
        const cache = CacheService.getScriptCache();
        cache.put(`row_${USER_SUMMARY_SHEET_NAME}_${username}`, row.toString(), 21600);
    }
    
    // 擴充抓取到第 21 欄
    const data = summarySheet.getRange(row, 1, 1, 21).getValues()[0]; 
    let isMissingYear = (data[12] === '' || data[12] === undefined);
    
    // 檢查 LINE 是否已綁定 (從 Users 表抓取)
    let isLineBound = false;
    let pushPref = true;
    const usersSheet = ss.getSheetByName(USERS_SHEET_NAME);
    const uRow = findUserRow(USERS_SHEET_NAME, username);
    if (uRow !== -1) {
        const uRangeVals = usersSheet.getRange(uRow, 8, 1, 2).getValues()[0];
        const lineUid = uRangeVals[0];
        const prefVal = uRangeVals[1];
        if (lineUid) isLineBound = true;
        if (prefVal === false || prefVal === 'false' || prefVal === 0) pushPref = false;
    }
    
    let teamName = data[16] ? data[16].toString().trim() : '';
    let teamCode = '';
    if (teamName) {
        const teamsSheet = ss.getSheetByName('Teams');
        if (teamsSheet) {
            const tData = teamsSheet.getDataRange().getValues();
            for(let i=1; i<tData.length; i++) {
                if(tData[i][1] === teamName) { teamCode = tData[i][0]; break; }
            }
        }
    }
    
    let vocabProgress = decodeVocabBitmask(data[17]);

    // 動態計算連續打卡天數
    let activityLog = {};
    try { activityLog = JSON.parse(data[15] || '{}'); } catch(e) {}
    let checkInDays = getStreak(activityLog);

    // 計算各 Level 的單字進度
    let levelStats = { 1: {t:0, v:0}, 2: {t:0, v:0}, 3: {t:0, v:0}, 4: {t:0, v:0}, 5: {t:0, v:0}, 6: {t:0, v:0} };
    try {
        const cache = CacheService.getScriptCache();
        let map1 = cache.get('wordLevelMap_v2_1');
        let map2 = cache.get('wordLevelMap_v2_2');
        let tals = cache.get('levelTotals_v2');
        let wordMap = {};
        let totalsObj = null;

        if (map1 && map2 && tals) {
            wordMap = Object.assign(JSON.parse(map1), JSON.parse(map2));
            totalsObj = JSON.parse(tals);
        } else {
            const allWordsData = getCleanWordsData();
            let half = Math.floor(allWordsData.length / 2);
            let obj1 = {}, obj2 = {};
            totalsObj = {1:0, 2:0, 3:0, 4:0, 5:0, 6:0};
            
            allWordsData.forEach((r, idx) => {
                const lvl = String(r[2]).replace(/\D/g, '');
                if (lvl && totalsObj[lvl] !== undefined) {
                    totalsObj[lvl]++;
                    const pure = getPureWordBackend(r[0]).toLowerCase();
                    if (pure) {
                        if (idx < half) obj1[pure] = lvl;
                        else obj2[pure] = lvl;
                    }
                }
            });
            wordMap = Object.assign({}, obj1, obj2);
            cache.put('wordLevelMap_v2_1', JSON.stringify(obj1), 21600);
            cache.put('wordLevelMap_v2_2', JSON.stringify(obj2), 21600);
            cache.put('levelTotals_v2', JSON.stringify(totalsObj), 21600);
        }

        for (let k in totalsObj) {
            if (levelStats[k]) levelStats[k].t = totalsObj[k];
        }

        const seenNormalized = new Set();
        vocabProgress.forEach(word => {
            const normalized = getPureWordBackend(word).toLowerCase();
            if (!normalized || seenNormalized.has(normalized)) return;
            seenNormalized.add(normalized);
            let lvl = wordMap[normalized];
            if (lvl && levelStats[lvl]) {
                levelStats[lvl].v++;
            }
        });
    } catch(e) {}

    // 處理過期方案
    let plan = data[18] || 'Basic';
    let cycle = data[19] || 'monthly';
    let expiryDate = data[20];
    let justExpired = false;
    
    if (plan !== 'Basic' && expiryDate) {
        // 增加 1 天寬限期 (24 小時)
        let toleranceDate = new Date(expiryDate);
        toleranceDate.setDate(toleranceDate.getDate() + 1);
        
        if (new Date() > toleranceDate) {
            plan = 'Basic';
            cycle = 'monthly';
            expiryDate = '';
            summarySheet.getRange(row, 19).setValue('Basic');
            summarySheet.getRange(row, 20).setValue('monthly');
            summarySheet.getRange(row, 21).setValue('');
            justExpired = true;
        }
    }

    // 真實各題型統計與今日作答數
    const rawModeStats = (activityLog && activityLog._modeStats && typeof activityLog._modeStats === 'object') ? activityLog._modeStats : {};
    const modeStats = {
        en2ch: { a: parseInt(rawModeStats.en2ch && rawModeStats.en2ch.a, 10) || 0, c: parseInt(rawModeStats.en2ch && rawModeStats.en2ch.c, 10) || 0 },
        ch2en: { a: parseInt(rawModeStats.ch2en && rawModeStats.ch2en.a, 10) || 0, c: parseInt(rawModeStats.ch2en && rawModeStats.ch2en.c, 10) || 0 },
        listen: { a: parseInt(rawModeStats.listen && rawModeStats.listen.a, 10) || 0, c: parseInt(rawModeStats.listen && rawModeStats.listen.c, 10) || 0 },
        spell: { a: parseInt(rawModeStats.spell && rawModeStats.spell.a, 10) || 0, c: parseInt(rawModeStats.spell && rawModeStats.spell.c, 10) || 0 }
    };
    const todayAnswered = parseInt(activityLog['_q_' + getTaipeiDateString()], 10) || 0;
    const parsedApiDate = data[10] ? new Date(data[10]) : null;
    const lastApiDateStr = (parsedApiDate && !isNaN(parsedApiDate.getTime())) ? Utilities.formatDate(parsedApiDate, "Asia/Taipei", "yyyy-MM-dd") : '';
    const isApiDateToday = (lastApiDateStr === getTaipeiDateString());
    const todayTutorUsed = isApiDateToday ? (parseInt(data[8], 10) || 0) : 0;
    const todayEssayUsed = isApiDateToday ? (parseInt(data[9], 10) || 0) : 0;

    return { success: true, totalAnswered: data[1], totalCorrect: data[2], correctRate: data[1] === 0 ? '0%' : (data[2] / data[1] * 100).toFixed(2) + '%', avatar: data[4], hasApiKey: !!data[7], tutorUsed: todayTutorUsed, essayUsed: todayEssayUsed, todayAnswered: todayAnswered, modeStats: modeStats, totalXP: data[11] || 0, targetYear: data[12], needsGradeUpdate: isMissingYear, badges: data[13] || '', avatarFrame: data[14] || '', activityLog: data[15] || '{}', teamName: teamName, teamCode: teamCode, vocabProgress: vocabProgress, levelStats: levelStats, checkInDays: checkInDays, isLineBound: isLineBound, pushPref: pushPref, plan: plan, cycle: cycle, expiryDate: expiryDate, justExpired: justExpired };
}

function togglePushPref(username, isEnabled) {
    const lock = LockService.getScriptLock();
    try {
        lock.waitLock(10000);
        const sheet = ss.getSheetByName(USERS_SHEET_NAME);
        const row = findUserRow(USERS_SHEET_NAME, username);
        if (row === -1) return { success: false, message: '找不到帳號。' };
        sheet.getRange(row, 9).setValue(isEnabled);
        return { success: true };
    } catch(e) {
        return { success: false, message: e.message };
    } finally {
        lock.releaseLock();
    }
}

function updateApiKey(username, apiKey) { 
    const summarySheet = ss.getSheetByName(USER_SUMMARY_SHEET_NAME); const row = findUserRow(USER_SUMMARY_SHEET_NAME, username); 
    if (row !== -1) { summarySheet.getRange(row, 8).setValue(apiKey); return { success: true, message: 'API Key 綁定成功！' }; } 
    return { success: false }; 
}

// ==========================================
// 忘記密碼與意見回饋邏輯
// ==========================================
function submitFeedback(username, message) {
    const sheet = ss.getSheetByName('Feedback');
    if (!sheet) return { success: false, message: '系統錯誤：找不到 Feedback 表單' };
    sheet.appendRow([new Date(), username || '訪客', message]);
    return { success: true, message: '我們已收到您的寶貴意見，將會盡快處理！' };
}

function generateRandomPassword() {
    const chars = "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789";
    let pass = "";
    for (let i = 0; i < 8; i++) pass += chars.charAt(Math.floor(Math.random() * chars.length));
    return pass;
}

function bindEmail(username, email) {
    const row = findUserRow(USERS_SHEET_NAME, username);
    if(row === -1) return {success: false, message: '找不到帳號'};
    ss.getSheetByName(USERS_SHEET_NAME).getRange(row, 6).setValue(email);
    return {success: true};
}

function forgotPassword(username, email) {
    const cleanUser = String(username || '').trim();
    const cleanEmail = String(email || '').trim().toLowerCase();
    if (!cleanUser || !cleanEmail) {
        return { success: false, message: '請同時輸入帳號與綁定信箱。' };
    }

    const cache = CacheService.getScriptCache();
    const cooldownKey = `fp_cooldown_${cleanUser}`;
    if (cache.get(cooldownKey)) {
        return { success: false, message: '請於 10 分鐘後再試。' };
    }

    const lock = LockService.getScriptLock();
    try {
        lock.waitLock(5000);
        const row = findUserRow(USERS_SHEET_NAME, cleanUser);
        if (row === -1) return { success: false, message: '帳號或綁定信箱不正確。' };
        
        const usersSheet = ss.getSheetByName(USERS_SHEET_NAME);
        const savedEmail = String(usersSheet.getRange(row, 6).getValue() || '').trim();
        
        if (!savedEmail || savedEmail.toLowerCase() !== cleanEmail) {
            return { success: false, message: '帳號或綁定信箱不正確。' };
        }
        
        const newPass = generateRandomPassword();
        const newHash = hashPassword(cleanUser, newPass);
        
        try {
            MailApp.sendEmail({
                to: savedEmail,
                subject: "Vocab Nexus - 密碼重置通知",
                htmlBody: `<p>親愛的 <b>${cleanUser}</b> 您好，</p>
                           <p>您的密碼已成功重置！以下是系統為您產生的隨機臨時密碼：</p>
                           <h2 style="color:#3b82f6; background:#f8fafc; padding:10px; display:inline-block; border-radius:8px;">${newPass}</h2>
                           <p>請使用此密碼登入，並<b>強烈建議您登入後，立即前往「個人檔案」修改為您自己熟悉的密碼</b>。</p>
                           <p>祝 學習愉快！<br>Vocab Nexus 團隊敬上</p>`
            });
            
            usersSheet.getRange(row, 2).setValue(newHash); 
            cache.put(cooldownKey, '1', 600);
            return { success: true, message: '隨機密碼已寄至您的信箱，請查收！' };
            
        } catch(mailError) {
            return { success: false, message: '寄信權限遭拒絕！請開發者進入 GAS 重新發布為「新版本」以授予寄信權限。' };
        }
    } catch(e) {
        return { success: false, message: e.message };
    } finally {
        lock.releaseLock();
    }
}

function forceAuth() {
    MailApp.sendEmail(Session.getActiveUser().getEmail(), "觸發授權專用", "看到這封信代表權限開啟成功！");
}

// ==========================================
// 輔助函式：自動建立缺失的表單
// ==========================================
function ensureSheetExists(sheetName, headers) {
    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
        sheet = ss.insertSheet(sheetName);
        if (headers) sheet.appendRow(headers);
    }
    return sheet;
}

// ==========================================
// 戰隊管理員 API
// ==========================================
function manageTeamAdmin(teamName, username, targetUser, adminAction) {
    const lock = LockService.getScriptLock();
    try {
        lock.waitLock(10000);
        const teamsSheet = ss.getSheetByName('Teams');
        if (!teamsSheet) return { success: false, message: '找不到 Teams 表單' };
        const data = teamsSheet.getDataRange().getValues();
        let targetRow = -1;
        let admin1 = '';
        let admin2 = '';
        
        for (let i = 1; i < data.length; i++) {
            if (data[i][1] === teamName) {
                targetRow = i + 1;
                admin1 = data[i][2];
                admin2 = data[i][4];
                break;
            }
        }
        
        if (targetRow === -1) return { success: false, message: '戰隊不存在' };
        if (username !== admin1) return { success: false, message: '只有創立者 (Admin1) 才能變更管理員權限' };
        if (targetUser === admin1) return { success: false, message: '不能變更創立者的權限' };
        
        if (adminAction === 'promote') {
            if (admin2 && admin2 !== targetUser) return { success: false, message: '目前已有一位副管理員，請先解除原有副管理員再升級他人' };
            teamsSheet.getRange(targetRow, 5).setValue(targetUser); // Col 5 is Admin2
            pushSystemMessage(teamName, `創立者 ${admin1} 已將 ${targetUser} 設為副管理員。`);
            clearLeaderboardCache();
            return { success: true, message: `已將 ${targetUser} 設為副管理員` };
        } else if (adminAction === 'demote') {
            if (admin2 !== targetUser) return { success: false, message: '該使用者並非副管理員' };
            teamsSheet.getRange(targetRow, 5).setValue('');
            pushSystemMessage(teamName, `創立者 ${admin1} 已解除 ${targetUser} 的副管理員職務。`);
            clearLeaderboardCache();
            return { success: true, message: `已解除 ${targetUser} 的副管理員權限` };
        }
        return { success: false, message: '無效的操作' };
    } catch(e) {
        return { success: false, message: e.message };
    } finally {
        lock.releaseLock();
    }
}

// 踢除組員 API (雙重確認制)
function kickTeamMember(teamName, username, targetUser) {
    const lock = LockService.getScriptLock();
    try {
        lock.waitLock(10000);
        const teamsSheet = ss.getSheetByName('Teams');
        const summarySheet = ss.getSheetByName('UserSummary');
        
        if (!teamsSheet || !summarySheet) return { success: false, message: '找不到相關表單' };
        
        const data = teamsSheet.getDataRange().getValues();
        let targetRow = -1;
        let admin1 = '';
        let admin2 = '';
        let kickReqRaw = '';
        
        for (let i = 1; i < data.length; i++) {
            if (data[i][1] === teamName) {
                targetRow = i + 1;
                admin1 = data[i][2];
                admin2 = data[i][4];
                kickReqRaw = data[i][5];
                break;
            }
        }
        
        if (targetRow === -1) return { success: false, message: '戰隊不存在' };
        if (username !== admin1 && username !== admin2) return { success: false, message: '您不是管理員，無法執行此操作' };
        if (targetUser === admin1) return { success: false, message: '不能踢除創立者' };
        
        let kickReq = {};
        if (kickReqRaw) {
            try { kickReq = JSON.parse(kickReqRaw); } catch(e) {}
        }
        
        // 檢查目標使用者是否真的在該戰隊中
        const dataSummary = summarySheet.getDataRange().getValues();
        let userRow = -1;
        for (let i=1; i<dataSummary.length; i++) {
             if (dataSummary[i][0] === targetUser) { userRow = i+1; break; }
        }
        
        if (userRow === -1 || summarySheet.getRange(userRow, 17).getValue() !== teamName) {
            return { success: false, message: '該使用者不在您的戰隊中' };
        }
        
        // 處理踢除請求
        if (!kickReq[targetUser]) kickReq[targetUser] = [];
        
        if (!kickReq[targetUser].includes(username)) {
            kickReq[targetUser].push(username);
        }
        
        let neededAdmins = (admin1 && admin2) ? 2 : 1;
        
        if (kickReq[targetUser].length >= neededAdmins) {
            // 所有管理員皆同意，執行踢除
            summarySheet.getRange(userRow, 17).setValue(''); // 移除使用者的戰隊歸屬
            delete kickReq[targetUser]; // 清除請求紀錄
            teamsSheet.getRange(targetRow, 6).setValue(JSON.stringify(kickReq));
            
            // 如果目標使用者是 admin2，順便解除職務
            if (targetUser === admin2) {
                teamsSheet.getRange(targetRow, 5).setValue('');
            }
            
            pushSystemMessage(teamName, `管理員已將 ${targetUser} 移出戰隊。`);
            clearLeaderboardCache();
            return { success: true, message: `已將 ${targetUser} 移出戰隊` };
        } else {
            // 需要雙重確認
            teamsSheet.getRange(targetRow, 6).setValue(JSON.stringify(kickReq));
            pushSystemMessage(teamName, `管理員 ${username} 已發起移出 ${targetUser} 的申請（需所有管理員同意）。`);
            clearLeaderboardCache();
            return { success: true, message: `已發起踢除請求，等待另一位管理員同意` };
        }
        
    } catch(e) {
        return { success: false, message: e.message };
    } finally {
        lock.releaseLock();
    }
}

// ==========================================
// 社群貼文 API
// ==========================================
function getPosts() {
    try {
        const postsSheet = ensureSheetExists('Posts', ['PostID', 'Author', 'Content', 'Timestamp', 'Likes', 'Comments']);
        if (postsSheet.getLastRow() < 2) return { success: true, posts: [] };
        
        const data = postsSheet.getRange(2, 1, postsSheet.getLastRow() - 1, 6).getValues();
        let posts = data.map(r => {
            let likes = [];
            let comments = [];
            try { if (r[4]) likes = JSON.parse(r[4]); } catch(e) {}
            try { if (r[5]) comments = JSON.parse(r[5]); } catch(e) {}
            return {
                id: r[0],
                author: r[1],
                content: r[2],
                timestamp: r[3],
                likes: likes,
                comments: comments
            };
        });
        
        // 取得大頭貼
        const summarySheet = ss.getSheetByName('UserSummary');
        const usersData = summarySheet.getDataRange().getValues();
        const avatarMap = {};
        for(let i=1; i<usersData.length; i++) {
            avatarMap[usersData[i][0]] = usersData[i][4] || '🎓';
        }
        
        posts.forEach(p => {
            p.avatar = avatarMap[p.author] || '🎓';
            p.comments.forEach(c => {
                c.avatar = avatarMap[c.author] || '🎓';
            });
        });
        
        posts.sort((a, b) => new Date(b.timestamp) - new Date(a.timestamp));
        return { success: true, posts: posts.slice(0, 100) };
    } catch(e) { return { success: false, message: e.message }; }
}

function createPost(username, content) {
    const lock = LockService.getScriptLock();
    try {
        lock.waitLock(5000);
        const postsSheet = ensureSheetExists('Posts', ['PostID', 'Author', 'Content', 'Timestamp', 'Likes', 'Comments']);
        const id = Utilities.getUuid();
        postsSheet.appendRow([id, username, content, new Date(), '[]', '[]']);
        return { success: true, message: '貼文發布成功' };
    } catch(e) { return { success: false, message: e.message }; } finally { lock.releaseLock(); }
}

function likePost(postId, username) {
    const lock = LockService.getScriptLock();
    try {
        lock.waitLock(5000);
        const postsSheet = ensureSheetExists('Posts', ['PostID', 'Author', 'Content', 'Timestamp', 'Likes', 'Comments']);
        const data = postsSheet.getDataRange().getValues();
        for (let i = 1; i < data.length; i++) {
            if (data[i][0] === postId) {
                let likes = [];
                try { if (data[i][4]) likes = JSON.parse(data[i][4]); } catch(e) {}
                const idx = likes.indexOf(username);
                if (idx > -1) likes.splice(idx, 1);
                else likes.push(username);
                postsSheet.getRange(i + 1, 5).setValue(JSON.stringify(likes));
                return { success: true };
            }
        }
        return { success: false, message: '找不到貼文' };
    } catch(e) { return { success: false, message: e.message }; } finally { lock.releaseLock(); }
}

function commentPost(postId, username, content, replyToId) {
    const lock = LockService.getScriptLock();
    try {
        lock.waitLock(5000);
        const postsSheet = ensureSheetExists('Posts', ['PostID', 'Author', 'Content', 'Timestamp', 'Likes', 'Comments']);
        const data = postsSheet.getDataRange().getValues();
        for (let i = 1; i < data.length; i++) {
            if (data[i][0] === postId) {
                let comments = [];
                try { if (data[i][5]) comments = JSON.parse(data[i][5]); } catch(e) {}
                let cId = new Date().getTime().toString() + Math.floor(Math.random()*1000).toString();
                comments.push({ id: cId, author: username, content: content, timestamp: new Date(), replyTo: replyToId || null });
                postsSheet.getRange(i + 1, 6).setValue(JSON.stringify(comments));
                return { success: true, commentId: cId };
            }
        }
        return { success: false, message: '找不到貼文' };
    } catch(e) { return { success: false, message: e.message }; } finally { lock.releaseLock(); }
}

function toggleCommentLike(postId, commentId, username) {
    const lock = LockService.getScriptLock();
    try {
        lock.waitLock(5000);
        const postsSheet = ss.getSheetByName('Posts') || SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Posts');
        if(!postsSheet) return { success: false, message: '找不到 Posts 工作表' };
        
        const data = postsSheet.getDataRange().getValues();
        for (let i = 1; i < data.length; i++) {
            if (String(data[i][0]) === String(postId)) {
                let comments = [];
                try { if (data[i][5]) comments = JSON.parse(data[i][5]); } catch(e) {}
                let changed = false;
                
                const targetU = String(username).trim();
                
                comments.forEach(c => {
                    let cid = c.id || c.timestamp;
                    if (String(cid) === String(commentId)) {
                        c.likes = c.likes || [];
                        let idx = c.likes.indexOf(targetU);
                        if (idx > -1) c.likes.splice(idx, 1);
                        else c.likes.push(targetU);
                        changed = true;
                    }
                    if (c.replies) {
                        c.replies.forEach(r => {
                            let rid = r.id || r.timestamp;
                            if (String(rid) === String(commentId)) {
                                r.likes = r.likes || [];
                                let idx = r.likes.indexOf(targetU);
                                if (idx > -1) r.likes.splice(idx, 1);
                                else r.likes.push(targetU);
                                changed = true;
                            }
                        });
                    }
                });
                
                if (changed) postsSheet.getRange(i + 1, 6).setValue(JSON.stringify(comments));
                return { success: true };
            }
        }
        return { success: false, message: '找不到貼文' };
    } catch(e) { 
        return { success: false, message: e.message }; 
    } finally { 
        lock.releaseLock(); 
    }
}

// ==========================================
// 私訊 API
// ==========================================
function getMyInbox(username) {
    try {
        const dmsSheet = ensureSheetExists('DMs', ['MsgID', 'Sender', 'Receiver', 'Content', 'Timestamp', 'IsRead']);
        if (dmsSheet.getLastRow() < 2) return { success: true, inbox: [] };
        const data = dmsSheet.getDataRange().getValues();
        let map = {};
        for(let i=1; i<data.length; i++) {
            let s = data[i][1]; let r = data[i][2];
            let time = new Date(data[i][4]);
            
            let displayMsg = data[i][3];
            try {
                let parsed = JSON.parse(displayMsg);
                if (parsed && typeof parsed === 'object') {
                    if (parsed.text) displayMsg = parsed.text;
                    else if (parsed.content) displayMsg = parsed.content;
                }
            } catch (e) {}
            
            if(s === username) { map[r] = { user: r, lastMsg: displayMsg, time: time, lastSender: s }; }
            else if(r === username) { map[s] = { user: s, lastMsg: displayMsg, time: time, lastSender: s }; }
        }
        let list = Object.values(map).sort((a,b) => b.time - a.time);
        return { success: true, inbox: list };
    } catch(e) { return { success: false, message: e.message }; }
}

function syncDM(username, otherUser, type, payload) {
    if (!otherUser) return { success: false, message: 'Missing otherUser' };
    const dmsSheet = ensureSheetExists('DMs', ['MsgID', 'Sender', 'Receiver', 'Content', 'Timestamp', 'IsRead']);
    
    try {
        if (type === 'get') {
            const summarySheet = ss.getSheetByName('UserSummary');
            let avatarMap = {};
            if (summarySheet) {
                const usersData = summarySheet.getDataRange().getValues();
                for(let i=1; i<usersData.length; i++) { avatarMap[usersData[i][0]] = usersData[i][4] || '👤'; }
            }

            const data = dmsSheet.getDataRange().getValues();
            let msgs = [];
            const targetU = String(username).trim();
            const targetO = String(otherUser).trim();
            
            for (let i = 1; i < data.length; i++) {
                const sender = String(data[i][1]).trim();
                const receiver = String(data[i][2]).trim();
                
                if ((sender === targetU && receiver === targetO) || (sender === targetO && receiver === targetU)) {
                    let content = data[i][3];
                    let msgObj;
                    let rawDate = new Date(data[i][4]);
                    if (isNaN(rawDate.getTime())) rawDate = new Date();

                    try {
                        msgObj = JSON.parse(content);
                        if (typeof msgObj !== 'object' || msgObj === null) throw new Error('Not an object');
                        if (!msgObj.text && !msgObj.content) throw new Error('No text');
                        if (!msgObj.sender) msgObj.sender = sender;
                        if (!msgObj.text) msgObj.text = msgObj.content; // fallback
                        if (!msgObj.time) msgObj.time = Utilities.formatDate(rawDate, "Asia/Taipei", "HH:mm");
                        if (!msgObj.rawTime) msgObj.rawTime = rawDate.toISOString();
                    } catch(e) {
                        msgObj = {
                            id: data[i][0] || 'old_'+i,
                            sender: sender,
                            text: content,
                            time: Utilities.formatDate(rawDate, "Asia/Taipei", "HH:mm"),
                            rawTime: rawDate.toISOString()
                        };
                    }
                    msgObj.avatar = avatarMap[sender] || '👤';
                    msgs.push(msgObj);
                }
            }
            return { success: true, messages: msgs.slice(-100) };
        }
        
        const lock = LockService.getScriptLock();
        lock.waitLock(5000);
        
        if (type === 'send') {
            const senderClean = String(username).trim();
            const receiverClean = String(otherUser).trim();
            dmsSheet.appendRow([payload.id, senderClean, receiverClean, JSON.stringify(payload), new Date(), false]);
            lock.releaseLock();
            return { success: true };
        }
        
        if (type === 'unsend') {
            const senderClean = String(username).trim();
            const receiverClean = String(otherUser).trim();
            const data = dmsSheet.getDataRange().getValues();
            for (let i = data.length - 1; i >= 1; i--) {
                const sender = String(data[i][1]).trim();
                const receiver = String(data[i][2]).trim();
                if (((sender === senderClean && receiver === receiverClean) || (sender === receiverClean && receiver === senderClean)) && data[i][0] === payload.id) {
                    let m;
                    try { m = JSON.parse(data[i][3]); } catch(e) { m = {id: payload.id}; }
                    if (m.sender !== username && username !== 'System') {
                        lock.releaseLock();
                        return { success: false, message: '無權限' };
                    }
                    m.text = '此訊息已收回';
                    m.isUnsent = true;
                    m.reactions = {};
                    dmsSheet.getRange(i+1, 4).setValue(JSON.stringify(m));
                    lock.releaseLock();
                    return { success: true };
                }
            }
            lock.releaseLock();
            return { success: false, message: '找不到該訊息' };
        }

        if (type === 'replace') {
            const senderClean = String(username).trim();
            const receiverClean = String(otherUser).trim();
            const data = dmsSheet.getDataRange().getValues();
            for (let i = data.length - 1; i >= 1; i--) {
                const sender = String(data[i][1]).trim();
                const receiver = String(data[i][2]).trim();
                if (((sender === senderClean && receiver === receiverClean) || (sender === receiverClean && receiver === senderClean)) && data[i][0] === payload.id) {
                    dmsSheet.getRange(i+1, 4).setValue(JSON.stringify(payload));
                    lock.releaseLock();
                    return { success: true };
                }
            }
            lock.releaseLock();
            return { success: false, message: '找不到該訊息' };
        }
    } catch (e) { return { success: false, message: e.message }; }
}

// ==========================================
// LINE 每日推播通知 (手動設定觸發器)
// ==========================================
function sendDailyPushNotifications() {
    const usersSheet = ss.getSheetByName(USERS_SHEET_NAME);
    const summarySheet = ss.getSheetByName(USER_SUMMARY_SHEET_NAME);
    const uData = usersSheet.getDataRange().getValues();
    const sData = summarySheet.getDataRange().getValues();
    const channelToken = PropertiesService.getScriptProperties().getProperty('LINE_CHANNEL_TOKEN');
    
    if (!channelToken) {
        console.error('尚未設定 Script Properties 中的 LINE_CHANNEL_TOKEN，無法發送推播。');
        return;
    }

    // Map summary data by username
    let summaryMap = {};
    for (let i = 1; i < sData.length; i++) {
        let actLog = {};
        try { actLog = JSON.parse(sData[i][15] || '{}'); } catch(e) {}
        summaryMap[sData[i][0]] = {
            plan: sData[i][18] || 'Basic',
            expiryDate: sData[i][20],
            streak: getStreak(actLog)
        };
    }

    const pushUrl = 'https://api.line.me/v2/bot/message/push'; 
    let sentCount = 0;
    
    for (let i = 1; i < uData.length; i++) {
        let username = uData[i][0];
        let uid = uData[i][7]; // Col H
        let pushPref = uData[i][8]; // Col I
        
        if (pushPref === false || pushPref === 'false' || pushPref === 0) continue;
        
        if (uid && uid.toString().trim().length === 33 && uid.toString().trim().startsWith('U')) {
            let uidStr = uid.toString().trim();
            let sInfo = summaryMap[username] || { plan: 'Basic', streak: 0 };
            
            let titleText = sInfo.plan === 'Basic' 
                ? '早安，' + username
                : '早安，' + username + '（' + sInfo.plan + ' 會員）';
                
            let streakDesc = sInfo.streak > 0 ? sInfo.streak + ' 天' : '尚未開始';
            
            let contentsArray = [
                {
                    "type": "box",
                    "layout": "horizontal",
                    "contents": [
                        { "type": "text", "text": "連續學習天數", "size": "sm", "color": "#64748B", "flex": 2 },
                        { "type": "text", "text": streakDesc, "size": "sm", "color": (sInfo.streak > 0 ? "#0066FF" : "#64748B"), "weight": "bold", "align": "end", "flex": 1 }
                    ]
                }
            ];
            
            if (sInfo.plan === 'Basic') {
                contentsArray.push({
                    "type": "box",
                    "layout": "horizontal",
                    "margin": "md",
                    "contents": [
                        { "type": "text", "text": "今日測驗額度", "size": "sm", "color": "#64748B", "flex": 2 },
                        { "type": "text", "text": "50 題", "size": "sm", "color": "#0066FF", "weight": "bold", "align": "end", "flex": 1 }
                    ]
                });
            } else {
                contentsArray.push({
                    "type": "box",
                    "layout": "horizontal",
                    "margin": "md",
                    "contents": [
                        { "type": "text", "text": "今日測驗額度", "size": "sm", "color": "#64748B", "flex": 2 },
                        { "type": "text", "text": "無上限", "size": "sm", "color": "#0066FF", "weight": "bold", "align": "end", "flex": 1 }
                    ]
                });
                
                if (sInfo.expiryDate) {
                    let expDate = new Date(sInfo.expiryDate);
                    let now = new Date();
                    let diffDays = Math.ceil((expDate.getTime() - now.getTime()) / (1000 * 3600 * 24));
                    if (diffDays >= 0 && diffDays <= 5) {
                        contentsArray.push({
                            "type": "text",
                            "text": "方案到期提醒：您的方案將於 " + diffDays + " 天後到期，請留意續約時間。",
                            "size": "xs",
                            "color": "#D97706",
                            "wrap": true,
                            "margin": "lg",
                            "weight": "bold"
                        });
                    }
                }
            }
            
            let flexBubble = {
                "type": "bubble",
                "size": "mega",
                "body": {
                    "type": "box",
                    "layout": "vertical",
                    "contents": [
                        { "type": "text", "text": "VOCAB NEXUS", "weight": "bold", "color": "#0066FF", "size": "xs" },
                        { "type": "text", "text": "每日學習提醒", "weight": "bold", "size": "xl", "color": "#0F172A", "margin": "sm" },
                        { "type": "text", "text": titleText, "size": "sm", "color": "#334155", "wrap": true, "margin": "md", "weight": "bold" },
                        { "type": "separator", "margin": "xl", "color": "#E2E8F0" },
                        { "type": "box", "layout": "vertical", "margin": "xl", "spacing": "sm", "contents": contentsArray },
                        { "type": "separator", "margin": "xl", "color": "#E2E8F0" },
                        { "type": "text", "text": "建議每日固定完成錯題記憶排程複習，以間隔重複強化長期記憶。", "wrap": true, "size": "xs", "color": "#64748B", "margin": "xl" }
                    ]
                },
                "footer": {
                    "type": "box",
                    "layout": "vertical",
                    "spacing": "sm",
                    "contents": [
                        {
                            "type": "box",
                            "layout": "vertical",
                            "contents": [
                                {
                                    "type": "text",
                                    "text": "前往 Vocab Nexus",
                                    "color": "#FFFFFF",
                                    "align": "center",
                                    "weight": "bold",
                                    "size": "md"
                                }
                            ],
                            "paddingAll": "12px",
                            "backgroundColor": "#0066FF",
                            "cornerRadius": "8px",
                            "action": {
                                "type": "uri",
                                "label": "前往 Vocab Nexus",
                                "uri": "https://vocab.yangtechnology.com/"
                            }
                        }
                    ]
                }
            };
            
            let payload = {
                to: uidStr,
                messages: [{ 
                    type: 'flex', 
                    altText: 'Vocab Nexus 每日推播提醒已送達', 
                    contents: flexBubble 
                }]
            };
            
            try {
                UrlFetchApp.fetch(pushUrl, {
                    method: 'post',
                    headers: { 'Content-Type': 'application/json', 'Authorization': 'Bearer ' + channelToken },
                    payload: JSON.stringify(payload)
                });
                sentCount++;
            } catch(e) {
                console.error('推播失敗 (UID: ' + uidStr + '): ', e);
            }
        }
    }
    console.log('推播發送完畢，共成功發送給 ' + sentCount + ' 位使用者。');
}
