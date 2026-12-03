function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('พังกาญจน์ Farm Island 3D')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no');
}

// ============================================================================
// 1. ฐานข้อมูล Google Sheets (สร้างชีตและอัปเกรดคอลัมน์อัตโนมัติ)
// ============================================================================
function getDb_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const ensureSheet = (name, headers, defaultRows) => {
    let sh = ss.getSheetByName(name);
    if (!sh) {
      sh = ss.insertSheet(name);
      sh.appendRow(headers);
      sh.setFrozenRows(1);
      if (defaultRows && defaultRows.length > 0) {
        sh.getRange(2, 1, defaultRows.length, headers.length).setValues(defaultRows);
      }
    } else if (sh.getLastRow() <= 1 && defaultRows && defaultRows.length > 0) {
      // กรณีมีแท็บว่างเปล่าอยู่แล้ว ให้เติมข้อมูลเริ่มต้นให้อัตโนมัติ
      sh.getRange(1, 1, 1, headers.length).setValues([headers]);
      sh.setFrozenRows(1);
      sh.getRange(2, 1, defaultRows.length, headers.length).setValues(defaultRows);
    }
    return sh;
  };

  const shopHeaders = [
    'ItemId', 'Category', 'Name', 'Icon', 'BuyPrice', 'SellPrice',
    'GrowSec', 'EffectType', 'EffectVal', 'RiskVal', 'Permanent', 'Active', 'Desc', 'MinLevel'
  ];
  const shopSheet = ensureSheet('ShopItems', shopHeaders, getDefaultShopRows_());
  // อัปเกรดชีต ShopItems เก่าที่ยังไม่มีคอลัมน์ MinLevel (คอลัมน์ 14)
  if (shopSheet.getLastColumn() < 14) {
    shopSheet.getRange(1, 14).setValue('MinLevel');
    const lastR = shopSheet.getLastRow();
    if (lastR >= 2) {
      const defMap = {};
      getDefaultShopRows_().forEach(r => { defMap[r[0]] = r[13]; });
      const ids = shopSheet.getRange(2, 1, lastR - 1, 1).getValues();
      const lvVals = ids.map(r => [defMap[String(r[0])] || 1]);
      shopSheet.getRange(2, 14, lastR - 1, 1).setValues(lvVals);
    }
  }

  const gameHeaders = [
    'UserId', 'Coins', 'UnlockedPlots', 'HouseLevel', 'InventoryJson',
    'PlotsJson', 'ItemsJson', 'PetsJson', 'ActivePet', 'ShieldsJson',
    'ActiveEffectsJson', 'UpdatedAt', 'Level', 'XP',
    'PetStarsJson', 'PetLevelsJson', 'PrestigeDecorJson'
  ];
  const gameSheet = ensureSheet('GameData', gameHeaders, null);
  // อัปเกรดชีต GameData เก่าที่ยังไม่มีคอลัมน์ Level, XP (คอลัมน์ 13-14)
  if (gameSheet.getLastColumn() < 14) {
    gameSheet.getRange(1, 13, 1, 2).setValues([['Level', 'XP']]);
    const lastR = gameSheet.getLastRow();
    if (lastR >= 2) {
      const initLv = Array.from({ length: lastR - 1 }, () => [1, 0]);
      gameSheet.getRange(2, 13, lastR - 1, 2).setValues(initLv);
    }
  }
  // เติมหัวตารางคอลัมน์ 15-17 ให้ครบ 17 คอลัมน์ (โดยไม่เขียนทับข้อมูลผู้เล่นเดิมที่มีอยู่แล้ว)
  if (gameSheet.getLastColumn() < 17 || !String(gameSheet.getRange(1, 15).getValue()).trim()) {
    gameSheet.getRange(1, 15, 1, 3).setValues([['PetStarsJson', 'PetLevelsJson', 'PrestigeDecorJson']]);
  }

  return {
    ss: ss,
    admin: ss.getSheetByName('AdminID'),
    users: ensureSheet('Users', [
      'UserId', 'Username', 'DisplayName', 'PasswordHash', 'Salt',
      'Token', 'ActiveTitle', 'CustomTitle', 'StatsJson', 'CreatedAt'
    ]),
    game: gameSheet,
    resets: ensureSheet('ResetRequests', ['Username', 'Status', 'Pin', 'RequestedAt']),
    shop: shopSheet,
    coupons: ensureSheet('Coupons', [
      'Code', 'RewardType', 'RewardId', 'RewardQty', 'MaxTotalUses',
      'MaxPerUser', 'UsedCount', 'UsedByJson', 'Active', 'CreatedAt'
    ]),
    logs: ensureSheet('FarmLogs', [
      'Timestamp', 'TargetUserId', 'ActorUserId', 'ActorName', 'ActionType', 'Message', 'PayloadJson'
    ]),
    chat: ensureSheet('ChatMessages', [
      'MsgId', 'Timestamp', 'UserId', 'DisplayName', 'ActiveTitle', 'Level', 'Role', 'Message'
    ])
  };
}

function getDefaultShopRows_() {
  return [
    // 1. เมล็ดพืช (seed) - [id, cat, name, icon, buy, sell, growSec, effType, effVal, risk, perm, active, desc, minLevel]
    ['morning_glory', 'seed', 'ผักบุ้งจีน', '🥬', 10, 20, 4, 'crop', 10, 0, false, true, 'โตไวมาก เงินหมุนเร็ว เหมาะสำหรับเริ่มต้น', 1],
    ['tomato', 'seed', 'มะเขือเทศ', '🍅', 25, 55, 6, 'crop', 15, 0, false, true, 'ปลูกง่าย ผลผลิตสีแดงสดใส', 1],
    ['carrot', 'seed', 'แครอท', '🥕', 50, 120, 9, 'crop', 20, 0, false, true, 'กำไรดี คุ้มค่ากับการรอคอย', 2],
    ['cabbage', 'seed', 'กะหล่ำปลี', '🥦', 100, 260, 13, 'crop', 25, 0, false, true, 'หัวใหญ่ราคาดี ต้องหมั่นดูแลวัชพืช', 3],
    ['strawberry', 'seed', 'สตรอว์เบอร์รี', '🍓', 250, 680, 18, 'crop', 35, 0, false, true, 'ผลไม้หายาก ขายได้ราคาสูงมาก', 5],
    ['durian', 'seed', 'ทุเรียนทองคำ', '👑', 800, 2400, 28, 'crop', 45, 0, false, true, 'ราชาผลไม้พังกาญจน์ ขายทีเดียวรวย', 8],

    // 2. ปุ๋ย (fertilizer)
    ['fert_speed', 'fertilizer', 'ปุ๋ยเร่งโต', '⚡', 30, 0, 0, 'speed_boost', 40, 0, false, true, 'ลดระยะเวลารอเก็บเกี่ยวในแปลงลง 40%', 1],
    ['fert_yield', 'fertilizer', 'ปุ๋ยเพิ่มผลผลิต', '✨', 60, 0, 0, 'yield_x2', 2, 0, false, true, 'เพิ่มจำนวนผลผลิตตอนเก็บเกี่ยวเป็น x2 ชิ้น', 2],
    ['fert_gold', 'fertilizer', 'ปุ๋ยเกรดทองพรีเมียม', '🌟', 120, 0, 0, 'gold_crop', 2, 0, false, true, 'ทำให้ผลผลิตเป็นเกรดทอง ขายได้ราคา x2', 4],
    ['fert_chem', 'fertilizer', 'ปุ๋ยเคมีสูตรแรง', '☣️', 45, 0, 0, 'chem_boost', 65, 100, false, true, 'โตไวขึ้น 65% ทันที แต่รอบหน้าดินจะเสื่อมสภาพ', 2],

    // 3. กำจัดวัชพืช (weed)
    ['weed_mower', 'weed', 'เครื่องตัดหญ้า', '🚜', 150, 0, 0, 'mower', 1, 0, true, true, 'ใช้ได้ถาวร! คลิกกำจัดวัชพืชทีละแปลง ปลอดภัย 100%', 2],
    ['weed_herbicide', 'weed', 'ยาฆ่าหญ้า', '☠️', 25, 0, 0, 'herbicide', 100, 30, false, true, 'กำจัดหญ้าทุกแปลงทันที แต่เสี่ยง 30% พืชโตช้า / 10% พืชตาย', 1],
    ['weed_bug', 'weed', 'แมลงกำจัดวัชพืช', '🐞', 35, 0, 0, 'weed_bug', 100, 25, false, true, 'กำจัดหญ้าหมดจด แต่เสี่ยง 25% แมลงกัดกินผลผลิต', 1],
    ['weed_mulch', 'weed', 'ผ้าคลุมดินกันหญ้า', '🧶', 50, 0, 0, 'mulch', 1, 0, false, true, 'ปูรองแปลง ป้องกันวัชพืชเกิดตลอด 1 รอบปลูก', 2],

    // 4. อุปกรณ์ & ฟื้นฟู (tool)
    ['tool_watercan', 'tool', 'บัวรดน้ำพลังแรง', '🚿', 120, 0, 0, 'watercan', 25, 0, true, true, 'ไอเทมถาวร: พืชทุกแปลงโตไวขึ้น +25%', 2],
    ['tool_sprinkler', 'tool', 'สปริงเกอร์อัตโนมัติ', '💦', 350, 0, 0, 'sprinkler', 40, 0, true, true, 'ไอเทมถาวร: รดน้ำอัตโนมัติทุกแปลง โตไว +40%', 5],
    ['tool_revive', 'tool', 'น้ำยาชุบชีวิตพืช', '🧪', 40, 0, 0, 'revive', 1, 0, false, true, 'ชุบชีวิตพืชที่เหี่ยวตายหรือละลายน้ำแข็งในแปลง', 1],
    ['tool_compost', 'tool', 'ปุ๋ยหมักฟื้นฟูดิน', '🌱', 30, 0, 0, 'compost', 1, 0, false, true, 'แก้สถานะดินเสื่อมสภาพและดินแข็งโป๊ก', 1],

    // 5. ไข่สัตว์เลี้ยง 3D (pet_egg)
    ['egg_basic', 'pet_egg', 'ไข่สุ่มสัตว์เลี้ยงพังกาญจน์', '🥚', 180, 0, 0, 'egg_basic', 1, 0, false, true, 'สุ่มรับสัตว์เลี้ยง 3D เดินในสวน (Common - Legendary)', 2],
    ['egg_golden', 'pet_egg', 'ไข่ทองคำการันตี Rare+', '🪺', 450, 0, 0, 'egg_golden', 1, 0, false, true, 'สุ่มรับสัตว์เลี้ยง 3D ระดับ Rare, Epic หรือ Legendary เท่านั้น', 5],

    // 6. ไอเทมแกล้งเพื่อน 20 รายการ (prank)
    ['prank_01', 'prank', 'ระเบิดเมล็ดวัชพืช', '🌿', 30, 0, 0, 'prank', 1, 0, false, true, 'เสกวัชพืช 3D งอกบนแปลงเพื่อนทันที 3 ช่อง', 1],
    ['prank_02', 'prank', 'ฝูงตั๊กแตนจอมตะกละ', '🦗', 45, 0, 0, 'prank', 2, 0, false, true, 'ลดผลผลิตในแปลงของเพื่อนลง 20%', 2],
    ['prank_03', 'prank', 'น้ำยาหอยทากสโลว์โมชัน', '🐌', 40, 0, 0, 'prank', 3, 0, false, true, 'ทำให้พืชทุกแปลงของเพื่อนโตช้าลง 30% นาน 60 วิ', 2],
    ['prank_04', 'prank', 'ระเบิดโคลนสาดจอ', '💩', 35, 0, 0, 'prank', 4, 0, false, true, 'สาดโคลนเลอะหน้าจอเพื่อน เพื่อนต้องคลิกเช็ดออก', 1],
    ['prank_05', 'prank', 'เมฆฝนกรด', '⛈️', 55, 0, 0, 'prank', 5, 0, false, true, 'ล้างสถานะผลผลิตเกรดทองในสวนเพื่อน', 3],
    ['prank_06', 'prank', 'นกหวีดเรียกฝูงอีกา', '🐦‍⬛', 40, 0, 0, 'prank', 6, 0, false, true, 'เรียกฝูงอีกามาป่วนแปลงเพื่อน นาน 45 วิ', 2],
    ['prank_07', 'prank', 'ปืนสลับป้ายราคา', '🏷️', 45, 0, 0, 'prank', 7, 0, false, true, 'ป่วนป้ายราคาในร้านค้าเพื่อนชั่วคราว 60 วิ', 2],
    ['prank_08', 'prank', 'ขนมเสาะท้องสัตว์เลี้ยง', '🤢', 60, 0, 0, 'prank', 8, 0, false, true, 'ทำให้สัตว์เลี้ยง 3D ของเพื่อนปวดท้องพักงาน 60 วิ', 3],
    ['prank_09', 'prank', 'คำสาปดินแข็งโป๊ก', '🪨', 50, 0, 0, 'prank', 9, 0, false, true, 'สาปดินแปลงเพื่อนให้แข็ง เพื่อนต้องคลิกพรวนดินแก้', 3],
    ['prank_10', 'prank', 'ระเบิดหมอกลงจัด', '🌫️', 35, 0, 0, 'prank', 10, 0, false, true, 'ปล่อยหมอก 3D หนาคลุมเกาะเพื่อน นาน 45 วิ', 1],
    ['prank_11', 'prank', 'ไวรัสช็อตหุ่นยนต์', '⚡', 50, 0, 0, 'prank', 11, 0, false, true, 'ช็อตหุ่นยนต์ควิซของเพื่อนให้พังทันที 20 วิ', 2],
    ['prank_12', 'prank', 'ผ้าคลุมหัวขโมยเงา', '🥷', 65, 0, 0, 'prank', 12, 0, false, true, 'บัฟตัวเอง: เพิ่มโอกาสขโมยผักสำเร็จ +25%', 4],
    ['prank_13', 'prank', 'ระเบิดตดเหม็นคลุ้ง', '🦨', 35, 0, 0, 'prank', 13, 0, false, true, 'ปล่อยควันเขียวลอยคลุ้งรอบบ้านเพื่อน 45 วิ', 1],
    ['prank_14', 'prank', 'กับดักหนูซ่อนแอบ', '🪤', 45, 0, 0, 'prank', 14, 0, false, true, 'วางกับดักในสวนเพื่อน เพื่อนเก็บผักจะติดสตั๊น 5 วิ', 2],
    ['prank_15', 'prank', 'การ์ดสลับตำแหน่งแปลง', '🔀', 50, 0, 0, 'prank', 15, 0, false, true, 'สลับต้นพืชในแปลงผักเพื่อนมั่วไปหมด', 3],
    ['prank_16', 'prank', 'ปืนลำแสงแช่แข็ง', '🧊', 60, 0, 0, 'prank', 16, 0, false, true, 'แช่แข็งแปลงผักเพื่อน 1 ช่อง หยุดการเติบโต', 4],
    ['prank_17', 'prank', 'หมายเรียกเก็บภาษีฟาร์ม', '💸', 75, 0, 0, 'prank', 17, 0, false, true, 'หักเหรียญเพื่อน 5% (สูงสุด 50 🪙) โอนเข้ากระเป๋าเรา', 5],
    ['prank_18', 'prank', 'โทรโข่งไก่ขันลั่นเกาะ', '📢', 30, 0, 0, 'prank', 18, 0, false, true, 'ส่งเสียงไก่ขันดังลั่นพร้อมเขย่ากล้องเกาะเพื่อน 5 วิ', 1],
    ['prank_19', 'prank', 'ปุ๋ยปลอมย้อมแมว', '🧪', 40, 0, 0, 'prank', 19, 0, false, true, 'วางยาทำให้พืชในแปลงเพื่อนโตช้าลง 20%', 2],
    ['prank_20', 'prank', 'พายุหมุนจิ๋ว', '🌪️', 45, 0, 0, 'prank', 20, 0, false, true, 'พัดความชุ่มชื้นในแปลงผักเพื่อนให้แห้งหมด', 2],

    // 7. ไอเทมป้องกันการแกล้ง (defense)
    ['def_shield_1', 'defense', 'โล่ไม้ป้องกัน x1', '🛡️', 40, 0, 0, 'shield', 1, 0, false, true, 'ป้องกันการแกล้งหรือการขโมยผักได้ 1 ครั้ง', 1],
    ['def_shield_3', 'defense', 'โล่เหล็กป้องกัน x3', '🔰', 110, 0, 0, 'shield', 3, 0, false, true, 'ป้องกันการแกล้งหรือการขโมยผักได้ 3 ครั้ง', 2],
    ['def_dome_5', 'defense', 'โดมบาเรียคริสตัล x5', '🔮', 180, 0, 0, 'shield', 5, 0, false, true, 'สร้างโดมแสงคลุมเกาะ ป้องกันได้ 5 ครั้ง', 4],
    ['def_reflect_1', 'defense', 'เกราะสะท้อนกระจกเงา x1', '🪞', 150, 0, 0, 'reflect', 1, 0, false, true, 'ป้องกันและสะท้อนการแกล้งกลับไปยังผู้แกล้ง 1 ครั้ง', 3],
    ['def_reflect_3', 'defense', 'เกราะสะท้อนมหาเวทย์ x3', '✨', 400, 0, 0, 'reflect', 3, 0, false, true, 'ป้องกันและสะท้อนการแกล้งกลับคืนได้ถึง 3 ครั้ง', 6]
  ];
}

function getDefaultPlots_() {
  return Array.from({ length: 20 }, (_, i) => ({
    id: i, crop: null, progress: 0, ready: false, hasWeed: false,
    mulched: false, soilBad: false, hardSoil: 0, frozen: false, dead: false,
    fertSpeed: 0, yieldMult: 1, isGold: false, bugDamage: false, stolen: false
  }));
}

function getDefaultStats_() {
  return {
    quizCorrect: 0, quizStreak: 0, helpWater: 0, helpWeed: 0,
    stealCount: 0, prankCount: 0, defenseCount: 0, eggHatched: 0,
    hasDragon: false, couponTitle: false
  };
}

function hashPassword_(password, salt) {
  const raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, password + ':' + salt);
  return raw.map(b => ('0' + (b & 0xFF).toString(16)).slice(-2)).join('');
}

function getAdminCreds_(db) {
  if (!db.admin) return null;
  const id = String(db.admin.getRange('A2').getValue()).trim().toLowerCase();
  const pw = String(db.admin.getRange('B2').getValue()).trim();
  return id ? { id, pw } : null;
}

function isValidAdminToken_(token) {
  if (!token) return false;
  const saved = PropertiesService.getScriptProperties().getProperty('ADMIN_SESSION_TOKEN');
  return saved && saved === token;
}

function getShopItemsList_(db) {
  const rows = db.shop.getDataRange().getValues();
  const list = [];
  for (let i = 1; i < rows.length; i++) {
    if (!rows[i][0]) continue;
    list.push({
      id: String(rows[i][0]),
      category: String(rows[i][1] || 'seed'),
      name: String(rows[i][2] || ''),
      icon: String(rows[i][3] || '📦'),
      buyPrice: Number(rows[i][4]) || 0,
      sellPrice: Number(rows[i][5]) || 0,
      growSec: Number(rows[i][6]) || 0,
      effectType: String(rows[i][7] || 'custom'),
      effectVal: Number(rows[i][8]) || 0,
      riskVal: Number(rows[i][9]) || 0,
      permanent: Boolean(rows[i][10]),
      active: rows[i][11] !== false && String(rows[i][11]).toUpperCase() !== 'FALSE',
      desc: String(rows[i][12] || ''),
      minLevel: Math.max(1, Number(rows[i][13]) || 1)
    });
  }
  return list;
}

// ============================================================================
// 2. ระบบสถานะออนไลน์ (CacheService ความเร็วสูง ไม่กินโควต้า Sheet)
// ============================================================================
function updateOnlinePresence_(userInfo) {
  try {
    const cache = CacheService.getScriptCache();
    const raw = cache.get('PK_ONLINE_MAP');
    const map = raw ? JSON.parse(raw) : {};
    const now = Date.now();
    // ล้างคนที่ไม่อัปเดตเกิน 20 วินาที
    Object.keys(map).forEach(k => {
      if (now - map[k].ts > 20000) delete map[k];
    });
    if (userInfo && userInfo.userId) {
      map[userInfo.userId] = {
        userId: String(userInfo.userId),
        displayName: String(userInfo.displayName || 'เกษตรกร'),
        activeTitle: String(userInfo.activeTitle || '🌱 เกษตรกรมือใหม่'),
        level: Number(userInfo.level) || 1,
        role: String(userInfo.role || 'STUDENT'),
        ts: now
      };
    }
    cache.put('PK_ONLINE_MAP', JSON.stringify(map), 60);
    return Object.values(map);
  } catch (e) {
    return [];
  }
}

function getOnlineUsersList_() {
  try {
    const cache = CacheService.getScriptCache();
    const raw = cache.get('PK_ONLINE_MAP');
    if (!raw) return [];
    const map = JSON.parse(raw);
    const now = Date.now();
    return Object.values(map).filter(u => (now - u.ts) <= 20000);
  } catch (e) {
    return [];
  }
}

function logoutUser(token) {
  try {
    const db = getDb_();
    let uid = '';
    if (isValidAdminToken_(token)) {
      uid = 'ADMIN';
    } else {
      const found = getUserRowByToken_(db, token);
      if (found) uid = String(found.row[0]);
    }
    if (uid) {
      const cache = CacheService.getScriptCache();
      const raw = cache.get('PK_ONLINE_MAP');
      if (raw) {
        const map = JSON.parse(raw);
        delete map[uid];
        cache.put('PK_ONLINE_MAP', JSON.stringify(map), 60);
      }
    }
  } catch (e) { }
  return { success: true };
}

// ============================================================================
// 3. ระบบสมาชิก ล็อกอิน ลืมรหัสผ่าน (PIN 4 หลัก)
// ============================================================================
function registerUser(username, displayName, password) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) {
    return { success: false, message: 'ระบบกำลังทำงาน กรุณาลองอีกครั้ง' };
  }

  try {
    const db = getDb_();
    const cleanUser = String(username || '').trim().toLowerCase();
    const cleanName = String(displayName || '').trim();
    const cleanPass = String(password || '');

    if (!/^[a-z0-9_]{3,20}$/.test(cleanUser)) {
      return { success: false, message: 'ชื่อผู้ใช้ต้องเป็นภาษาอังกฤษหรือตัวเลข 3-20 ตัวอักษร (ห้ามเว้นวรรค)' };
    }
    if (cleanName.length < 2 || cleanName.length > 25) {
      return { success: false, message: 'ชื่อที่แสดงในเกมต้องมีความยาว 2-25 ตัวอักษร' };
    }
    if (cleanPass.length < 4) {
      return { success: false, message: 'รหัสผ่านต้องมีอย่างน้อย 4 ตัวอักษร' };
    }

    const adminCreds = getAdminCreds_(db);
    if (adminCreds && cleanUser === adminCreds.id) {
      return { success: false, message: 'ไม่สามารถใช้ชื่อผู้ใช้นี้ได้' };
    }

    const usersData = db.users.getDataRange().getValues();
    for (let i = 1; i < usersData.length; i++) {
      if (String(usersData[i][1]).toLowerCase() === cleanUser) {
        return { success: false, message: 'ชื่อผู้ใช้นี้มีคนใช้แล้ว กรุณาเปลี่ยนชื่ออื่น' };
      }
    }

    const userId = 'U_' + Utilities.getUuid().slice(0, 8);
    const salt = Utilities.getUuid().slice(0, 12);
    const hash = hashPassword_(cleanPass, salt);
    const token = Utilities.getUuid();
    const now = new Date();
    const stats = getDefaultStats_();

    db.users.appendRow([userId, cleanUser, cleanName, hash, salt, token, '🌱 เกษตรกรมือใหม่', '', JSON.stringify(stats), now]);

    const defaultInv = {};
    const defaultPlots = getDefaultPlots_();
    const defaultItems = {};
    const defaultPets = [];
    const defaultShields = { shield: 0, reflect: 0 };
    const defaultEffects = {};

    db.game.appendRow([
      userId, 100, 6, 1,
      JSON.stringify(defaultInv),
      JSON.stringify(defaultPlots),
      JSON.stringify(defaultItems),
      JSON.stringify(defaultPets),
      '',
      JSON.stringify(defaultShields),
      JSON.stringify(defaultEffects),
      now, 1, 0,
      '{}', '{}', 0
    ]);

    const onlineUsers = updateOnlinePresence_({
      userId, displayName: cleanName, activeTitle: '🌱 เกษตรกรมือใหม่', level: 1, role: 'STUDENT'
    });

    return {
      success: true,
      token: token,
      role: 'STUDENT',
      user: {
        userId, username: cleanUser, displayName: cleanName,
        activeTitle: '🌱 เกษตรกรมือใหม่', customTitle: '', stats: stats
      },
      gameData: {
        coins: 100, unlockedPlots: 6, houseLevel: 1, level: 1, xp: 0,
        inventory: defaultInv, plots: defaultPlots, items: defaultItems,
        pets: defaultPets, activePet: '', shields: defaultShields, activeEffects: defaultEffects,
        petStars: {}, petLevels: {}, prestigeDecor: 0
      },
      shopItems: getShopItemsList_(db),
      logs: [],
      chatMessages: getRecentChatMessages_(db),
      onlineUsers: onlineUsers
    };
  } finally {
    lock.releaseLock();
  }
}

function loginUser(username, password) {
  const db = getDb_();
  const cleanUser = String(username || '').trim().toLowerCase();
  const cleanPass = String(password || '').trim();

  // 1. ตรวจสอบแอดมินจาก AdminID!A2:B2
  const adminCreds = getAdminCreds_(db);
  if (adminCreds && cleanUser === adminCreds.id && cleanPass === adminCreds.pw) {
    const adminToken = 'ADM_' + Utilities.getUuid();
    PropertiesService.getScriptProperties().setProperty('ADMIN_SESSION_TOKEN', adminToken);
    const onlineUsers = updateOnlinePresence_({
      userId: 'ADMIN', displayName: 'คุณครู (Admin)', activeTitle: '⚙️ ผู้ดูแลระบบ', level: 99, role: 'ADMIN'
    });
    return {
      success: true,
      token: adminToken,
      role: 'ADMIN',
      user: {
        userId: 'ADMIN', username: cleanUser, displayName: 'คุณครู (Admin)',
        activeTitle: '⚙️ ผู้ดูแลระบบ', customTitle: '⚙️ ผู้ดูแลระบบ', stats: getDefaultStats_()
      },
      gameData: {
        coins: 99999, unlockedPlots: 12, houseLevel: 3, level: 99, xp: 0,
        inventory: {}, plots: getDefaultPlots_(), items: {},
        pets: ['chicken', 'rabbit', 'dog', 'dragon'], activePet: 'dragon',
        shields: { shield: 5, reflect: 3 }, activeEffects: {}
      },
      shopItems: getShopItemsList_(db),
      logs: [],
      chatMessages: getRecentChatMessages_(db),
      onlineUsers: onlineUsers
    };
  }

  // 2. ตรวจสอบรหัสชั่วคราว 4 หลัก
  const resetRows = db.resets.getDataRange().getValues();
  for (let i = 1; i < resetRows.length; i++) {
    if (String(resetRows[i][0]).toLowerCase() === cleanUser &&
      String(resetRows[i][1]) === 'APPROVED' &&
      String(resetRows[i][2]).trim() === cleanPass) {
      return {
        success: true,
        requirePasswordReset: true,
        username: cleanUser,
        pin: cleanPass
      };
    }
  }

  // 3. ตรวจสอบนักเรียน
  const usersData = db.users.getDataRange().getValues();
  for (let i = 1; i < usersData.length; i++) {
    if (String(usersData[i][1]).toLowerCase() === cleanUser) {
      if (hashPassword_(cleanPass, usersData[i][4]) === usersData[i][3]) {
        const token = Utilities.getUuid();
        db.users.getRange(i + 1, 6).setValue(token);
        const userId = String(usersData[i][0]);
        const gameData = loadGameDataByUserId_(db, userId);
        const stats = Object.assign(getDefaultStats_(), JSON.parse(usersData[i][8] || '{}'));
        const activeTitle = String(usersData[i][6] || '🌱 เกษตรกรมือใหม่');
        const displayName = String(usersData[i][2]);
        const onlineUsers = updateOnlinePresence_({
          userId, displayName, activeTitle, level: gameData.level, role: 'STUDENT'
        });
        return {
          success: true,
          token: token,
          role: 'STUDENT',
          user: {
            userId: userId,
            username: cleanUser,
            displayName: displayName,
            activeTitle: activeTitle,
            customTitle: String(usersData[i][7] || ''),
            stats: stats
          },
          gameData: gameData,
          shopItems: getShopItemsList_(db),
          logs: getRecentLogsForUser_(db, userId),
          chatMessages: getRecentChatMessages_(db),
          onlineUsers: onlineUsers
        };
      }
      return { success: false, message: 'รหัสผ่านไม่ถูกต้อง' };
    }
  }
  return { success: false, message: 'ไม่พบชื่อผู้ใช้นี้ในระบบ' };
}

function verifySession(token) {
  if (!token) return { success: false };
  const db = getDb_();

  if (isValidAdminToken_(token)) {
    const onlineUsers = updateOnlinePresence_({
      userId: 'ADMIN', displayName: 'คุณครู (Admin)', activeTitle: '⚙️ ผู้ดูแลระบบ', level: 99, role: 'ADMIN'
    });
    return {
      success: true,
      token: token,
      role: 'ADMIN',
      user: {
        userId: 'ADMIN', username: 'admin', displayName: 'คุณครู (Admin)',
        activeTitle: '⚙️ ผู้ดูแลระบบ', customTitle: '⚙️ ผู้ดูแลระบบ', stats: getDefaultStats_()
      },
      gameData: {
        coins: 99999, unlockedPlots: 12, houseLevel: 3, level: 99, xp: 0,
        inventory: {}, plots: getDefaultPlots_(), items: {},
        pets: ['chicken', 'rabbit', 'dog', 'dragon'], activePet: 'dragon',
        shields: { shield: 5, reflect: 3 }, activeEffects: {}
      },
      shopItems: getShopItemsList_(db),
      logs: [],
      chatMessages: getRecentChatMessages_(db),
      onlineUsers: onlineUsers
    };
  }

  const usersData = db.users.getDataRange().getValues();
  for (let i = 1; i < usersData.length; i++) {
    if (usersData[i][5] === token) {
      const userId = String(usersData[i][0]);
      const gameData = loadGameDataByUserId_(db, userId);
      const stats = Object.assign(getDefaultStats_(), JSON.parse(usersData[i][8] || '{}'));
      const activeTitle = String(usersData[i][6] || '🌱 เกษตรกรมือใหม่');
      const displayName = String(usersData[i][2]);
      const onlineUsers = updateOnlinePresence_({
        userId, displayName, activeTitle, level: gameData.level, role: 'STUDENT'
      });
      return {
        success: true,
        token: token,
        role: 'STUDENT',
        user: {
          userId: userId,
          username: String(usersData[i][1]),
          displayName: displayName,
          activeTitle: activeTitle,
          customTitle: String(usersData[i][7] || ''),
          stats: stats
        },
        gameData: gameData,
        shopItems: getShopItemsList_(db),
        logs: getRecentLogsForUser_(db, userId),
        chatMessages: getRecentChatMessages_(db),
        onlineUsers: onlineUsers
      };
    }
  }
  return { success: false };
}

function requestPasswordReset(username) {
  const db = getDb_();
  const cleanUser = String(username || '').trim().toLowerCase();
  if (!cleanUser) return { success: false, message: 'กรุณากรอกชื่อผู้ใช้' };

  const usersData = db.users.getDataRange().getValues();
  let exists = false;
  for (let i = 1; i < usersData.length; i++) {
    if (String(usersData[i][1]).toLowerCase() === cleanUser) { exists = true; break; }
  }
  if (!exists) return { success: false, message: 'ไม่พบชื่อผู้ใช้นี้ในระบบ' };

  const resetRows = db.resets.getDataRange().getValues();
  for (let i = 1; i < resetRows.length; i++) {
    if (String(resetRows[i][0]).toLowerCase() === cleanUser) {
      db.resets.getRange(i + 1, 2, 1, 3).setValues([['PENDING', '', new Date()]]);
      return { success: true, message: 'ส่งคำขอถึงคุณครูเรียบร้อยแล้ว กรุณารอรับรหัส 4 หลักจากคุณครู' };
    }
  }
  db.resets.appendRow([cleanUser, 'PENDING', '', new Date()]);
  return { success: true, message: 'ส่งคำขอถึงคุณครูเรียบร้อยแล้ว กรุณารอรับรหัส 4 หลักจากคุณครู' };
}

function completePasswordReset(username, pin, newPassword) {
  const db = getDb_();
  const cleanUser = String(username || '').trim().toLowerCase();
  const cleanPass = String(newPassword || '');
  if (cleanPass.length < 4) return { success: false, message: 'รหัสผ่านใหม่ต้องมีอย่างน้อย 4 ตัวอักษร' };

  const resetRows = db.resets.getDataRange().getValues();
  let resetRowIndex = -1;
  for (let i = 1; i < resetRows.length; i++) {
    if (String(resetRows[i][0]).toLowerCase() === cleanUser &&
      String(resetRows[i][1]) === 'APPROVED' &&
      String(resetRows[i][2]).trim() === String(pin).trim()) {
      resetRowIndex = i + 1;
      break;
    }
  }
  if (resetRowIndex === -1) return { success: false, message: 'รหัสชั่วคราวไม่ถูกต้องหรือหมดอายุ' };

  const usersData = db.users.getDataRange().getValues();
  for (let i = 1; i < usersData.length; i++) {
    if (String(usersData[i][1]).toLowerCase() === cleanUser) {
      const newSalt = Utilities.getUuid().slice(0, 12);
      const newHash = hashPassword_(cleanPass, newSalt);
      db.users.getRange(i + 1, 4, 1, 2).setValues([[newHash, newSalt]]);
      db.resets.deleteRow(resetRowIndex);
      return loginUser(cleanUser, cleanPass);
    }
  }
  return { success: false, message: 'ไม่พบบัญชีผู้ใช้' };
}

// ============================================================================
// 4. โหลด / บันทึกข้อมูลฟาร์ม & ฉายา & เลเวล
// ============================================================================
function loadGameDataByUserId_(db, userId) {
  const safeParse = (val, fallback) => {
    try {
      if (val === undefined || val === null || val === '') return fallback;
      return typeof val === 'string' ? JSON.parse(val) : val;
    } catch (e) {
      return fallback;
    }
  };

  const rows = db.game.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(userId)) {
      const plots = safeParse(rows[i][5], getDefaultPlots_());
      const items = safeParse(rows[i][6], {});
      const activePet = String(rows[i][8] || '');
      const updatedRaw = rows[i][11];

      const updatedMs = updatedRaw instanceof Date ? updatedRaw.getTime() : new Date(updatedRaw).getTime();
      const elapsedSec = (!isNaN(updatedMs) && updatedMs > 0) ? Math.max(0, (Date.now() - updatedMs) / 1000) : 0;

      let offlineGrownCount = 0;
      let hasGrowingCrop = false;

      if (elapsedSec > 0 && Array.isArray(plots)) {
        const growMap = {};
        getShopItemsList_(db).forEach(it => {
          if (it.category === 'seed') growMap[it.id] = it.growSec || 8;
        });

        let baseMult = 1.0;
        if ((items['tool_watercan'] || 0) > 0) baseMult += 0.25;
        if ((items['tool_sprinkler'] || 0) > 0) baseMult += 0.4;
        const activePetList = activePet.split(',').filter(Boolean);
        if (activePetList.includes('chicken')) baseMult += 0.1;
        if (activePetList.includes('rabbit')) baseMult += 0.15;
        if (activePetList.includes('dragon')) baseMult += 0.3;

        plots.forEach(p => {
          if (p && p.crop && !p.ready && !p.dead && !p.frozen) {
            hasGrowingCrop = true;
            const growSec = growMap[p.crop] || 8;
            let plotMult = baseMult;
            if (p.hasWeed) plotMult *= 0.6;
            if (p.soilBad) plotMult *= 0.7;

            p.progress = (Number(p.progress) || 0) + (elapsedSec * plotMult);
            if (p.progress >= growSec) {
              p.progress = growSec;
              p.ready = true;
              offlineGrownCount++;
            }
          }
        });

        if (hasGrowingCrop && elapsedSec > 2) {
          db.game.getRange(i + 1, 6).setValue(JSON.stringify(plots));
          db.game.getRange(i + 1, 12).setValue(new Date());
        }
      }

      return {
        coins: Number(rows[i][1]) || 0,
        unlockedPlots: Number(rows[i][2]) || 6,
        houseLevel: Number(rows[i][3]) || 1,
        inventory: safeParse(rows[i][4], {}),
        plots: plots,
        items: items,
        pets: safeParse(rows[i][7], []),
        activePet: activePet,
        shields: safeParse(rows[i][9], { shield: 0, reflect: 0 }),
        activeEffects: safeParse(rows[i][10], {}),
        level: Math.max(1, Number(rows[i][12]) || 1),
        xp: Math.max(0, Number(rows[i][13]) || 0),
        petStars: safeParse(rows[i][14], {}),
        petLevels: safeParse(rows[i][15], {}),
        prestigeDecor: Number(rows[i][16]) || 0,
        offlineGrownCount: offlineGrownCount
      };
    }
  }
  return {
    coins: 100, unlockedPlots: 6, houseLevel: 1, level: 1, xp: 0,
    inventory: {}, plots: getDefaultPlots_(), items: {},
    pets: [], activePet: '', shields: { shield: 0, reflect: 0 }, activeEffects: {},
    petStars: {}, petLevels: {}, prestigeDecor: 0,
    offlineGrownCount: 0
  };
}

function getUserRowByToken_(db, token) {
  const usersData = db.users.getDataRange().getValues();
  for (let i = 1; i < usersData.length; i++) {
    if (usersData[i][5] === token) {
      return { rowIdx: i + 1, row: usersData[i] };
    }
  }
  return null;
}

function saveGameData(token, stateJson, statsJson) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) {
    return { success: false, message: 'กำลังบันทึกข้อมูล ลองอีกครั้ง' };
  }

  try {
    const db = getDb_();
    if (isValidAdminToken_(token)) {
      return { success: true, shopItems: getShopItemsList_(db) };
    }

    const found = getUserRowByToken_(db, token);
    if (!found) return { success: false, message: 'เซสชันหมดอายุ' };

    const userId = String(found.row[0]);
    const g = typeof stateJson === 'string' ? JSON.parse(stateJson) : stateJson;

    if (statsJson) {
      db.users.getRange(found.rowIdx, 9).setValue(typeof statsJson === 'string' ? statsJson : JSON.stringify(statsJson));
    }

    const rows = db.game.getDataRange().getValues();
    const vals = [
      Number(g.coins) || 0,
      Number(g.unlockedPlots) || 6,
      Number(g.houseLevel) || 1,
      JSON.stringify(g.inventory || {}),
      JSON.stringify(g.plots || getDefaultPlots_()),
      JSON.stringify(g.items || {}),
      JSON.stringify(g.pets || []),
      String(g.activePet || ''),
      JSON.stringify(g.shields || { shield: 0, reflect: 0 }),
      JSON.stringify(g.activeEffects || {}),
      new Date(),
      Math.max(1, Number(g.level) || 1),
      Math.max(0, Number(g.xp) || 0),
      JSON.stringify(g.petStars || {}),
      JSON.stringify(g.petLevels || {}),
      Number(g.prestigeDecor) || 0
    ];

    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === userId) {
        db.game.getRange(i + 1, 2, 1, 16).setValues([vals]);
        return {
          success: true,
          customTitle: String(found.row[7] || ''),
          shopItems: getShopItemsList_(db),
          logs: getRecentLogsForUser_(db, userId)
        };
      }
    }

    db.game.appendRow([userId].concat(vals));
    return { success: true, shopItems: getShopItemsList_(db), logs: [] };
  } finally {
    lock.releaseLock();
  }
}

function equipTitle(token, titleText) {
  const db = getDb_();
  if (isValidAdminToken_(token)) return { success: true };
  const found = getUserRowByToken_(db, token);
  if (!found) return { success: false };
  db.users.getRange(found.rowIdx, 7).setValue(String(titleText || '🌱 เกษตรกรมือใหม่'));
  return { success: true };
}

// ============================================================================
// 5. ระบบแชทส่วนกลาง + ซิงค์สถานะออนไลน์ + แจ้งเตือนเหตุการณ์ฟาร์ม
// ============================================================================
function getRecentChatMessages_(db) {
  const rows = db.chat.getDataRange().getValues();
  const list = [];
  const start = Math.max(1, rows.length - 50);
  for (let i = start; i < rows.length; i++) {
    if (!rows[i][0]) continue;
    const ts = rows[i][1] instanceof Date ? rows[i][1] : new Date(rows[i][1]);
    list.push({
      msgId: String(rows[i][0]),
      time: Utilities.formatDate(ts, 'Asia/Bangkok', 'HH:mm'),
      userId: String(rows[i][2]),
      displayName: String(rows[i][3]),
      activeTitle: String(rows[i][4]),
      level: Number(rows[i][5]) || 1,
      role: String(rows[i][6] || 'STUDENT'),
      message: String(rows[i][7] || '')
    });
  }
  return list;
}

function sendChatMessage(token, textInput) {
  const db = getDb_();
  const cleanMsg = String(textInput || '').replace(/<[^>]*>/g, '').trim().slice(0, 140);
  if (!cleanMsg) return { success: false, message: 'กรุณาพิมพ์ข้อความ' };

  let userInfo = null;
  if (isValidAdminToken_(token)) {
    userInfo = {
      userId: 'ADMIN',
      displayName: 'คุณครู (Admin)',
      activeTitle: '⚙️ ผู้ดูแลระบบ',
      level: 99,
      role: 'ADMIN'
    };
  } else {
    const found = getUserRowByToken_(db, token);
    if (!found) return { success: false, message: 'เซสชันหมดอายุ' };
    const uid = String(found.row[0]);
    const g = loadGameDataByUserId_(db, uid);
    userInfo = {
      userId: uid,
      displayName: String(found.row[2]),
      activeTitle: String(found.row[6] || '🌱 เกษตรกรมือใหม่'),
      level: g.level,
      role: 'STUDENT'
    };
  }

  // Rate limit: 1 ข้อความต่อ 1.5 วินาทีต่อคน
  const cache = CacheService.getScriptCache();
  const rlKey = 'CHAT_RL_' + userInfo.userId;
  if (cache.get(rlKey)) {
    return { success: false, message: 'พิมพ์เร็วเกินไป รอสักครู่...' };
  }
  cache.put(rlKey, '1', 2);

  const now = new Date();
  const msgId = 'M_' + now.getTime() + '_' + Math.floor(Math.random() * 1000);
  db.chat.appendRow([
    msgId, now, userInfo.userId, userInfo.displayName,
    userInfo.activeTitle, userInfo.level, userInfo.role, cleanMsg
  ]);

  // ตัดแถวเก่าถ้าเกิน 120 แถว เพื่อรักษาความเร็วชีต
  const lastRow = db.chat.getLastRow();
  if (lastRow > 120) {
    db.chat.deleteRows(2, lastRow - 60);
  }
  const onlineUsers = updateOnlinePresence_(userInfo);
  const latestMessages = getRecentChatMessages_(db);
  try {
    cache.put('SYNC_CHAT_MESSAGES', JSON.stringify(latestMessages), 15);
  } catch (e) { }

  return {
    success: true,
    chatMessages: latestMessages,
    onlineUsers: onlineUsers
  };
}

function syncChatAndPresence(token, clientLevel, isClientDirty) {
  const cache = CacheService.getScriptCache();
  let db = null;
  const ensureDb = () => {
    if (!db) db = getDb_();
    return db;
  };

  let userInfo = null;
  let freshGameData = null;
  let logs = [];

  if (isValidAdminToken_(token)) {
    userInfo = {
      userId: 'ADMIN',
      displayName: 'คุณครู (Admin)',
      activeTitle: '⚙️ ผู้ดูแลระบบ',
      level: 99,
      role: 'ADMIN'
    };
  } else if (token) {
    // 1. แคชข้อมูลบัญชีผู้ใช้จาก Token นาน 60 วินาที (ลดการอ่านชีต Users)
    const userCacheKey = 'SYNC_USER_' + String(token).trim();
    let cachedUser = null;
    try {
      const rawUser = cache.get(userCacheKey);
      if (rawUser) cachedUser = JSON.parse(rawUser);
    } catch (e) { }

    if (!cachedUser) {
      const found = getUserRowByToken_(ensureDb(), token);
      if (found) {
        cachedUser = {
          userId: String(found.row[0]),
          displayName: String(found.row[2]),
          activeTitle: String(found.row[6] || '🌱 เกษตรกรมือใหม่'),
          role: 'STUDENT'
        };
        try {
          cache.put(userCacheKey, JSON.stringify(cachedUser), 60);
        } catch (e) { }
      }
    }

    if (cachedUser) {
      const uid = cachedUser.userId;

      // 2. แคชประวัติเพื่อนมาช่วย (FarmLogs) นาน 15 วินาที
      const logsCacheKey = 'SYNC_LOGS_' + uid;
      let cachedLogs = null;
      try {
        const rawLogs = cache.get(logsCacheKey);
        if (rawLogs) cachedLogs = JSON.parse(rawLogs);
      } catch (e) { }

      if (cachedLogs !== null) {
        logs = cachedLogs;
      } else {
        logs = getRecentLogsForUser_(ensureDb(), uid);
        try {
          cache.put(logsCacheKey, JSON.stringify(logs), 15);
        } catch (e) { }
      }

      // 3. โหลดข้อมูลฟาร์มเฉพาะตอนที่เครื่องผู้เล่นไม่ได้กำลังเล่นค้างเซฟ และแคชไว้ 15 วินาที
      if (!isClientDirty) {
        const farmCacheKey = 'SYNC_FARM_' + uid;
        let cachedFarm = null;
        try {
          const rawFarm = cache.get(farmCacheKey);
          if (rawFarm) cachedFarm = JSON.parse(rawFarm);
        } catch (e) { }

        if (cachedFarm) {
          freshGameData = cachedFarm;
        } else {
          freshGameData = loadGameDataByUserId_(ensureDb(), uid);
          try {
            cache.put(farmCacheKey, JSON.stringify(freshGameData), 15);
          } catch (e) { }
        }
      }

      userInfo = {
        userId: uid,
        displayName: cachedUser.displayName,
        activeTitle: cachedUser.activeTitle,
        level: Number(clientLevel) || (freshGameData ? freshGameData.level : 1),
        role: 'STUDENT'
      };
    }
  }

  const onlineUsers = updateOnlinePresence_(userInfo);

  // 4. แคชข้อความแชทส่วนกลางนาน 15 วินาที (ผู้เล่นทุกคนแชร์แคชก้อนเดียวกัน)
  const chatCacheKey = 'SYNC_CHAT_MESSAGES';
  let chatMessages = null;
  try {
    const rawChat = cache.get(chatCacheKey);
    if (rawChat) chatMessages = JSON.parse(rawChat);
  } catch (e) { }

  if (chatMessages === null) {
    chatMessages = getRecentChatMessages_(ensureDb());
    try {
      cache.put(chatCacheKey, JSON.stringify(chatMessages), 15);
    } catch (e) { }
  }

  return {
    success: true,
    chatMessages: chatMessages,
    onlineUsers: onlineUsers,
    logs: logs,
    serverGameData: (!isClientDirty && freshGameData) ? freshGameData : null
  };
}

// ============================================================================
// 6. ระบบเยี่ยมฟาร์มเพื่อน ช่วยเหลือ ขโมย และแกล้ง/สะท้อน
// ============================================================================
function getRecentLogsForUser_(db, userId) {
  const rows = db.logs.getDataRange().getValues();
  const res = [];
  for (let i = rows.length - 1; i >= 1 && res.length < 15; i--) {
    if (String(rows[i][1]) === String(userId) || String(rows[i][2]) === String(userId)) {
      const ts = rows[i][0] instanceof Date ? rows[i][0] : new Date(rows[i][0]);
      res.push({
        id: ts.getTime() + '_' + i,
        tsMs: ts.getTime(),
        time: Utilities.formatDate(ts, 'Asia/Bangkok', 'HH:mm'),
        targetUserId: String(rows[i][1]),
        actorName: String(rows[i][3]),
        actionType: String(rows[i][4]),
        message: String(rows[i][5]),
        payloadJson: String(rows[i][6] || '{}')
      });
    }
  }
  return res;
}

function getFriendList(token) {
  const db = getDb_();
  const users = db.users.getDataRange().getValues();
  const games = db.game.getDataRange().getValues();
  const onlineList = getOnlineUsersList_();
  const onlineSet = {};
  onlineList.forEach(u => { onlineSet[u.userId] = true; });

  const gMap = {};
  for (let i = 1; i < games.length; i++) {
    gMap[String(games[i][0])] = {
      coins: Number(games[i][1]) || 0,
      houseLevel: Number(games[i][3]) || 1,
      activePet: String(games[i][8] || ''),
      level: Math.max(1, Number(games[i][12]) || 1)
    };
  }
  const list = [];
  for (let i = 1; i < users.length; i++) {
    const uid = String(users[i][0]);
    const g = gMap[uid] || { coins: 0, houseLevel: 1, activePet: '', level: 1 };
    list.push({
      userId: uid,
      displayName: String(users[i][2]),
      activeTitle: String(users[i][6] || '🌱 เกษตรกรมือใหม่'),
      coins: g.coins,
      level: g.level,
      houseLevel: g.houseLevel,
      activePet: g.activePet,
      online: Boolean(onlineSet[uid])
    });
  }
  // เรียงคนออนไลน์ขึ้นก่อน ตามด้วยเหรียญ
  list.sort((a, b) => (Number(b.online) - Number(a.online)) || (b.coins - a.coins));
  return list;
}

function loadFriendFarm(targetUserId) {
  const db = getDb_();
  const users = db.users.getDataRange().getValues();
  for (let i = 1; i < users.length; i++) {
    if (String(users[i][0]) === String(targetUserId)) {
      const likesStore = getFarmLikesStore_();
      const likesInfo = likesStore.likes[String(targetUserId)] || {};
      return {
        success: true,
        friend: {
          userId: String(targetUserId),
          displayName: String(users[i][2]),
          activeTitle: String(users[i][6] || '🌱 เกษตรกรมือใหม่'),
          totalLikes: Number(likesInfo.totalLikes) || 0
        },
        gameData: loadGameDataByUserId_(db, targetUserId)
      };
    }
  }
  return { success: false, message: 'ไม่พบฟาร์มของเพื่อนคนนี้' };
}

function interactFriendFarm(token, targetUserId, actionType, payloadJson) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) {
    return { success: false, message: '⏳ ฟาร์มเพื่อนกำลังยุ่งอยู่ ลองใหม่อีกครั้งนะ!' };
  }

  try {
    const db = getDb_();
    let actorId = 'ADMIN', actorName = 'คุณครู (Admin)';
    if (!isValidAdminToken_(token)) {
      const found = getUserRowByToken_(db, token);
      if (!found) return { success: false, message: 'เซสชันหมดอายุ' };
      actorId = String(found.row[0]);
      actorName = String(found.row[2]);
    }

    if (actorId === targetUserId) return { success: false, message: 'ไม่สามารถทำกับฟาร์มตัวเองได้' };

    const targetData = loadGameDataByUserId_(db, targetUserId);
    const payload = payloadJson ? JSON.parse(payloadJson) : {};
    const now = new Date();

    let resultMsg = '';
    let coinDelta = 0;
    let stolenCrop = null;
    let reflectedPrankId = null;

    const saveTarget = () => {
      const rows = db.game.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]) === String(targetUserId)) {
          db.game.getRange(i + 1, 2, 1, 16).setValues([[
            targetData.coins, targetData.unlockedPlots, targetData.houseLevel,
            JSON.stringify(targetData.inventory), JSON.stringify(targetData.plots),
            JSON.stringify(targetData.items), JSON.stringify(targetData.pets),
            targetData.activePet, JSON.stringify(targetData.shields),
            JSON.stringify(targetData.activeEffects), now,
            targetData.level, targetData.xp,
            JSON.stringify(targetData.petStars || {}),
            JSON.stringify(targetData.petLevels || {}),
            Number(targetData.prestigeDecor) || 0
          ]]);
          break;
        }
      }
    };

    if (actionType === 'HELP_WATER') {
      targetData.waterLogs = targetData.waterLogs || {};
      const lastWater = Number(targetData.waterLogs[actorId]) || 0;
      const cooldownMs = 5 * 60 * 1000; // คูลดาวน์ 5 นาทีต่อเพื่อน 1 คน
      if (Date.now() - lastWater < cooldownMs) {
        const waitMin = Math.ceil((cooldownMs - (Date.now() - lastWater)) / 60000);
        return { success: false, message: `⏳ เพิ่งช่วยเพื่อนรดน้ำไป รออีก ${waitMin} นาทีค่อยช่วยใหม่นะ!` };
      }

      let watered = 0;
      targetData.plots.forEach(p => {
        if (p.crop && !p.ready && !p.dead) {
          p.progress += 2;
          watered++;
        }
      });
      if (watered === 0) {
        return { success: false, message: 'สวนเพื่อนไม่มีผักที่กำลังโตให้ช่วยรดน้ำ!' };
      }

      targetData.waterLogs[actorId] = Date.now();
      targetData.coins += 10;
      coinDelta = 10;
      resultMsg = `💧 ${actorName} แวะมาช่วยรดน้ำ ${watered} แปลง! (+10 🪙 ทั้งคู่)`;
      saveTarget();
      db.logs.appendRow([now, targetUserId, actorId, actorName, 'HELP', resultMsg, '{}']);
      return { success: true, message: resultMsg, coinDelta, friendData: targetData };
    }

    if (actionType === 'HELP_WEED') {
      let cleared = 0;
      targetData.plots.forEach(p => {
        if (p.hasWeed) { p.hasWeed = false; cleared++; }
      });
      if (cleared === 0) return { success: false, message: 'สวนเพื่อนไม่มีวัชพืชให้ถอนเลย!' };
      targetData.coins += 10;
      coinDelta = 10;
      resultMsg = `🌿 ${actorName} ช่วยถอนวัชพืช ${cleared} ต้น! (+10 🪙 ทั้งคู่)`;
      saveTarget();
      db.logs.appendRow([now, targetUserId, actorId, actorName, 'HELP', resultMsg, '{}']);
      return { success: true, message: resultMsg, coinDelta, friendData: targetData };
    }

    if (actionType === 'STEAL') {
      const plotIdx = Number(payload.plotId);
      const p = targetData.plots[plotIdx];
      const isRipe = Boolean(p && (p.ready || payload.isRipeClient));
      if (!p || !p.crop || !isRipe || p.dead) {
        return { success: false, message: 'แปลงนี้ยังไม่มีผลผลิตให้ขโมย!' };
      }
      if (p.stolen) {
        return { success: false, message: 'แปลงนี้ถูกขโมยไปแล้ว 1 ชิ้น (ขโมยซ้ำไม่ได้)' };
      }

      const targetHouseLv = Number(targetData.houseLevel) || 1;
      if (targetHouseLv >= 15 && Math.random() < 0.30) {
        resultMsg = '🏰 กำแพงปราสาทนิรภัยของเพื่อนป้องกันการขโมยไว้ได้!';
        db.logs.appendRow([now, targetUserId, actorId, actorName, 'BLOCK', `🏰 กำแพงปราสาทกันการขโมยของ ${actorName} ไว้ได้`, '{}']);
        return { success: false, blocked: true, message: resultMsg, friendData: targetData };
      }

      if (targetData.shields.reflect > 0) {
        targetData.shields.reflect -= 1;
        coinDelta = -20;
        targetData.coins += 20;
        resultMsg = '🪞 โดนเกราะสะท้อนของเพื่อน! เสียค่าทำขวัญ 20 🪙';
        saveTarget();
        db.logs.appendRow([now, targetUserId, actorId, actorName, 'BLOCK', `🪞 สะท้อนการขโมยของ ${actorName} (+20 🪙)`, '{}']);
        return { success: false, blocked: true, message: resultMsg, coinDelta, friendData: targetData };
      }
      if (targetData.shields.shield > 0) {
        targetData.shields.shield -= 1;
        resultMsg = '🛡️ เพื่อนมีโล่ป้องกัน! ขโมยไม่สำเร็จ';
        saveTarget();
        db.logs.appendRow([now, targetUserId, actorId, actorName, 'BLOCK', `🛡️ โล่ป้องกันการขโมยของ ${actorName} ไว้ได้`, '{}']);
        return { success: false, blocked: true, message: resultMsg, friendData: targetData };
      }

      const hasCloak = Boolean(payload.hasStealCloak);
      // ✅ ดึงรายชื่อสัตว์เลี้ยงทั้งหมดของเพื่อน (รองรับ 1-2 ตัว)
      const activePets = String(targetData.activePet || '').split(',').filter(Boolean);
      let guardChance = 0;
      if (activePets.includes('kitsune')) guardChance = 1.0;
      else if (activePets.includes('dragon')) guardChance = 0.95;
      else if (activePets.includes('dog')) guardChance = 0.75;
      if (hasCloak && guardChance < 1.0) guardChance = Math.max(0, guardChance - 0.25);

      if (guardChance > 0 && Math.random() < guardChance) {
        coinDelta = -15;
        targetData.coins += 15;
        resultMsg = '🐕 โดนสัตว์เลี้ยงเฝ้าสวนไล่กัด! เสียค่าทำขวัญ 15 🪙';
        saveTarget();
        db.logs.appendRow([now, targetUserId, actorId, actorName, 'GUARD', `🐕 สัตว์เลี้ยงไล่กัด ${actorName} ที่แอบมาขโมย (+15 🪙)`, '{}']);
        return { success: false, caughtByPet: true, message: resultMsg, coinDelta, friendData: targetData };
      }

      p.ready = true;
      p.stolen = true;
      stolenCrop = p.isGold ? (p.crop + '_gold') : p.crop;
      resultMsg = p.isGold ? '🌟 แอบขโมยผลผลิตทองสำเร็จ 1 ชิ้น!' : '🥷 แอบขโมยผลผลิตสำเร็จ 1 ชิ้น!';
      saveTarget();
      db.logs.appendRow([now, targetUserId, actorId, actorName, 'STEAL', `🥷 ${actorName} แอบขโมยผลผลิตไป 1 ชิ้น!`, '{}']);
      return { success: true, message: resultMsg, stolenCrop, friendData: targetData };
    }

    if (actionType === 'PRANK') {
      const prankId = String(payload.prankId);
      const prankName = String(payload.prankName || 'ไอเทมแกล้ง');
      targetData.shields = targetData.shields || { shield: 0, reflect: 0 };
      targetData.activeEffects = targetData.activeEffects || {};

      const targetHouseLv = Number(targetData.houseLevel) || 1;
      if (targetHouseLv >= 15 && Math.random() < 0.30) {
        resultMsg = `🏰 กำแพงปราสาทนิรภัยของเพื่อนป้องกัน "${prankName}" ไว้ได้!`;
        db.logs.appendRow([now, targetUserId, actorId, actorName, 'BLOCK', `🏰 กำแพงปราสาทกัน "${prankName}" จาก ${actorName} ไว้ได้`, '{}']);
        return { success: false, blocked: true, message: resultMsg, friendData: targetData };
      }

      if (targetData.shields.reflect > 0) {
        targetData.shields.reflect -= 1;
        reflectedPrankId = prankId;
        resultMsg = `🪞 เพื่อนใส่เกราะสะท้อน! "${prankName}" สะท้อนกลับมาโดนฟาร์มคุณเอง!`;
        saveTarget();
        db.logs.appendRow([now, targetUserId, actorId, actorName, 'REFLECT', `🪞 สะท้อน ${prankName} กลับใส่ ${actorName}!`, '{}']);
        return { success: false, reflected: true, reflectedPrankId, message: resultMsg, friendData: targetData };
      }

      if (targetData.shields.shield > 0) {
        targetData.shields.shield -= 1;
        resultMsg = `🛡️ เพื่อนกางโล่ป้องกันไว้! "${prankName}" ไร้ผล`;
        saveTarget();
        db.logs.appendRow([now, targetUserId, actorId, actorName, 'BLOCK', `🛡️ โล่ป้องกัน ${prankName} จาก ${actorName}`, '{}']);
        return { success: false, blocked: true, message: resultMsg, friendData: targetData };
      }

      if (prankId === 'prank_01') {
        let added = 0;
        for (let i = 0; i < targetData.unlockedPlots && added < 3; i++) {
          if (!targetData.plots[i].hasWeed) { targetData.plots[i].hasWeed = true; added++; }
        }
      } else if (prankId === 'prank_02') {
        targetData.plots.forEach(p => { if (p.crop) p.bugDamage = true; });
      } else if (prankId === 'prank_05') {
        targetData.plots.forEach(p => { p.isGold = false; });
      } else if (prankId === 'prank_09') {
        for (let i = 0; i < targetData.unlockedPlots; i++) {
          if (i < 3) targetData.plots[i].hardSoil = 3;
        }
      } else if (prankId === 'prank_15') {
        const unlocked = targetData.plots.slice(0, targetData.unlockedPlots);
        for (let i = unlocked.length - 1; i > 0; i--) {
          const j = Math.floor(Math.random() * (i + 1));
          const tmp = unlocked[i]; unlocked[i] = unlocked[j]; unlocked[j] = tmp;
        }
        for (let i = 0; i < unlocked.length; i++) {
          unlocked[i].id = i;
          targetData.plots[i] = unlocked[i];
        }
      } else if (prankId === 'prank_16') {
        for (let i = 0; i < targetData.unlockedPlots; i++) {
          if (targetData.plots[i].crop && !targetData.plots[i].ready) {
            targetData.plots[i].frozen = true; break;
          }
        }
      } else if (prankId === 'prank_17') {
        const tax = Math.min(50, Math.floor(targetData.coins * 0.05));
        targetData.coins = Math.max(0, targetData.coins - tax);
        coinDelta = tax;
      } else if (prankId === 'prank_19') {
        targetData.plots.forEach(p => { if (p.crop) p.soilBad = true; });
      } else {
        targetData.activeEffects[prankId] = Date.now() + 60000;
      }

      resultMsg = `🃏 ใช้ "${prankName}" แกล้งเพื่อนสำเร็จ!`;
      saveTarget();
      db.logs.appendRow([now, targetUserId, actorId, actorName, 'PRANK', `🃏 ${actorName} ใช้ "${prankName}" ใส่ฟาร์มของคุณ!`, JSON.stringify({ prankId })]);
      return { success: true, message: resultMsg, coinDelta, friendData: targetData };
    }

    return { success: false, message: 'คำสั่งไม่ถูกต้อง' };
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// 7. ระบบคูปองรางวัล (Redeem + Admin Generator)
// ============================================================================
function redeemCoupon(token, codeInput) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) {
    return { success: false, message: 'ระบบกำลังตรวจสอบคูปอง ลองอีกครั้ง' };
  }

  try {
    const db = getDb_();
    const cleanCode = String(codeInput || '').trim().toUpperCase();
    if (!cleanCode) return { success: false, message: 'กรุณากรอกรหัสคูปอง' };

    let userId = 'ADMIN', userRowIdx = -1, stats = getDefaultStats_();
    if (!isValidAdminToken_(token)) {
      const found = getUserRowByToken_(db, token);
      if (!found) return { success: false, message: 'เซสชันหมดอายุ' };
      userId = String(found.row[0]);
      userRowIdx = found.rowIdx;
      stats = Object.assign(getDefaultStats_(), JSON.parse(found.row[8] || '{}'));
    }

    const rows = db.coupons.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]).trim().toUpperCase() === cleanCode) {
        const active = Boolean(rows[i][8]);
        if (!active) return { success: false, message: 'คูปองนี้ถูกปิดใช้งานแล้ว' };

        const maxTotal = Number(rows[i][4]) || 1;
        const maxPerUser = Number(rows[i][5]) || 1;
        const usedCount = Number(rows[i][6]) || 0;
        const usedBy = JSON.parse(rows[i][7] || '{}');

        if (usedCount >= maxTotal) {
          return { success: false, message: 'คูปองนี้ถูกใช้ครบจำนวนสิทธิ์แล้ว' };
        }
        if ((usedBy[userId] || 0) >= maxPerUser) {
          return { success: false, message: 'คุณใช้คูปองรหัสนี้ครบสิทธิ์แล้ว' };
        }

        usedBy[userId] = (usedBy[userId] || 0) + 1;
        db.coupons.getRange(i + 1, 7, 1, 2).setValues([[usedCount + 1, JSON.stringify(usedBy)]]);

        const rType = String(rows[i][1]);
        const rId = String(rows[i][2]);
        const rQty = Number(rows[i][3]) || 1;

        if (rType === 'TITLE' && userRowIdx !== -1) {
          stats.couponTitle = true;
          db.users.getRange(userRowIdx, 9).setValue(JSON.stringify(stats));
        }

        return {
          success: true,
          reward: { type: rType, id: rId, qty: rQty },
          message: 'แลกรับรางวัลคูปองสำเร็จ!'
        };
      }
    }
    return { success: false, message: 'ไม่พบรหัสคูปองนี้ในระบบ' };
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// 8. ระบบจัดอันดับ Top 100
// ============================================================================
function getLeaderboardTop100() {
  const db = getDb_();
  const users = db.users.getDataRange().getValues();
  const games = db.game.getDataRange().getValues();
  const onlineList = getOnlineUsersList_();
  const onlineSet = {};
  onlineList.forEach(u => { onlineSet[u.userId] = true; });

  const gameMap = {};
  for (let i = 1; i < games.length; i++) {
    gameMap[String(games[i][0])] = {
      coins: Number(games[i][1]) || 0,
      unlockedPlots: Number(games[i][2]) || 6,
      houseLevel: Number(games[i][3]) || 1,
      level: Math.max(1, Number(games[i][12]) || 1)
    };
  }

  const board = [];
  for (let i = 1; i < users.length; i++) {
    const uid = String(users[i][0]);
    const g = gameMap[uid] || { coins: 0, unlockedPlots: 6, houseLevel: 1, level: 1 };
    board.push({
      userId: uid,
      username: String(users[i][1]),
      displayName: String(users[i][2]),
      activeTitle: String(users[i][6] || '🌱 เกษตรกรมือใหม่'),
      coins: g.coins,
      level: g.level,
      houseLevel: g.houseLevel,
      unlockedPlots: g.unlockedPlots,
      online: Boolean(onlineSet[uid])
    });
  }
  board.sort((a, b) => b.coins - a.coins);
  return board.slice(0, 100);
}

// ============================================================================
// 9. ระบบแอดมิน (จัดการรหัส, ร้านค้า + เลเวลขั้นต่ำ, คูปอง, ฉายาพิเศษ)
// ============================================================================
function adminGetFullData(token) {
  if (!isValidAdminToken_(token)) return { success: false, message: 'ไม่มีสิทธิ์เข้าถึง' };
  const db = getDb_();

  const resetRows = db.resets.getDataRange().getValues();
  const requests = [];
  for (let i = 1; i < resetRows.length; i++) {
    if (!resetRows[i][0]) continue;
    requests.push({
      username: String(resetRows[i][0]),
      status: String(resetRows[i][1] || 'PENDING'),
      pin: String(resetRows[i][2] || '')
    });
  }

  const couponRows = db.coupons.getDataRange().getValues();
  const coupons = [];
  for (let i = couponRows.length - 1; i >= 1; i--) {
    if (!couponRows[i][0]) continue;
    coupons.push({
      code: String(couponRows[i][0]),
      rewardType: String(couponRows[i][1] || 'COINS'),
      rewardId: String(couponRows[i][2] || ''),
      rewardQty: Number(couponRows[i][3]) || 0,
      maxTotalUses: Number(couponRows[i][4]) || 1,
      maxPerUser: Number(couponRows[i][5]) || 1,
      usedCount: Number(couponRows[i][6]) || 0,
      active: Boolean(couponRows[i][8])
    });
  }

  const userRows = db.users.getDataRange().getValues();
  const students = [];
  for (let i = 1; i < userRows.length; i++) {
    if (!userRows[i][0]) continue;
    students.push({
      userId: String(userRows[i][0]),
      username: String(userRows[i][1]),
      displayName: String(userRows[i][2]),
      activeTitle: String(userRows[i][6] || ''),
      customTitle: String(userRows[i][7] || '')
    });
  }

  return {
    success: true,
    requests: requests,
    shopItems: getShopItemsList_(db),
    coupons: coupons,
    students: students
  };
}

function adminResetDefaultShop(token) {
  if (!isValidAdminToken_(token)) return { success: false };
  const db = getDb_();
  const headers = [
    'ItemId', 'Category', 'Name', 'Icon', 'BuyPrice', 'SellPrice',
    'GrowSec', 'EffectType', 'EffectVal', 'RiskVal', 'Permanent', 'Active', 'Desc', 'MinLevel'
  ];
  const rows = getDefaultShopRows_();
  db.shop.clear();
  db.shop.getRange(1, 1, 1, headers.length).setValues([headers]);
  db.shop.setFrozenRows(1);
  db.shop.getRange(2, 1, rows.length, headers.length).setValues(rows);
  return { success: true, shopItems: getShopItemsList_(db) };
}

function adminApproveReset(token, username) {
  if (!isValidAdminToken_(token)) return { success: false };
  const db = getDb_();
  const rows = db.resets.getDataRange().getValues();
  const pin = String(Math.floor(1000 + Math.random() * 9000));
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).toLowerCase() === String(username).toLowerCase()) {
      db.resets.getRange(i + 1, 2, 1, 2).setValues([['APPROVED', pin]]);
      return { success: true, pin: pin };
    }
  }
  return { success: false };
}

function adminDeleteReset(token, username) {
  if (!isValidAdminToken_(token)) return { success: false };
  const db = getDb_();
  const rows = db.resets.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).toLowerCase() === String(username).toLowerCase()) {
      db.resets.deleteRow(i + 1);
      return { success: true };
    }
  }
  return { success: false };
}

function adminSaveShopItem(token, item) {
  if (!isValidAdminToken_(token)) return { success: false };
  const db = getDb_();
  const rows = db.shop.getDataRange().getValues();
  const rowVals = [
    String(item.id),
    String(item.category),
    String(item.name),
    String(item.icon || '📦'),
    Number(item.buyPrice) || 0,
    Number(item.sellPrice) || 0,
    Number(item.growSec) || 0,
    String(item.effectType || 'custom'),
    Number(item.effectVal) || 0,
    Number(item.riskVal) || 0,
    Boolean(item.permanent),
    item.active !== false,
    String(item.desc || ''),
    Math.max(1, Number(item.minLevel) || 1)
  ];

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(item.id)) {
      db.shop.getRange(i + 1, 1, 1, rowVals.length).setValues([rowVals]);
      return { success: true, shopItems: getShopItemsList_(db) };
    }
  }
  db.shop.appendRow(rowVals);
  return { success: true, shopItems: getShopItemsList_(db) };
}

function adminDeleteShopItem(token, itemId) {
  if (!isValidAdminToken_(token)) return { success: false };
  const db = getDb_();
  const rows = db.shop.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(itemId)) {
      db.shop.deleteRow(i + 1);
      return { success: true, shopItems: getShopItemsList_(db) };
    }
  }
  return { success: false };
}

function adminCreateCoupons(token, cfg) {
  if (!isValidAdminToken_(token)) return { success: false };
  const db = getDb_();
  const count = Math.min(100, Math.max(1, Number(cfg.batchCount) || 1));
  const customCode = String(cfg.customCode || '').trim().toUpperCase();
  const createdCodes = [];
  const now = new Date();

  const chars = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  const genCode = () => {
    let s = 'PK-';
    for (let k = 0; k < 5; k++) s += chars[Math.floor(Math.random() * chars.length)];
    return s;
  };

  for (let i = 0; i < count; i++) {
    const code = (count === 1 && customCode !== '') ? customCode : genCode();
    db.coupons.appendRow([
      code,
      String(cfg.rewardType || 'COINS'),
      String(cfg.rewardId || ''),
      Number(cfg.rewardQty) || 100,
      Number(cfg.maxTotalUses) || 1,
      Number(cfg.maxPerUser) || 1,
      0,
      '{}',
      true,
      now
    ]);
    createdCodes.push(code);
  }
  return { success: true, codes: createdCodes };
}

function adminToggleCoupon(token, code) {
  if (!isValidAdminToken_(token)) return { success: false };
  const db = getDb_();
  const rows = db.coupons.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(code)) {
      db.coupons.getRange(i + 1, 9).setValue(!Boolean(rows[i][8]));
      return { success: true };
    }
  }
  return { success: false };
}

function adminGrantCustomTitle(token, userId, customTitle) {
  if (!isValidAdminToken_(token)) return { success: false };
  const db = getDb_();
  const rows = db.users.getDataRange().getValues();
  const cleanTitle = String(customTitle || '').trim();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(userId)) {
      db.users.getRange(i + 1, 7, 1, 2).setValues([[cleanTitle || '🌱 เกษตรกรมือใหม่', cleanTitle]]);
      return { success: true };
    }
  }
  return { success: false };
}

// =========================================================================
// PHASE 4: HALL OF FAME MONUMENT (BACKEND - รหัส.gs)
// =========================================================================
const HOF_PROP_KEY = 'PK_FARM3D_HALL_OF_FAME_V1';
const HOF_MAX_DONATE = 100000000; // เพดานบริจาคต่อครั้งกันตัวเลขผิดพลาด

function getHallOfFameStore_() {
  const props = PropertiesService.getScriptProperties();
  const raw = props.getProperty(HOF_PROP_KEY);
  if (!raw) return {};
  try {
    const parsed = JSON.parse(raw);
    return parsed && typeof parsed === 'object' ? parsed : {};
  } catch (e) {
    return {};
  }
}

function saveHallOfFameStore_(storeObj) {
  PropertiesService.getScriptProperties().setProperty(HOF_PROP_KEY, JSON.stringify(storeObj));
}

function getTop3HallOfFame_(storeObj) {
  const list = Object.keys(storeObj).map(userId => {
    const entry = storeObj[userId] || {};
    return {
      userId: userId,
      displayName: entry.displayName || 'เกษตรกรนิรนาม',
      activeTitle: entry.activeTitle || '👑 เศรษฐีผู้บริจาค',
      totalDonated: Number(entry.totalDonated) || 0
    };
  });

  list.sort((a, b) => b.totalDonated - a.totalDonated);
  return list.slice(0, 3);
}

/**
 * ดึงอันดับ Top 3 เศรษฐีผู้บริจาคสูงสุดสำหรับแสดงบนเกาะของทุกคน
 */
const FARM_LIKES_PROP_KEY = 'FARM_LIKES_STORE_V1';

function getFarmLikesStore_() {
  try {
    const raw = PropertiesService.getScriptProperties().getProperty(FARM_LIKES_PROP_KEY);
    const parsed = raw ? JSON.parse(raw) : {};
    return {
      likes: (parsed && typeof parsed.likes === 'object' && parsed.likes) ? parsed.likes : {},
      daily: (parsed && typeof parsed.daily === 'object' && parsed.daily) ? parsed.daily : {}
    };
  } catch (e) {
    return { likes: {}, daily: {} };
  }
}

function saveFarmLikesStore_(storeObj) {
  PropertiesService.getScriptProperties().setProperty(FARM_LIKES_PROP_KEY, JSON.stringify(storeObj));
}

function getTop3PopularFarms_(storeObj) {
  const store = storeObj || getFarmLikesStore_();
  const list = Object.keys(store.likes).map(userId => {
    const entry = store.likes[userId] || {};
    return {
      userId: userId,
      displayName: entry.displayName || 'เกษตรกรนิรนาม',
      activeTitle: entry.activeTitle || '🌱 เกษตรกรมือใหม่',
      totalLikes: Number(entry.totalLikes) || 0
    };
  }).filter(item => item.totalLikes > 0);

  list.sort((a, b) => b.totalLikes - a.totalLikes);
  return list.slice(0, 3);
}

function likeFriendFarm(token, targetUserId) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) {
    return { success: false, message: 'ระบบกำลังบันทึก ลองกดอีกครั้งนะ' };
  }
  try {
    const db = getDb_();
    const found = getUserRowByToken_(db, token);
    if (!found) return { success: false, message: 'เซสชันหมดอายุ กรุณาเข้าสู่ระบบใหม่' };

    const likerId = String(found.row[0]);
    const targetId = String(targetUserId || '').trim();
    if (!targetId) return { success: false, message: 'ไม่พบข้อมูลฟาร์มเป้าหมาย' };
    if (likerId === targetId) return { success: false, message: 'กดถูกใจฟาร์มของตัวเองไม่ได้จ้า' };

    const todayStr = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd');
    const store = getFarmLikesStore_();

    Object.keys(store.daily).forEach(dateKey => {
      if (dateKey !== todayStr) delete store.daily[dateKey];
    });
    if (!store.daily[todayStr]) store.daily[todayStr] = {};
    if (!Array.isArray(store.daily[todayStr][likerId])) store.daily[todayStr][likerId] = [];

    if (store.daily[todayStr][likerId].indexOf(targetId) !== -1) {
      return { success: false, message: '❤️ วันนี้คุณกดถูกใจฟาร์มนี้ไปแล้ว พรุ่งนี้มาใหม่นะ!' };
    }

    const users = db.users.getDataRange().getValues();
    let targetName = '';
    let targetTitle = '🌱 เกษตรกรมือใหม่';
    for (let i = 1; i < users.length; i++) {
      if (String(users[i][0]) === targetId) {
        targetName = String(users[i][2] || 'เกษตรกร');
        targetTitle = String(users[i][6] || '🌱 เกษตรกรมือใหม่');
        break;
      }
    }
    if (!targetName) return { success: false, message: 'ไม่พบฟาร์มของเพื่อนคนนี้' };

    if (!store.likes[targetId]) {
      store.likes[targetId] = { displayName: targetName, activeTitle: targetTitle, totalLikes: 0 };
    }
    store.likes[targetId].displayName = targetName;
    store.likes[targetId].activeTitle = targetTitle;
    store.likes[targetId].totalLikes = (Number(store.likes[targetId].totalLikes) || 0) + 1;

    store.daily[todayStr][likerId].push(targetId);
    saveFarmLikesStore_(store);

    return {
      success: true,
      message: `❤️ กดถูกใจฟาร์มของ ${targetName} แล้ว!`,
      totalLikes: store.likes[targetId].totalLikes,
      topPopular: getTop3PopularFarms_(store)
    };
  } catch (err) {
    return { success: false, message: 'เกิดข้อผิดพลาด: ' + err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * ดึงอันดับ Top 3 ทั้งสายบริจาคและสายฟาร์มยอดนิยม
 */
function getHallOfFameTop3(myUserId) {
  try {
    const store = getHallOfFameStore_();
    const likesStore = getFarmLikesStore_();
    const uid = myUserId ? String(myUserId) : '';
    const myLikes = uid && likesStore.likes[uid] ? (Number(likesStore.likes[uid].totalLikes) || 0) : 0;

    return {
      success: true,
      top3: getTop3HallOfFame_(store),
      topPopular: getTop3PopularFarms_(likesStore),
      myLikes: myLikes
    };
  } catch (err) {
    return {
      success: false,
      message: 'ไม่สามารถโหลดอันดับ Hall of Fame ได้: ' + err.message,
      top3: [],
      topPopular: [],
      myLikes: 0
    };
  }
}

/**
 * บริจาคเหรียญเข้าแท่นอนุสาวรีย์ส่วนกลาง (ผูกกับ UserId ถาวร + ตรวจสอบและหักเหรียญจริงในชีต)
 */
function donateToHallOfFame(token, amount, displayName, activeTitle) {
  const donateAmount = Math.floor(Number(amount) || 0);
  if (donateAmount <= 0) {
    return { success: false, message: 'กรุณาระบุจำนวนเหรียญที่ต้องการบริจาคให้มากกว่า 0' };
  }
  if (donateAmount > HOF_MAX_DONATE) {
    return { success: false, message: 'ยอดบริจาคต่อครั้งสูงเกินกำหนด' };
  }

  const cleanToken = String(token || '').trim();
  if (!cleanToken) {
    return { success: false, message: 'ไม่พบข้อมูลเซสชัน กรุณาเข้าสู่ระบบใหม่' };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const usersSheet = ss.getSheetByName('Users');
    const gameSheet = ss.getSheetByName('GameData');
    if (!usersSheet || !gameSheet) {
      return { success: false, message: 'ไม่พบฐานข้อมูลผู้เล่นในระบบ' };
    }

    // 1. ค้นหา UserId ถาวรจาก Token ในชีต Users
    const userValues = usersSheet.getDataRange().getValues();
    if (userValues.length < 2) {
      return { success: false, message: 'ไม่พบข้อมูลบัญชีผู้ใช้' };
    }
    const uHeaders = userValues[0].map(h => String(h).trim().toLowerCase());
    const uIdCol = uHeaders.indexOf('userid');
    const uTokenCol = uHeaders.indexOf('token');
    const uNameCol = uHeaders.indexOf('displayname');
    const uRoleCol = uHeaders.indexOf('role');

    let foundUserId = '';
    let sheetDisplayName = '';
    let userRole = 'PLAYER';

    for (let i = 1; i < userValues.length; i++) {
      if (String(userValues[i][uTokenCol] || '').trim() === cleanToken) {
        foundUserId = String(userValues[i][uIdCol] || '').trim();
        sheetDisplayName = uNameCol >= 0 ? String(userValues[i][uNameCol] || '').trim() : '';
        userRole = uRoleCol >= 0 ? String(userValues[i][uRoleCol] || 'PLAYER').trim().toUpperCase() : 'PLAYER';
        break;
      }
    }

    if (!foundUserId) {
      return { success: false, message: 'เซสชันหมดอายุ กรุณาเข้าสู่ระบบใหม่ก่อนบริจาค' };
    }

    // 2. ตรวจสอบและหักเหรียญจริงในชีต GameData
    const gameValues = gameSheet.getDataRange().getValues();
    const gHeaders = gameValues[0].map(h => String(h).trim().toLowerCase());
    const gIdCol = gHeaders.indexOf('userid') >= 0 ? gHeaders.indexOf('userid') : 0;
    const gCoinsCol = gHeaders.indexOf('coins') >= 0 ? gHeaders.indexOf('coins') : 1;

    let gameRowIndex = -1;
    let currentCoins = 0;

    for (let r = 1; r < gameValues.length; r++) {
      if (String(gameValues[r][gIdCol] || '').trim() === foundUserId) {
        gameRowIndex = r + 1; // แถวจริงใน Sheet (เริ่มที่ 1)
        currentCoins = Math.floor(Number(gameValues[r][gCoinsCol]) || 0);
        break;
      }
    }

    if (gameRowIndex === -1) {
      return { success: false, message: 'ไม่พบข้อมูลกระเป๋าเหรียญของผู้เล่น' };
    }

    if (userRole !== 'ADMIN' && currentCoins < donateAmount) {
      return { success: false, message: 'เหรียญไม่เพียงพอสำหรับการบริจาค (มีอยู่ ' + currentCoins.toLocaleString() + ' เหรียญ)' };
    }

    const remainingCoins = userRole === 'ADMIN'
      ? Math.max(0, currentCoins - donateAmount)
      : (currentCoins - donateAmount);

    gameSheet.getRange(gameRowIndex, gCoinsCol + 1).setValue(remainingCoins);

    // 3. บันทึกยอดบริจาคสะสมโดยใช้ foundUserId ถาวรเป็น Key
    const safeName = String(displayName || sheetDisplayName || 'ผู้บริจาค').trim().slice(0, 28) || 'ผู้บริจาค';
    const safeTitle = String(activeTitle || '✨ ผู้สนับสนุนเกาะ').trim().slice(0, 36);

    const store = getHallOfFameStore_();
    const current = store[foundUserId] || {
      displayName: safeName,
      activeTitle: safeTitle,
      totalDonated: 0
    };

    current.displayName = safeName;
    current.activeTitle = safeTitle;
    current.totalDonated = (Number(current.totalDonated) || 0) + donateAmount;
    current.updatedAt = new Date().toISOString();

    store[foundUserId] = current;
    saveHallOfFameStore_(store);

    return {
      success: true,
      donated: donateAmount,
      totalDonated: current.totalDonated,
      remainingCoins: remainingCoins,
      top3: getTop3HallOfFame_(store)
    };
  } catch (err) {
    return { success: false, message: 'เกิดข้อผิดพลาดในการบันทึกยอดบริจาค: ' + err.message };
  } finally {
    lock.releaseLock();
  }
}