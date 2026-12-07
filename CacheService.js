/**
 * CacheService.js - Tầng đệm dữ liệu hiệu năng cao cho Google Apps Script
 * Dữ liệu được nén (gzip + base64, chỉ gồm ký tự ASCII) rồi chia mảnh để không vượt giới hạn 100KB/khóa
 * của CacheService (tiếng Việt UTF-8 có thể chiếm tới 3 byte/ký tự nếu lưu thô).
 * Mỗi lần ghi dùng một "thế hệ" (gen) riêng, nên không bao giờ đọc lẫn mảnh cũ với mảnh mới.
 */

const CACHE_CHUNK_SIZE_ = 90000; // ký tự ASCII (base64) -> 90KB, an toàn dưới 100KB

function setAppCacheChunked_(key, data, ttlSeconds) {
  try {
    const cache = CacheService.getScriptCache();
    const jsonStr = typeof data === 'string' ? data : JSON.stringify(data);
    const packed = Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(jsonStr, 'application/json')).getBytes());
    const totalChunks = Math.ceil(packed.length / CACHE_CHUNK_SIZE_);
    const ttl = Math.min(ttlSeconds || 1800, 21600); // Mặc định 30 phút, tối đa 6 giờ
    const gen = Utilities.getUuid().slice(0, 8);

    const entries = {};
    for (let i = 0; i < totalChunks; i++) {
      entries[key + '_' + gen + '_' + i] = packed.substring(i * CACHE_CHUNK_SIZE_, (i + 1) * CACHE_CHUNK_SIZE_);
    }
    cache.putAll(entries, ttl);
    // Ghi "mục lục" sau cùng: người đọc chỉ thấy bản mới khi đã đủ mảnh
    cache.put(key + '_count', gen + ':' + totalChunks, ttl);
  } catch (e) {
    Logger.log('Cache write error: ' + e);
  }
}

function getAppCacheChunked_(key) {
  try {
    const cache = CacheService.getScriptCache();
    const meta = cache.get(key + '_count');
    if (!meta || meta.indexOf(':') === -1) return null;
    const gen = meta.split(':')[0];
    const count = parseInt(meta.split(':')[1], 10);
    if (!(count > 0)) return null;
    const keys = [];
    for (let i = 0; i < count; i++) keys.push(key + '_' + gen + '_' + i);
    const got = cache.getAll(keys);
    let packed = '';
    for (let i = 0; i < keys.length; i++) {
      const chunk = got[keys[i]];
      if (chunk === undefined || chunk === null) return null; // Thiếu mảnh -> coi như chưa có bộ đệm
      packed += chunk;
    }
    const json = Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(packed), 'application/x-gzip')).getDataAsString();
    return JSON.parse(json);
  } catch (e) {
    Logger.log('Cache read error: ' + e);
    return null;
  }
}

function clearAppCache_(key) {
  try {
    // Chỉ cần xóa "mục lục": các mảnh cũ không còn được tham chiếu và tự hết hạn
    CacheService.getScriptCache().remove(key + '_count');
  } catch (e) {
    Logger.log('Cache clear error: ' + e);
  }
}

function invalidateAllAppCache_() {
  clearAppCache_(RAW_APP_CACHE_KEY_);
  clearAppCache_('ALL_APP_DATA');
  clearAppCache_('TS_ENROLLMENT_DATA');
  clearAppCache_('TASK_APP_DATA');
  clearAppCache_('PROJECTS_DATA');
}

/* ===================== BỘ ĐỆM DỮ LIỆU THÔ DÙNG CHUNG ===================== */

const RAW_APP_CACHE_KEY_ = 'RAW_APP_DATA_V1';
const RAW_APP_CACHE_TTL_ = 600; // 10 phút: giới hạn độ trễ nếu có người sửa tay trực tiếp trên Google Sheet

/**
 * Dữ liệu thô toàn hệ thống (chưa lọc theo người dùng), lấy từ bộ đệm nếu có.
 * Khi chưa có: dựng lại dưới khóa ghi, để không bao giờ lưu vào bộ đệm một bản đọc dở dang giữa lúc có người đang ghi.
 * Mọi thao tác ghi (acquireWriteLock_) đều xóa bộ đệm này ngay khi bắt đầu.
 * Trả về { raw, cache: 'hit' | 'miss' | 'nocache' }.
 */
function getRawAppDataCached_(forceRefresh) {
  if (!forceRefresh) {
    const hit = getAppCacheChunked_(RAW_APP_CACHE_KEY_);
    if (hit && hit.success) return { raw: hit, cache: 'hit' };
  }
  const lock = LockService.getScriptLock();
  let locked = false;
  try { locked = lock.tryLock(20000); } catch (e) {}
  try {
    if (locked && !forceRefresh) {
      const hit2 = getAppCacheChunked_(RAW_APP_CACHE_KEY_);
      if (hit2 && hit2.success) return { raw: hit2, cache: 'hit' };
    }
    const raw = buildRawAppData_();
    if (locked && raw && raw.success) {
      setAppCacheChunked_(RAW_APP_CACHE_KEY_, raw, RAW_APP_CACHE_TTL_);
      return { raw: raw, cache: 'miss' };
    }
    return { raw: raw, cache: 'nocache' };
  } finally {
    if (locked) { try { lock.releaseLock(); } catch (e) {} }
  }
}
