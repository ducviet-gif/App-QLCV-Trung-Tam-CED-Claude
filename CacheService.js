/**
 * CacheService.js - Tầng đệm dữ liệu hiệu năng cao cho Google Apps Script
 * Hỗ trợ lưu trữ chunked cho đối tượng lớn hơn 100KB (vượt giới hạn mặc định của GAS CacheService)
 */

function setAppCacheChunked_(key, data, ttlSeconds) {
  try {
    const cache = CacheService.getScriptCache();
    const jsonStr = typeof data === 'string' ? data : JSON.stringify(data);
    const chunkSize = 90000; // An toàn dưới 100KB của GAS
    const totalChunks = Math.ceil(jsonStr.length / chunkSize);
    const ttl = ttlSeconds || 1800; // Mặc định 30 phút

    cache.put(key + '_count', String(totalChunks), ttl);
    for (let i = 0; i < totalChunks; i++) {
      const chunk = jsonStr.substring(i * chunkSize, (i + 1) * chunkSize);
      cache.put(key + '_' + i, chunk, ttl);
    }
  } catch (e) {
    Logger.log('Cache write error: ' + e);
  }
}

function getAppCacheChunked_(key) {
  try {
    const cache = CacheService.getScriptCache();
    const countStr = cache.get(key + '_count');
    if (!countStr) return null;
    const count = parseInt(countStr, 10);
    let fullStr = '';
    for (let i = 0; i < count; i++) {
      const chunk = cache.get(key + '_' + i);
      if (chunk === null) return null; // Cache miss từng phần
      fullStr += chunk;
    }
    return JSON.parse(fullStr);
  } catch (e) {
    Logger.log('Cache read error: ' + e);
    return null;
  }
}

function clearAppCache_(key) {
  try {
    const cache = CacheService.getScriptCache();
    const countStr = cache.get(key + '_count');
    if (countStr) {
      const count = parseInt(countStr, 10);
      const keys = [key + '_count'];
      for (let i = 0; i < count; i++) {
        keys.push(key + '_' + i);
      }
      cache.removeAll(keys);
    }
  } catch (e) {
    Logger.log('Cache clear error: ' + e);
  }
}

function invalidateAllAppCache_() {
  clearAppCache_('ALL_APP_DATA');
  clearAppCache_('TS_ENROLLMENT_DATA');
  clearAppCache_('TASK_APP_DATA');
  clearAppCache_('PROJECTS_DATA');
}
