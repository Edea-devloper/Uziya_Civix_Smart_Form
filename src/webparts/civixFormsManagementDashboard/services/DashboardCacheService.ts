export class DashboardCacheService {
  private static DEFAULT_TTL_MS: number = 10 * 60 * 1000; // 10 minutes

  public static FORMS_KEY = 'CIVIX_DASHBOARD_FORMS_CACHE_V1';
  public static MUNICIPALITIES_KEY = 'CIVIX_MUNICIPALITIES_CACHE_V1';
  public static USER_ROLE_KEY = 'CIVIX_USER_ROLE_CACHE_V1';
  public static STAGES_KEY = 'CIVIX_STAGES_CACHE_V1';

  public static get<T>(key: string): T | null {
    try {
      const raw = sessionStorage.getItem(key);
      if (!raw) return null;

      const payload = JSON.parse(raw);
      if (!payload || !payload.expiry || Date.now() > payload.expiry) {
        sessionStorage.removeItem(key);
        return null;
      }

      return payload.data as T;
    } catch (e) {
      console.warn('DashboardCacheService.get error:', e);
      return null;
    }
  }

  public static set<T>(key: string, data: T, ttlMs: number = DashboardCacheService.DEFAULT_TTL_MS): void {
    try {
      const payload = {
        expiry: Date.now() + ttlMs,
        data: data
      };
      sessionStorage.setItem(key, JSON.stringify(payload));
    } catch (e) {
      console.warn('DashboardCacheService.set error:', e);
    }
  }

  public static clearCache(): void {
    try {
      sessionStorage.removeItem(DashboardCacheService.FORMS_KEY);
      sessionStorage.removeItem(DashboardCacheService.MUNICIPALITIES_KEY);
      sessionStorage.removeItem(DashboardCacheService.USER_ROLE_KEY);
      sessionStorage.removeItem(DashboardCacheService.STAGES_KEY);
    } catch (e) {
      console.warn('DashboardCacheService.clearCache error:', e);
    }
  }
}
