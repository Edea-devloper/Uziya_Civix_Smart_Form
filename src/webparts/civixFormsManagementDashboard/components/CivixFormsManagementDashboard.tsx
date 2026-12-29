import * as React from 'react';
import { useState, useMemo, useRef, useEffect, useCallback } from 'react';
import styles from './CivixFormsManagementDashboard.module.scss';
import type { ICivixFormsManagementDashboardProps } from './ICivixFormsManagementDashboardProps';
import {
  DashboardDataService,
  IFullFormDetail
} from '../services/DashboardDataService';
import { DashboardCacheService } from '../services/DashboardCacheService';
import { DEFAULT_CIVIX_LOGO_URL, DEFAULT_PAGE_HEADING, DEFAULT_TOPBAR_TAGLINE } from '../constants/CivixDefaults';

export interface ICivixFormRecord {
  id: number;
  fullName: string;
  email: string;
  authority: string;
  stage: string;
  stageValues?: string[];
  status: string;
  updatedAt: string;
  submissionDate?: string;
  companionEmails?: string[];
}

type CivixSortKey = keyof ICivixFormRecord;
type CivixSortDir = 'asc' | 'desc';

interface ICivixFilters {
  authority: string;
  stage: string;
  status: string;
  fullName: string;
  freeText: string;
  quickSearch: string;
}

const CIVIX_PAGE_SIZE = 8;

const currentUserFromUrl = (): string => {
  const queries = [window.location.search, window.location.hash.split('?')[1] || ''];
  for (const query of queries) {
    let value = '';
    new URLSearchParams(query).forEach((parameterValue, key) => {
      if (!value && key.toLocaleLowerCase() === 'currentuser') value = parameterValue.trim();
    });
    if (value) return value;
  }
  return '';
};

const getStageValues = (record: Pick<ICivixFormRecord, 'stage' | 'stageValues'>): string[] =>
  record.stageValues && record.stageValues.length ? record.stageValues : [record.stage || '—'];

// Rich-text answers are saved as HTML by the form editor. Keep only the
// formatting tags the editor produces before displaying them in the dashboard.
const sanitizeRichTextAnswer = (value: string): string => {
  const container = document.createElement('div');
  container.innerHTML = value || '';
  const allowedTags = ['B', 'STRONG', 'I', 'EM', 'U', 'BR', 'P', 'DIV', 'UL', 'OL', 'LI'];
  const blockedTags = ['SCRIPT', 'STYLE', 'IFRAME', 'OBJECT', 'EMBED', 'LINK', 'META'];

  Array.from(container.querySelectorAll('*')).reverse().forEach(element => {
    if (blockedTags.indexOf(element.tagName) !== -1) {
      element.remove();
      return;
    }
    if (allowedTags.indexOf(element.tagName) === -1) {
      element.replaceWith(...Array.from(element.childNodes));
      return;
    }
    Array.from(element.attributes).forEach(attribute => element.removeAttribute(attribute.name));
  });

  return container.innerHTML;
};

const formatCivixAnswer = (value: string): string => {
  if (!value || !value.trim()) return '—';
  const val = value.trim();

  if (val === 'on') return 'כן';
  if (val === 'off') return 'לא';

  // Handle 'on|...' format (e.g. 'on|8999', 'on|val1|val2')
  if (val.indexOf('on|') === 0) {
    const parts = val.split('|').slice(1).map(p => p.trim()).filter(Boolean);
    if (parts.length === 0) return 'כן';
    if (parts.length === 1) return `כן — ${parts[0].indexOf('<') !== -1 ? sanitizeRichTextAnswer(parts[0]) : civixEscapeForPrint(parts[0])}`;
    const listItems = parts.map(p => `<li style="margin-bottom:3px;">${p.indexOf('<') !== -1 ? sanitizeRichTextAnswer(p) : civixEscapeForPrint(p)}</li>`).join('');
    return `כן:<ul style="margin:4px 0 4px 0; padding-right:18px; list-style-type:disc;">${listItems}</ul>`;
  }

  if (val.indexOf('off|') === 0) return 'לא';

  // Handle pipe-separated multiple answers (e.g. 'val1|val2|val3')
  if (val.indexOf('|') !== -1 && val.indexOf('<') === -1) {
    const parts = val.split('|').map(p => p.trim()).filter(Boolean);
    if (parts.length === 1) return civixEscapeForPrint(parts[0]);
    if (parts.length > 1) {
      const listItems = parts.map(p => `<li style="margin-bottom:3px;">${civixEscapeForPrint(p)}</li>`).join('');
      return `<ul style="margin:4px 0 4px 0; padding-right:18px; list-style-type:disc;">${listItems}</ul>`;
    }
  }

  // Handle HTML content
  if (val.indexOf('<') !== -1 && val.indexOf('>') !== -1) {
    return sanitizeRichTextAnswer(val);
  }

  // Handle plain text with newlines
  if (val.indexOf('\n') !== -1) {
    const lines = val.split('\n').map(l => l.trim().replace(/^[-•*]\s*/, '')).filter(Boolean);
    if (lines.length > 1) {
      const listItems = lines.map(l => `<li style="margin-bottom:3px;">${civixEscapeForPrint(l)}</li>`).join('');
      return `<ul style="margin:4px 0 4px 0; padding-right:18px; list-style-type:disc;">${listItems}</ul>`;
    }
  }

  return civixEscapeForPrint(val);
};

const CIVIX_STAGE_OPTIONS: string[] = [
  'בחירת רשויות וגיוס צוותים והכשרה',
  'מחקר מקדים',
  'מחקר שטח',
  'פיתוח פתרונות',
  'אישור היוזמות',
  'פרוטוטייפ',
  'הטמעה'
];

const CIVIX_COLUMNS: { key: CivixSortKey; label: string; numeric?: boolean }[] = [
  { key: 'id', label: 'מספר הטופס', numeric: true },
  { key: 'fullName', label: 'שם מלא' },
  { key: 'authority', label: 'שם הרשות' },
  { key: 'stage', label: 'שלב הצוות' },
  { key: 'status', label: 'סטטוס' },
  { key: 'updatedAt', label: 'תאריך עדכון הטופס' }
];

function civixFormatDate(value: string): string {
  if (!value) return '—';
  try {
    return new Date(value).toLocaleDateString('he-IL', { day: '2-digit', month: '2-digit', year: 'numeric' });
  } catch (e) {
    return value;
  }
}

function civixEscapeForPrint(value: string | number | undefined | null): string {
  return String(value == null ? '' : value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function useCivixExternalAssets(): void {
  useEffect(() => {
    if (!document.getElementById('civix-font-heebo')) {
      const fontLink = document.createElement('link');
      fontLink.id = 'civix-font-heebo';
      fontLink.rel = 'stylesheet';
      fontLink.href = 'https://fonts.googleapis.com/css2?family=Heebo:wght@300;400;500;600;700;800;900&display=swap';
      document.head.appendChild(fontLink);
    }
    if (!document.getElementById('civix-font-awesome')) {
      const iconLink = document.createElement('link');
      iconLink.id = 'civix-font-awesome';
      iconLink.rel = 'stylesheet';
      iconLink.href = 'https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.5.1/css/all.min.css';
      document.head.appendChild(iconLink);
    }
  }, []);
}

const CivixFormsManagementDashboard: React.FC<ICivixFormsManagementDashboardProps> = (props) => {
  useCivixExternalAssets();

  const [records, setRecords] = useState<ICivixFormRecord[]>([]);
  const [municipalitiesList, setMunicipalitiesList] = useState<string[]>([]);
  const [stageChoices, setStageChoices] = useState<string[]>([]);
  const [isLoading, setIsLoading] = useState<boolean>(true);
  const [isExportingQuestions, setIsExportingQuestions] = useState<boolean>(false);
  const [exportingPdfId, setExportingPdfId] = useState<number | null>(null);
  const [isAdmin, setIsAdmin] = useState<boolean>(false);
  const [isProgramManager, setIsProgramManager] = useState<boolean>(false);
  const [currentUserEmail, setCurrentUserEmail] = useState<string>('');

  // Detail Modal state
  const [selectedDetail, setSelectedDetail] = useState<IFullFormDetail | null>(null);
  const [isModalOpen, setIsModalOpen] = useState<boolean>(false);
  const [isModalLoading, setIsModalLoading] = useState<boolean>(false);
  const [deleteFormId, setDeleteFormId] = useState<number | null>(null);
  const [isDeleting, setIsDeleting] = useState<boolean>(false);

  const [filters, setFilters] = useState<ICivixFilters>(() => ({
    authority: '',
    stage: '',
    status: '',
    fullName: currentUserFromUrl(),
    freeText: '',
    quickSearch: ''
  }));
  const [sort, setSort] = useState<{ key: CivixSortKey; dir: CivixSortDir }>({ key: 'updatedAt', dir: 'desc' });
  const [page, setPage] = useState<number>(1);
  const [toast, setToast] = useState<{ msg: string; show: boolean }>({ msg: '', show: false });

  const toastTimerRef = useRef<number | undefined>(undefined);
  const tablePanelRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    const currentUser = currentUserFromUrl();
    if (!currentUser) return;
    setFilters(current => current.fullName === currentUser ? current : { ...current, fullName: currentUser });
    setPage(1);
  }, []);

  const showCivixToast = useCallback((msg: string) => {
    setToast({ msg, show: true });
    window.clearTimeout(toastTimerRef.current);
    toastTimerRef.current = window.setTimeout(() => setToast(t => ({ ...t, show: false })), 2400);
  }, []);

  useEffect(() => () => window.clearTimeout(toastTimerRef.current), []);

  // Ctrl + Shift keyboard shortcut to toggle edit bar / SharePoint Chrome visibility
  useEffect(() => {
    const handleKeyDown = (e: KeyboardEvent): void => {
      if ((e.ctrlKey || e.metaKey) && e.shiftKey && (e.key === 'Control' || e.key === 'Shift')) {
        const isShown = document.body.classList.toggle('civixShowChrome');
        showCivixToast(
          isShown
            ? 'סרגל העריכה ו-SharePoint Chrome מוצגים כעת (Ctrl+Shift להסתרה)'
            : 'סרגל העריכה מוסתר כעת (Ctrl+Shift להצגה)'
        );
      }
    };

    window.addEventListener('keydown', handleKeyDown);
    return () => {
      window.removeEventListener('keydown', handleKeyDown);
    };
  }, [showCivixToast]);

  // The dashboard always reflects the configured SharePoint source list.
  const loadData = useCallback(async (forceRefresh: boolean = false) => {
    setIsLoading(true);

    try {
      if (props.context) {
        // Permissions can be changed by an administrator while the browser is
        // open. Always re-check SharePoint group membership when the dashboard
        // loads instead of relying on the 10-minute session cache.
        const role = await DashboardDataService.getUserRoleContext(props.context, props.roleGroupIds, true);
        setIsAdmin(role.isAdmin);
        setIsProgramManager(role.isProgramManager);
        setCurrentUserEmail(role.userEmail.trim().toLocaleLowerCase());
        const fetchedRecords = await DashboardDataService.getDashboardForms(props.context, forceRefresh, props.roleGroupIds, props.mainListTitle, props.municipalitiesListTitle);
        const fetchedMunicipalities = await DashboardDataService.getMunicipalities(props.context, props.municipalitiesListTitle);
        const fetchedStages = await DashboardDataService.getStageChoices(props.context, props.mainListTitle, forceRefresh);

        setRecords(fetchedRecords || []);
        setMunicipalitiesList(fetchedMunicipalities);
        setStageChoices(fetchedStages);
      } else {
        setRecords([]);
      }
    } catch (e) {
      console.warn('Error loading dashboard data from SharePoint:', e);
      setRecords([]);
      showCivixToast('שגיאה בחיבור ל-SharePoint - מוצגים נתוני הדגמה');
    } finally {
      setIsLoading(false);
    }
  }, [props.context, props.roleGroupIds, props.mainListTitle, props.municipalitiesListTitle, showCivixToast]);

  useEffect(() => {
    void loadData(false);
  }, [loadData]);

  const confirmDelete = async (id: number): Promise<void> => {
    setIsDeleting(true);
    try {
      await DashboardDataService.deleteForm(props.context, id, props.roleGroupIds, props.mainListTitle, props.answersListTitle);
      DashboardCacheService.clearCache();
      await loadData(true);
      setDeleteFormId(null);
      showCivixToast('הטופס הועבר לסל המיחזור');
    } catch (e) {
      console.error('Unable to delete form:', e);
      showCivixToast('לא ניתן למחוק את הטופס');
    } finally {
      setIsDeleting(false);
    }
  };

  const closeDeleteConfirmation = (): void => {
    if (!isDeleting) setDeleteFormId(null);
  };

  const handleDelete = (id: number): void => {
    setDeleteFormId(id);
  };

  const civixAuthorities = useMemo(() => {
    if (municipalitiesList && municipalitiesList.length > 0) {
      return municipalitiesList;
    }
    return Array.from(new Set(records.map(r => r.authority))).sort((a, b) => a.localeCompare(b, 'he'));
  }, [records, municipalitiesList]);
  const civixStages = useMemo(() => {
    if (stageChoices && stageChoices.length > 0) return stageChoices;
    return Array.from(new Set(records.reduce<string[]>((values, record) => values.concat(getStageValues(record)), []).filter(Boolean))).sort((a, b) => a.localeCompare(b, 'he'));
  }, [records, stageChoices]);
  const civixStatuses = useMemo(() => Array.from(new Set(records.map(record => record.status).filter(Boolean))).sort((a, b) => a.localeCompare(b, 'he')), [records]);

  const filteredRecords = useMemo(() => {
    const nameQ = filters.fullName.trim().toLowerCase();
    const freeQ = filters.freeText.trim().toLowerCase();
    const quickQ = filters.quickSearch.trim().toLowerCase();

    const result = records.filter(row => {
      // Mirror the server-side role rule so a cached or otherwise supplied
      // record cannot expose another user's draft in the table.
      if (isProgramManager && !isAdmin && DashboardDataService.isDraftStatus(row.status) && row.email.trim().toLocaleLowerCase() !== currentUserEmail && (row.companionEmails || []).indexOf(currentUserEmail) < 0) return false;
      if (filters.authority && row.authority.toLocaleLowerCase() !== filters.authority.toLocaleLowerCase()) return false;
      if (filters.stage && getStageValues(row).indexOf(filters.stage) === -1) return false;
      const selectedStatus = filters.status === 'מלא' ? 'submitted' : filters.status === 'טיוטה' ? 'draft' : filters.status.toLocaleLowerCase();
      if (selectedStatus && row.status.toLocaleLowerCase() !== selectedStatus) return false;
      if (filters.fullName && row.fullName.toLocaleLowerCase().indexOf(filters.fullName.trim().toLocaleLowerCase()) === -1) return false;
      if (freeQ || quickQ) {
        const query = freeQ || quickQ;
        const blob = Object.keys(row)
          .map(k => (row as unknown as { [key: string]: unknown })[k])
          .join(' ')
          .toLowerCase();
        if (!blob.includes(query)) return false;
      }

      return true;
    });

    const { key, dir } = sort;
    result.sort((a, b) => {
      const av = a[key];
      const bv = b[key];
      if (typeof av === 'number' && typeof bv === 'number') {
        return dir === 'asc' ? av - bv : bv - av;
      }
      const as = String(av || '').toLowerCase();
      const bs = String(bv || '').toLowerCase();
      return dir === 'asc' ? as.localeCompare(bs, 'he') : bs.localeCompare(as, 'he');
    });

    return result;
  }, [records, filters, sort, isAdmin, isProgramManager, currentUserEmail]);

  const activeFilterCount = useMemo(
    () =>
      (Object.keys(filters) as (keyof ICivixFilters)[])
        .map(k => filters[k])
        .filter((v: string) => v && v.trim()).length,
    [filters]
  );

  const pageSize = props.pageSize && Number(props.pageSize) > 0 ? Number(props.pageSize) : CIVIX_PAGE_SIZE;

  const totalPages = Math.max(1, Math.ceil(filteredRecords.length / pageSize));

  useEffect(() => {
    if (page > totalPages) {
      setPage(totalPages);
    }
  }, [totalPages, page]);

  const pageRows = filteredRecords.slice((page - 1) * pageSize, page * pageSize);

  const updateFilter = (key: keyof ICivixFilters, value: string): void => {
    setFilters(prev => ({ ...prev, [key]: value }));
    setPage(1);
  };

  const resetFilters = (): void => {
    setFilters({ authority: '', stage: '', status: '', fullName: '', freeText: '', quickSearch: '' });
    setPage(1);
    showCivixToast('המסננים אופסו');
  };

  const handleSort = (key: CivixSortKey): void => {
    setSort(prev => {
      if (prev.key === key) {
        return { key, dir: prev.dir === 'asc' ? 'desc' : 'asc' };
      }
      return { key, dir: 'desc' };
    });
  };

  const goToPage = (p: number): void => {
    const clamped = Math.min(totalPages, Math.max(1, p));
    setPage(clamped);
    tablePanelRef.current?.scrollIntoView({ behavior: 'smooth', block: 'start' });
  };


  // Quantitative Multi-Column Excel Export
  const exportExcel = (): void => {
    DashboardDataService.exportQuantitativeExcel(filteredRecords);
    showCivixToast('קובץ אקסל הורד בהצלחה');
  };

  const exportAllFormQuestions = async (): Promise<void> => {
    if (filteredRecords.length === 0) {
      showCivixToast('אין טפסים לייצוא');
      return;
    }
    setIsExportingQuestions(true);
    try {
      await DashboardDataService.exportAllFormQuestionsExcel(props.context, filteredRecords, props.answersListTitle, props.questionnaireListId, props.smartFormUrl);
      showCivixToast('קובץ כל הטפסים והשאלות הורד בהצלחה');
    } catch (error) {
      console.error('Unable to export all form questions:', error);
      showCivixToast('לא ניתן לייצא את שאלות הטפסים');
    } finally {
      setIsExportingQuestions(false);
    }
  };
  // Open View Modal with full answers & comments
  const handleView = async (r: ICivixFormRecord): Promise<void> => {
    setIsModalOpen(true);
    setIsModalLoading(true);
    setSelectedDetail({ formRecord: r, answers: [], comments: [] });

    if (props.context) {
      try {
        const details = await DashboardDataService.getFormDetails(props.context, r, props.answersListTitle, props.commentsListTitle, props.targetDocumentLibraryUrl);
        setSelectedDetail(details);
      } catch (error) {
        console.error('Unable to load form details:', error);
        showCivixToast('Unable to load the form details.');
      }
    }
    setIsModalLoading(false);
  };

  // Edit action navigation to Smart Form WebPart page with ?formId=
  const handleEdit = (id: number): void => {
    if (props.smartFormUrl && props.smartFormUrl.trim()) {
      const baseUrl = props.smartFormUrl.trim();
      const separator = baseUrl.indexOf('?') !== -1 ? '&' : '?';
      const editUrl = `${baseUrl}${separator}formId=${id}`;
      const link = document.createElement('a');
      link.href = editUrl;
      link.target = '_blank';
      link.rel = 'noopener noreferrer';
      link.setAttribute('data-interception', 'off');
      document.body.appendChild(link);
      link.click();
      link.remove();
    } else {
      showCivixToast(`כתובת השאלון (Smart Form URL) לא הוגדרה בהגדרות ה-WebPart`);
    }
  };

  // Opens the PDF that Smart Form already saved in the document library.
  const exportRowPdf = async (id: number): Promise<void> => {
    const r = records.find(x => x.id === id);
    if (!r || DashboardDataService.isDraftStatus(r.status) || exportingPdfId !== null) return;

    // Open the tab while handling the click, before the asynchronous library
    // lookup, so browsers do not treat it as a blocked popup.
    const w = window.open('', '_blank');
    if (!w) {
      showCivixToast('יש לאפשר חלונות קופצים כדי לייצא ל-PDF');
      return;
    }
    setExportingPdfId(id);

    try {
      const pdfUrl = props.context
        ? await DashboardDataService.getFormPdfUrl(props.context, r, props.targetDocumentLibraryUrl)
        : undefined;
      if (!pdfUrl) throw new Error('The saved PDF was not found in the configured document library.');
      w.location.replace(pdfUrl);
    } catch (error) {
      w.close();
      console.error('Unable to open saved PDF:', error);
      showCivixToast('קובץ ה-PDF השמור לא נמצא. ודאו שכתובת ספריית המסמכים מוגדרת בדשבורד.');
    } finally {
      setExportingPdfId(null);
    }
  };

  const renderStatusBadge = (status: string): JSX.Element => {
    if (DashboardDataService.isDraftStatus(status)) {
      return (
        <span className={`${styles.civixBadge} ${styles.civixBadgeDraft}`}>
          <i className="fa-regular fa-pen-to-square" />
          טיוטה
        </span>
      );
    }
    return (
      <span className={`${styles.civixBadge} ${styles.civixBadgeFull}`}>
        <i className="fa-solid fa-circle-check" />
        טופס מלא
      </span>
    );
  };

  const renderStageBadges = (record: ICivixFormRecord): JSX.Element => (
    <div className={styles.civixStageBadges}>
      {getStageValues(record).map((stage, index) => <span key={`${stage}-${index}`} className={`${styles.civixBadge} ${styles.civixBadgeStageSoft}`}>{stage}</span>)}
    </div>
  );

  const renderPaginationButtons = (): JSX.Element[] => {
    const buttons: JSX.Element[] = [];
    buttons.push(
      <button
        key="prev"
        className={styles.civixPageBtn}
        disabled={page === 1}
        onClick={() => goToPage(page - 1)}
      >
        <i className="fa-solid fa-chevron-right" />
      </button>
    );

    for (let p = 1; p <= totalPages; p++) {
      if (totalPages > 7 && p !== 1 && p !== totalPages && Math.abs(p - page) > 2) {
        if (p === 2 || p === totalPages - 1) {
          buttons.push(
            <span key={`ellipsis-${p}`} style={{ padding: '0 4px', color: 'var(--civix-muted-2)' }}>
              …
            </span>
          );
        }
        continue;
      }
      buttons.push(
        <button
          key={p}
          className={`${styles.civixPageBtn} ${p === page ? styles.civixPageBtnActive : ''}`}
          onClick={() => goToPage(p)}
        >
          {p}
        </button>
      );
    }

    buttons.push(
      <button
        key="next"
        className={styles.civixPageBtn}
        disabled={page === totalPages}
        onClick={() => goToPage(page + 1)}
      >
        <i className="fa-solid fa-chevron-left" />
      </button>
    );

    return buttons;
  };

  const effectiveLogoSrc = props.logoUrl && props.logoUrl.trim() ? props.logoUrl.trim() : DEFAULT_CIVIX_LOGO_URL;
  const effectiveTagline = props.topbarTagline && props.topbarTagline.trim() ? props.topbarTagline.trim() : DEFAULT_TOPBAR_TAGLINE;
  const effectivePageHeading = props.pageHeading && props.pageHeading.trim() ? props.pageHeading.trim() : DEFAULT_PAGE_HEADING;

  return (
    <div className={styles.civixDashboard}>
      {exportingPdfId !== null && (
        <div className={styles.civixPdfLoadingOverlay} role="status" aria-live="polite">
          <div className={styles.civixPdfLoadingCard}>
            <span className={styles.civixPdfLoadingSpinner} aria-hidden="true" />
            <strong>מכין את ה‑PDF...</strong>
            <span>אנא המתן/י רגע</span>
          </div>
        </div>
      )}
      {/* ============= TOP BAR ============= */}
      <header className={styles.civixTopbar}>
        <div className={styles.civixTopbarInner}>
          <div className={styles.civixBrand}>
            {props.knowledgeBaseHomeUrl?.trim() ? <a className={styles.civixBrandLink} href={props.knowledgeBaseHomeUrl.trim()} target="_blank" rel="noopener noreferrer" data-interception="off" aria-label="Open knowledge base home page"><img
              src={effectiveLogoSrc}
              alt="Civix Logo"
              style={{ height: '32px', width: 'auto', display: 'block', objectFit: 'contain' }}
            /></a> : <img
              src={effectiveLogoSrc}
              alt="Civix Logo"
              style={{ height: '32px', width: 'auto', display: 'block', objectFit: 'contain' }}
            />}
            <span className={styles.civixBrandDivider} />
            <span className={styles.civixBrandTag}>{effectiveTagline}</span>
          </div>
          <div className={styles.siteVersion} aria-label="גרסה 1.0.1.3">
            <span className={styles.siteVersionLabel}>גרסה</span>
            <span className={styles.siteVersionNumber} dir="ltr">1.0.1.3</span>
          </div>

        </div>
      </header>

      {/* ============= MAIN STAGE ============= */}
      <main className={styles.civixStage}>
        {/* PAGE HEADER */}
        <div className={styles.civixPageHead}>
          <h1>{effectivePageHeading}</h1>
          <div className={styles.civixHeadActions}>
            <button className={`${styles.civixBtn} ${styles.civixBtnExcel}`} onClick={exportExcel} disabled={isLoading || records.length === 0}>
              <i className="fa-solid fa-file-excel" />
              ייצוא לאקסל
            </button>
            <button className={`${styles.civixBtn} ${styles.civixBtnExcel}`} onClick={() => { void exportAllFormQuestions(); }} disabled={isLoading || isExportingQuestions || filteredRecords.length === 0}>
              <i className={`fa-solid ${isExportingQuestions ? 'fa-spinner fa-spin' : 'fa-file-arrow-down'}`} />
              {isExportingQuestions ? 'מייצא שאלות...' : 'ייצוא כל הטפסים והשאלות לאקסל'}
            </button>
          </div>
        </div>

        {/* FILTERS PANEL (5 Input Fields in grid) */}
        <div className={styles.civixFilters}>
          <div className={styles.civixFiltersHead}>
            <div className={styles.civixFiltersTitle}>
              <i className="fa-solid fa-filter" />
              סינון לפי
              <span className={styles.civixCount}>{activeFilterCount}</span>
            </div>

            <button
              type="button"
              className={styles.civixFiltersReset}
              onClick={resetFilters}
              disabled={activeFilterCount === 0}
              title="Remove all filters"
              aria-label="Remove all filters"
            >
              <i className="fa-solid fa-filter-circle-xmark" aria-hidden="true" />
              איפוס מסננים
            </button>
          </div>

          <div className={styles.civixFiltersGrid}>
            <div className={styles.civixFilterField}>
              <label>שם הרשות</label>
              <select
                className={`${styles.civixFilterInput} ${styles.civixFilterSelect}`}
                value={filters.authority}
                onChange={e => updateFilter('authority', e.target.value)}
              >
                <option value="">כל הרשויות</option>
                {civixAuthorities.map(a => (
                  <option key={a} value={a}>
                    {a}
                  </option>
                ))}
              </select>
            </div>

            <div className={styles.civixFilterField}>
              <label>שלב הצוות</label>
              <select
                className={`${styles.civixFilterInput} ${styles.civixFilterSelect}`}
                value={filters.stage}
                onChange={e => updateFilter('stage', e.target.value)}
              >
                <option value="">כל השלבים</option>
                {civixStages.map(s => (
                  <option key={s} value={s}>
                    {s}
                  </option>
                ))}
              </select>
            </div>

            <div className={styles.civixFilterField}>
              <label>סטטוס טופס</label>
              <select
                className={`${styles.civixFilterInput} ${styles.civixFilterSelect}`}
                value={filters.status}
                onChange={e => updateFilter('status', e.target.value)}
              >
                <option value="">הכל — מלאים וטיוטות</option>
                <option value="מלא">מלא</option>
                <option value="טיוטה">טיוטה</option>
              </select>
            </div>

            <div className={styles.civixFilterField}>
              <label>שם ממלא הטופס</label>
              <input
                type="text"
                className={styles.civixFilterInput}
                placeholder="חיפוש לפי שם..."
                value={filters.fullName}
                onChange={e => updateFilter('fullName', e.target.value)}
              />
            </div>

            <div className={styles.civixFilterField}>
              <label>חיפוש חופשי</label>
              <input
                type="text"
                className={styles.civixFilterInput}
                placeholder="חיפוש בכל השדות..."
                value={filters.freeText}
                onChange={e => updateFilter('freeText', e.target.value)}
              />
            </div>
          </div>
        </div>

        {/* TABLE PANEL */}
        <div className={styles.civixTablePanel} ref={tablePanelRef}>
          <div className={styles.civixTableHead}>
            <div className={styles.civixTableHeadLeft}>
              <span className={styles.civixTableHeadTitle}>תוצאות</span>
              <span className={styles.civixTableHeadMeta}>
                מציג <strong>{pageRows.length}</strong> מתוך <strong>{filteredRecords.length}</strong> טפסים
              </span>
            </div>

            <div className={styles.civixTableSearch}>
              <i className="fa-solid fa-magnifying-glass" />
              <input
                type="text"
                placeholder="חיפוש מהיר בטבלה..."
                value={filters.quickSearch}
                onChange={e => updateFilter('quickSearch', e.target.value)}
              />
            </div>
          </div>

          <div className={styles.civixTableWrap}>
            {isLoading ? (
              <div className={styles.civixEmpty}>
                <i className="fa-solid fa-spinner fa-spin" />
                <h3>טוען טפסים מ-SharePoint...</h3>
              </div>
            ) : filteredRecords.length === 0 ? (
              <div className={styles.civixEmpty}>
                <i className="fa-solid fa-folder-open" />
                <h3>לא נמצאו תוצאות</h3>
                <p>נסה להסיר חלק מהמסננים או לחפש מונח אחר.</p>
                {activeFilterCount > 0 && (
                  <button className={`${styles.civixBtn} ${styles.civixBtnPrimary}`} onClick={resetFilters}>
                    איפוס מסננים
                  </button>
                )}
              </div>
            ) : (
              <table className={styles.civixDataTable}>
                <thead>
                  <tr>
                    {CIVIX_COLUMNS.map(col => {
                      const isSorted = sort.key === col.key;
                      return (
                        <th
                          key={col.key}
                          className={`${col.numeric ? styles.civixNumeric : ''} ${isSorted ? (sort.dir === 'asc' ? styles.civixSortedAsc : styles.civixSortedDesc) : ''
                            }`}
                          onClick={() => handleSort(col.key)}
                        >
                          {col.label}
                          <span className={styles.civixSortIcon}>
                            <i className="fa-solid fa-caret-up" />
                            <i className="fa-solid fa-caret-down" />
                          </span>
                        </th>
                      );
                    })}
                    <th className={styles.civixColExport}>פעולות</th>
                  </tr>
                </thead>
                <tbody>
                  {pageRows.map(row => (
                    <tr key={row.id}>
                      <td className={`${styles.civixNumeric} ${styles.civixId}`}>#{row.id}</td>
                      <td style={{ fontWeight: 600 }}>{row.fullName}</td>
                      <td>{row.authority}</td>
                      <td>{renderStageBadges(row)}</td>
                      <td>{renderStatusBadge(row.status)}</td>
                      <td>{civixFormatDate(row.updatedAt)}</td>
                      <td className={styles.civixExportCell}>
                        <button
                          className={styles.civixPdfBtn}
                          title="צפייה בפרטי הטופס"
                          onClick={() => handleView(row)}
                        >
                          <i className="fa-solid fa-eye" style={{ color: '#00CC5C' }} />
                          צפייה
                        </button>

                        {isAdmin && <button className={styles.civixPdfBtn} title="Delete form" onClick={() => { void handleDelete(row.id); }}><i className="fa-solid fa-trash" style={{ color: '#d13438' }} /> מחיקה</button>}
                        <button
                          className={styles.civixEditBtn}
                          title="עריכת הטופס בשאלון"
                          onClick={() => handleEdit(row.id)}
                        >
                          <i className="fa-solid fa-pen" />
                          עריכה
                        </button>

                        <button
                          className={`${styles.civixPdfBtn} ${DashboardDataService.isDraftStatus(row.status) ? styles.civixPdfBtnDraft : ''}`}
                          title={DashboardDataService.isDraftStatus(row.status) ? 'PDF זמין לאחר הגשת הטופס' : 'הורדת PDF'}
                          disabled={DashboardDataService.isDraftStatus(row.status) || exportingPdfId !== null}
                          onClick={() => { void exportRowPdf(row.id); }}
                        >
                          <i className={`fa-solid ${exportingPdfId === row.id ? 'fa-spinner fa-spin' : 'fa-file-pdf'}`} />
                          {exportingPdfId === row.id ? 'מכין PDF...' : 'PDF'}
                        </button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            )}
          </div>

          {/* TABLE FOOTER */}
          {!isLoading && filteredRecords.length > 0 && (
            <div className={styles.civixTableFoot}>
              <div className={styles.civixPageInfo}>
                עמוד <strong>{page}</strong> מתוך <strong>{totalPages}</strong>
              </div>
              <div className={styles.civixPagination}>{renderPaginationButtons()}</div>
            </div>
          )}
        </div>
      </main>

      {/* ============= DETAIL MODAL ============= */}
      {isModalOpen && selectedDetail && (
        <div className={styles.civixModalOverlay} onClick={() => setIsModalOpen(false)}>
          <div className={styles.civixModalContent} onClick={e => e.stopPropagation()}>
            <div className={styles.civixModalHeader}>
              <h3>פרטי טופס #{selectedDetail.formRecord.id} - {selectedDetail.formRecord.authority}</h3>
              <button className={styles.civixModalCloseBtn} onClick={() => setIsModalOpen(false)}>
                <i className="fa-solid fa-xmark" />
              </button>
            </div>

            <div className={styles.civixModalBody}>
              <div className={styles.civixDetailGrid}>
                <div className={styles.civixDetailItem}>
                  <label>מגיש הטופס</label>
                  <span>{selectedDetail.formRecord.fullName} ({selectedDetail.formRecord.email})</span>
                </div>
                <div className={styles.civixDetailItem}>
                  <label>רשות מקומית</label>
                  <span>{selectedDetail.formRecord.authority}</span>
                </div>
                <div className={styles.civixDetailItem}>
                  <label>שלב הצוות</label>
                  {renderStageBadges(selectedDetail.formRecord)}
                </div>
                <div className={styles.civixDetailItem}>
                  <label>תאריך עדכון</label>
                  <span>{civixFormatDate(selectedDetail.formRecord.updatedAt)}</span>
                </div>
              </div>

              {isModalLoading ? (
                <div style={{ textAlign: 'center', padding: '30px', color: 'var(--civix-muted)' }}>
                  <i className="fa-solid fa-spinner fa-spin" style={{ fontSize: '24px' }} />
                  <p>טוען תשובות והערות מ-SharePoint...</p>
                </div>
              ) : (
                <>
                  {selectedDetail.pdfUrl && (
                    <div style={{ marginBottom: '16px' }}>
                      <a
                        href={selectedDetail.pdfUrl}
                        target="_blank"
                        rel="noreferrer"
                        className={`${styles.civixBtn} ${styles.civixBtnPrimary}`}
                        style={{ display: 'inline-flex', fontSize: '13px' }}
                      >
                        <i className="fa-solid fa-file-pdf" />
                        פתח קובץ PDF שמור בספרייה
                      </a>
                    </div>
                  )}

                  <div className={styles.civixSectionTitle}>תשובות שנענו בטופס</div>
                  <div className={styles.civixAnswersList}>
                    {selectedDetail.answers.length === 0 ? (
                      <p style={{ color: 'var(--civix-muted)', fontSize: '13px' }}>אין תשובות מוקלטות ב-Smart_FormAnswers עבור טופס זה.</p>
                    ) : (
                      selectedDetail.answers.map(ans => (
                        <div key={ans.id} className={styles.civixAnswerCard}>
                          <div className={styles.qNum}>
                            {ans.isQuantitative && (
                              <span className={styles.quantHint}>
                                <i className="fa-solid fa-hashtag" /> כמותי
                              </span>
                            )}
                            שאלה #{ans.questionId}{ans.questionLabel ? ` — ${ans.questionLabel}` : ''}
                          </div>
                          {ans.answerValue
                            ? <div className={styles.qVal} dir="rtl" dangerouslySetInnerHTML={{ __html: formatCivixAnswer(ans.answerValue) }} />
                            : <div className={styles.qVal}>—</div>}
                        </div>
                      ))
                    )}
                  </div>

                  {selectedDetail.comments.length > 0 && (
                    <>
                      <div className={styles.civixSectionTitle}>הערות מנהל התוכנית</div>
                      <div className={styles.civixCommentsList}>
                        {selectedDetail.comments.map(c => (
                          <div key={c.id} className={styles.civixCommentCard}>
                            <div style={{ fontSize: '11.5px', color: 'var(--civix-muted)', marginBottom: '4px', fontWeight: 600 }}>שאלה #{c.questionId} | {c.commentBy} ({civixFormatDate(c.commentDate)})</div>
                            <div>{c.commentText}</div>
                          </div>
                        ))}
                      </div>
                    </>
                  )}
                </>
              )}
            </div>

            <div className={styles.civixModalFooter}>
              <button
                className={`${styles.civixBtn} ${styles.civixBtnExcel}`}
                onClick={() => handleEdit(selectedDetail.formRecord.id)}
              >
                <i className="fa-solid fa-pen" />
                ערוך בשאלון
              </button>
              <button
                className={`${styles.civixBtn} ${styles.civixBtnPrimary}`}
                onClick={() => setIsModalOpen(false)}
              >
                סגור
              </button>
            </div>
          </div>
        </div>
      )}

      {/* ============= DELETE CONFIRMATION ============= */}
      {deleteFormId !== null && (
        <div className={styles.civixModalOverlay} onClick={closeDeleteConfirmation} role="presentation">
          <div className={`${styles.civixModalContent} ${styles.civixDeleteModal}`} role="dialog" aria-modal="true" aria-labelledby="civix-delete-title" onClick={event => event.stopPropagation()}>
            <div className={styles.civixModalHeader}>
              <h3 id="civix-delete-title"><i className="fa-solid fa-triangle-exclamation" /> מחיקת טופס</h3>
              <button type="button" className={styles.civixModalCloseBtn} onClick={closeDeleteConfirmation} disabled={isDeleting} aria-label="סגירת חלון המחיקה">
                <i className="fa-solid fa-xmark" />
              </button>
            </div>
            <div className={styles.civixDeleteBody}>
              <p>האם למחוק את טופס מספר <strong>#{deleteFormId}</strong>?</p>
            </div>
            <div className={styles.civixModalFooter}>
              <button type="button" className={`${styles.civixBtn} ${styles.civixBtnExcel}`} onClick={closeDeleteConfirmation} disabled={isDeleting}>ביטול</button>
              <button type="button" className={`${styles.civixBtn} ${styles.civixDeleteConfirmBtn}`} onClick={() => { void confirmDelete(deleteFormId); }} disabled={isDeleting}>
                <i className={`fa-solid ${isDeleting ? 'fa-spinner fa-spin' : 'fa-trash'}`} />
                {isDeleting ? 'מוחק...' : 'מחיקה'}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* ============= TOAST ============= */}
      <div className={`${styles.civixToast} ${toast.show ? styles.civixToastShow : ''}`}>
        <i className="fa-solid fa-circle-check" />
        <span>{toast.msg}</span>
      </div>
    </div>
  );
};

export default CivixFormsManagementDashboard;
