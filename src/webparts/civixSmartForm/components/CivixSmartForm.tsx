import * as React from 'react';
import html2canvas from 'html2canvas';
import { jsPDF } from 'jspdf';
import { PeoplePicker, PrincipalType } from '@pnp/spfx-controls-react/lib/PeoplePicker';
import type { IPeoplePickerContext } from '@pnp/spfx-controls-react/lib/PeoplePicker';
import type { IPersonaProps } from '@fluentui/react/lib/Persona';
import { setRTL } from '@fluentui/react/lib/Utilities';
import styles from './CivixSmartForm.module.scss';
import type { ICivixSmartFormProps, IRepeatSectionEntry, ISavedAttachment } from './ICivixSmartFormProps';
import { StageQuestionnaire, StageOptionsContext, type IStageQuestionnaireHandle } from './StageQuestionnaire';
import { setPreviousAnswersRuntime } from './formRuntimeState';

interface ISavedStage { answers: Record<number, string>; comments: Record<number, string>; repeatEntries?: Record<number, IRepeatSectionEntry[]>; }
type ToastKind = 'success' | 'error';
interface IToast { message: string; kind: ToastKind; }
const escapeHtml = (value: string): string => value.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\n/g, '<br>');
// Rich-text answers are stored as editor HTML. Preserve only supported
// formatting when a printable document is generated.
const sanitizeRichTextForExport = (value: string): string => {
  // Conditional controls persist their toggle state and detail values as
  // "on|value|...". This is storage data, not a reader-friendly answer.
  if (value === 'on') return 'כן';
  if (value.startsWith('on|')) {
    const values = value.split('|').slice(1).filter(Boolean);
    if (values.length <= 1) return escapeHtml(values[0] || 'כן');
    return `<strong>${escapeHtml(values[0])}</strong><ol>${values.slice(1).map(detail => `<li>${detail.indexOf('<') !== -1 ? sanitizeRichTextForExport(detail) : escapeHtml(detail)}</li>`).join('')}</ol>`;
  }
  const container = document.createElement('div');
  container.innerHTML = value || '';
  const allowedTags = ['B', 'STRONG', 'I', 'EM', 'U', 'BR', 'P', 'DIV', 'UL', 'OL', 'LI'];
  const blockedTags = ['SCRIPT', 'STYLE', 'IFRAME', 'OBJECT', 'EMBED', 'LINK', 'META'];
  Array.from(container.querySelectorAll('*')).reverse().forEach(element => {
    if (blockedTags.indexOf(element.tagName) !== -1) {
      element.remove();
    } else if (allowedTags.indexOf(element.tagName) === -1) {
      element.replaceWith(...Array.from(element.childNodes));
    } else {
      Array.from(element.attributes).forEach(attribute => element.removeAttribute(attribute.name));
    }
  });
  return container.innerHTML;
};
const DEFAULT_FIRST_PAGE_HEADING = 'טופס תיעוד פרויקט';
const DEFAULT_FIRST_PAGE_INTRODUCTION = 'מוביל/ת החדשנות פותח/ת טופס פרויקט חדש וממלא/ת את השאלון הרלוונטי יחד עם איש הנתונים. בהתאם לשלבי הצוות שייבחרו למטה (ניתן לבחור יותר משלב אחד), ייפתחו אוטומטית שאלות ההמשך הרלוונטיות בלבד. בכל רגע ניתן לשמור כטיוטה ולחזור להמשיך מאוחר יותר.';
const stageLabel = (stageName: string): string => stageName || '';
const FIRST_PAGE_ONLY_QUESTION_NUMBERS = [2, 3];
const submissionPdfFileName = (authorityName: string, stageName: string, submissionDate: Date): string => {
  const safePart = (value: string): string => value.trim().replace(/[~\"#%&*:<>?\\/\\\\{|}]/g, '-').replace(/\s+/g, ' ').replace(/[. ]+$/g, '');
  // SharePoint file names cannot contain '/', so use a safe dd-MM-yyyy form.
  const date = [`0${submissionDate.getDate()}`.slice(-2), `0${submissionDate.getMonth() + 1}`.slice(-2), String(submissionDate.getFullYear())].join('-');
  return `${[safePart(authorityName), safePart(stageName), date].filter(Boolean).join(' ')}.pdf`;
};

const questionMatchesStage = (questionStage: unknown, selectedStage: string): boolean => {
  const normalise = (value: string): string => value.trim().toLocaleLowerCase();
  const selected = normalise(selectedStage);
  if (!selected) return false;
  const rawValues: unknown[] = Array.isArray(questionStage) ? questionStage : [String(questionStage || '')];
  if (rawValues.some(value => typeof value === 'string' && normalise(value) === selected)) return true;
  return rawValues.some(value => typeof value === 'string' && value.split(/;#|\r?\n|,/).some(part => normalise(part) === selected));
};

const CivixSmartForm: React.FC<ICivixSmartFormProps> = props => {
  React.useEffect(() => {
    setRTL(true);
    if (!document.getElementById('civix-smart-form-fonts')) {
      const fontLink = document.createElement('link');
      fontLink.id = 'civix-smart-form-fonts';
      fontLink.rel = 'stylesheet';
      fontLink.href = 'https://fonts.googleapis.com/css2?family=Assistant:wght@300;400;500;600;700;800&family=Heebo:wght@300;400;500;600;700;800;900&display=swap';
      document.head.appendChild(fontLink);
    }
  }, []);
  const [step, setStep] = React.useState(1);
  const previousStep = React.useRef(step);
  const firstPageHeading = props.firstPageHeading?.trim() || DEFAULT_FIRST_PAGE_HEADING;
  const firstPageIntroduction = props.firstPageIntroduction?.trim() || DEFAULT_FIRST_PAGE_INTRODUCTION;
  // An existing form belongs to its original submitter even when a different
  // permitted user later opens, edits, or exports it.
  const formSubmitterName = props.initialForm?.submitterName || props.userDisplayName || '';
  const [selectedStages, setSelectedStages] = React.useState<string[]>(props.initialForm?.teamStages.slice(0, 1) || []);
  const [authority, setAuthority] = React.useState(props.initialForm?.authority || '');
  const [municipalityUpdate, setMunicipalityUpdate] = React.useState<{ municipalityId: number; values: Record<string, string> } | undefined>();
  const [leaderLogins, setLeaderLogins] = React.useState<string[]>([]);
  const [isSaving, setIsSaving] = React.useState(false);
  const [hasUnsavedChanges, setHasUnsavedChanges] = React.useState(false);
  const [isExportingPdf, setIsExportingPdf] = React.useState(false);
  const [toast, setToast] = React.useState<IToast | null>(null);
  const [files, setFiles] = React.useState<Record<string, Record<number, File[]>>>({});
  const [savedStages, setSavedStages] = React.useState<Record<string, ISavedStage>>({});
  const savedStagesRef = React.useRef<Record<string, ISavedStage>>({});
  const questionnaireRefs = React.useRef<Record<string, IStageQuestionnaireHandle | null>>({});
  const hasUserSelectedAuthority = React.useRef(false);
  const toastTimer = React.useRef<number | undefined>(undefined);
  React.useEffect(() => {
    let cancelled = false;
    if (!authority || !props.loadPreviousAnswers) {
      setPreviousAnswersRuntime({});
      window.dispatchEvent(new CustomEvent('civix-previous-answers-changed'));
      return () => { cancelled = true; };
    }
    void props.loadPreviousAnswers(authority, selectedStages).then(answers => {
      if (!cancelled) {
        setPreviousAnswersRuntime(answers || {});
        window.dispatchEvent(new CustomEvent('civix-previous-answers-changed'));
      }
    }).catch(() => {
      if (!cancelled) {
        setPreviousAnswersRuntime({});
        window.dispatchEvent(new CustomEvent('civix-previous-answers-changed'));
      }
    });
    return () => { cancelled = true; };
  }, [authority, props.initialForm, props.loadPreviousAnswers, selectedStages]);
  // SPFx can render once while list data is loading. Synchronise the form shell
  // when an existing form is subsequently supplied through ?formId=.
  React.useEffect(() => {
    if (!props.initialForm) return;
    // A draft can finish loading just after the user makes their first choice.
    // Do not let that late hydration replace the choice the user just made.
    if (!hasUserSelectedAuthority.current) setAuthority(props.initialForm.authority);
    setSelectedStages(props.initialForm.teamStages.slice(0, 1));
    setLeaderLogins(props.initialForm.leaderEmails);
  }, [props.initialForm]);
  React.useEffect(() => () => { if (toastTimer.current) window.clearTimeout(toastTimer.current); }, []);
  // Each step is rendered in the same page, so changing steps otherwise keeps
  // the browser at the old button position near the bottom of the form.
  // SharePoint may scroll its content region instead of window, so reset both.
  React.useEffect(() => {
    if (previousStep.current !== step) {
      window.requestAnimationFrame(() => {
        const options: ScrollToOptions = { top: 0, left: 0, behavior: 'auto' };
        window.scrollTo(options);
        document.documentElement.scrollTo(options);
        document.body.scrollTo(options);
        (document.querySelector('div[data-automation-id="contentScrollRegion"]') as HTMLElement | null)?.scrollTo(options);
      });
      previousStep.current = step;
    }
  }, [step]);
  const stages = props.teamStages || [];
  const questionsForPdfStage = (stageName: string): import('./QuestionRenderer').IQuestionConfig[] => props.questions
    .filter(question => FIRST_PAGE_ONLY_QUESTION_NUMBERS.indexOf(question.QuestionNumber) === -1 && ['people', 'authority', 'stage'].indexOf(question.AnswerType) === -1)
    .filter(question => !(question.AnswerType === 'static' && question.QuestionLabel.trim().toLowerCase() === 'section' && !question.HelpText?.trim()))
    .filter(question => questionMatchesStage(question.Stage, stageName))
    .sort((a, b) => a.SortOrder - b.SortOrder);

  const onLeadersChanged = (people: IPersonaProps[]): void => setLeaderLogins(people.map(person => String(person.id || person.secondaryText || '')).filter(Boolean));
  const showToast = (message: string, kind: ToastKind): void => {
    setToast({ message, kind });
    if (toastTimer.current) window.clearTimeout(toastTimer.current);
    toastTimer.current = window.setTimeout(() => setToast(null), 5000);
  };
  const toggleStage = (value: string): void => setSelectedStages([value]);
  // Some SharePoint page hosts dispatch the native input event before React's
  // change event on the first select interaction. Keep the controlled value in
  // sync from either event so the first authority choice is not reset.
  const updateAuthority = (value: string): void => {
    hasUserSelectedAuthority.current = true;
    setAuthority(value);
    setMunicipalityUpdate(undefined);
  };
  const [attachmentsByStage, setAttachmentsByStage] = React.useState<Record<string, Record<number, ISavedAttachment[]>>>(() => props.initialForm?.attachmentsByStage || {});
  React.useEffect(() => {
    if (props.initialForm?.attachmentsByStage) setAttachmentsByStage(props.initialForm.attachmentsByStage);
  }, [props.initialForm?.attachmentsByStage]);
  const handleDeleteSavedAttachment = async (stageName: string, questionNumber: number, attachment: ISavedAttachment): Promise<void> => {
    setAttachmentsByStage(current => ({
      ...current,
      [stageName]: {
        ...(current[stageName] || {}),
        [questionNumber]: (current[stageName]?.[questionNumber] || []).filter(item => item.url !== attachment.url && item.name !== attachment.name)
      }
    }));
    if (props.initialForm?.attachmentsByStage?.[stageName]?.[questionNumber]) {
      props.initialForm.attachmentsByStage[stageName][questionNumber] =
        props.initialForm.attachmentsByStage[stageName][questionNumber].filter(item => item.url !== attachment.url && item.name !== attachment.name);
    }
    await props.onDeleteSavedAttachment?.(attachment);
  };
  const handleRenameSavedAttachment = async (stageName: string, questionNumber: number, attachment: ISavedAttachment, name: string): Promise<ISavedAttachment> => {
    const renamed = await props.onRenameSavedAttachment?.(attachment, name) || { ...attachment, name };
    const replace = (items: ISavedAttachment[] = []): ISavedAttachment[] => items.map(item => item.url === attachment.url ? renamed : item);
    setAttachmentsByStage(current => ({ ...current, [stageName]: { ...(current[stageName] || {}), [questionNumber]: replace(current[stageName]?.[questionNumber]) } }));
    if (props.initialForm?.attachmentsByStage?.[stageName]?.[questionNumber]) props.initialForm.attachmentsByStage[stageName][questionNumber] = replace(props.initialForm.attachmentsByStage[stageName][questionNumber]);
    return renamed;
  };
  const saveStage = async (activeStage: string, answers: Record<number, string>, comments: Record<number, string>, status: 'Draft' | 'Submitted', repeatEntries?: Record<number, IRepeatSectionEntry[]>): Promise<void> => { await props.onSave({ answers, comments, activeStage, teamStages: selectedStages, authority, files: files[activeStage] || {}, leaderLogins, municipalityUpdate, status, repeatEntries }); const savedStage = { answers, comments, repeatEntries }; savedStagesRef.current = { ...savedStagesRef.current, [activeStage]: savedStage }; setSavedStages(current => ({ ...current, [activeStage]: savedStage })); setHasUnsavedChanges(false); };
  const confirmNavigation = (event: React.MouseEvent<HTMLAnchorElement>): void => {
    if (!hasUnsavedChanges) return;
    if (!window.confirm('יש לך שינויים שלא נשמרו. האם לפתוח דף חדש בכל זאת?')) event.preventDefault();
  };
  const questionnaireDashboardUrl = props.questionnaireDashboardUrl?.trim()
    ? `${props.questionnaireDashboardUrl.trim()}${props.questionnaireDashboardUrl.indexOf('?') >= 0 ? '&' : '?'}currentuser=${encodeURIComponent(props.userDisplayName || '')}`
    : '';
  type IPdfAttachment = { name: string; description?: string; url?: string };
  const attachmentFilesByQuestion = (savedAttachments?: Record<number, ISavedAttachment[]>, selectedFiles?: Record<number, File[]>): Record<number, IPdfAttachment[]> => Array.from(new Set([...Object.keys(savedAttachments || {}), ...Object.keys(selectedFiles || {})])).map(Number).reduce<Record<number, IPdfAttachment[]>>((result, questionNumber) => {
    result[questionNumber] = [...(savedAttachments?.[questionNumber] || []).map(file => ({ name: file.name, description: file.description, url: file.url })), ...(selectedFiles?.[questionNumber] || []).map(file => ({ name: (file as unknown as { effectiveName?: string }).effectiveName || file.name, description: (file as File & { description?: string }).description, url: (file as File & { uploadedUrl?: string }).uploadedUrl }))];
    return result;
  }, {});
  const attachmentFilesForQuestion = (questionNumber: number, questionLabel: string, attachmentFiles: Record<number, IPdfAttachment[]>): IPdfAttachment[] => Object.keys(attachmentFiles).map(Number).filter(attachmentQuestionNumber => {
    if (attachmentQuestionNumber === questionNumber) return true;
    return props.questions.filter(question => question.QuestionNumber === attachmentQuestionNumber)[0]?.QuestionLabel === questionLabel;
  }).reduce<IPdfAttachment[]>((filesForQuestion, attachmentQuestionNumber) => filesForQuestion.concat(attachmentFiles[attachmentQuestionNumber]), []);
  // File names often combine Latin letters, digits, underscores and brackets.
  // Isolate them from the RTL document so their punctuation is never reordered.
  const attachmentPdfFileName = (file: IPdfAttachment): string => `<span class="attachmentFileName" dir="ltr">${file.url ? `<a class="attachmentLink" href="${escapeHtml(file.url)}">${escapeHtml(file.name)}</a>` : escapeHtml(file.name)}</span>`;
  const renderAttachmentPdfValue = (files: IPdfAttachment[]): string => files.length ? `<div class="attachments"><strong>Attachments:</strong><br>${files.map(file => `${attachmentPdfFileName(file)}${file.description ? ` — ${escapeHtml(file.description)}` : ''}`).join('<br>')}</div>` : '';
  const renderAttachmentPdfRows = (savedAttachments?: Record<number, ISavedAttachment[]>, selectedFiles?: Record<number, File[]>, mergedQuestionNumbers: Set<number> = new Set<number>()): string => {
    const attachmentFiles = attachmentFilesByQuestion(savedAttachments, selectedFiles);
    return Object.keys(attachmentFiles).map(questionNumber => {
    const files = attachmentFiles[Number(questionNumber)];
    if (mergedQuestionNumbers.has(Number(questionNumber))) return '';
    if (!files.length) return '';
    const question = props.questions.filter(item => item.QuestionNumber === Number(questionNumber))[0];
    return `<tr><td class="q">${escapeHtml(question?.QuestionLabel || `Question ${questionNumber}`)}</td><td class="a">${files.map(file => `${attachmentPdfFileName(file)}${file.description ? ` — ${escapeHtml(file.description)}` : ''}`).join('<br>')}</td></tr>`;
    }).join('');
  };
  const formatAnswerForExport = (questionNumber: number, value: string): string => {
    const question = props.questions.filter(item => item.QuestionNumber === questionNumber)[0];
    const answerType = question?.AnswerType || '';
    if (answerType.indexOf('switch') !== 0) return sanitizeRichTextForExport(value || '—');
    const parts = (value || '').split('|');
    if (['off', 'no', 'false', '0', 'לא'].indexOf(parts[0].trim().toLocaleLowerCase()) >= 0) return 'לא';
    if (parts[0] !== 'on') return '—';
    const details = parts.slice(1).filter(Boolean);
    if (answerType === 'switch') return 'כן';
    if (answerType === 'switch_num_multi') {
      const count = details.shift() || '0';
      return `<strong>${escapeHtml(count)}</strong>${details.length ? `<ol>${details.map(detail => `<li>${detail.indexOf('<') !== -1 ? sanitizeRichTextForExport(detail) : escapeHtml(detail)}</li>`).join('')}</ol>` : ''}`;
    }
    return details.length ? details.map(detail => escapeHtml(detail)).join('<br>') : 'כן';
  };
  const renderRepeatPdfRows = (repeatEntries?: Record<number, IRepeatSectionEntry[]>): string => Object.keys(repeatEntries || {}).map(triggerNumber => (repeatEntries?.[Number(triggerNumber)] || []).map((entry, entryIndex) => {
    const heading = `<tr class="repeatHead"><td colspan="2">פעולה נוספת #${entry.instanceNumber || entryIndex + 1}</td></tr>`;
    const attachmentFiles = attachmentFilesByQuestion(entry.attachments, entry.files);
    const mergedQuestionNumbers = new Set(Object.keys(entry.answers || {}).map(Number));
    const answerQuestionLabels = new Set(Object.keys(entry.answers || {}).map(questionNumber => props.questions.filter(question => question.QuestionNumber === Number(questionNumber))[0]?.QuestionLabel).filter((label): label is string => !!label));
    Object.keys(attachmentFiles).map(Number).forEach(questionNumber => {
      const attachmentQuestion = props.questions.filter(question => question.QuestionNumber === questionNumber)[0];
      if (attachmentQuestion && answerQuestionLabels.has(attachmentQuestion.QuestionLabel)) mergedQuestionNumbers.add(questionNumber);
    });
    const answers = Object.keys(entry.answers || {}).map(questionNumber => {
      const question = props.questions.filter(item => item.QuestionNumber === Number(questionNumber))[0];
      return `<tr><td class="q">${escapeHtml(question?.QuestionLabel || `Question ${questionNumber}`)}</td><td class="a">${sanitizeRichTextForExport(entry.answers[Number(questionNumber)] || '—')}${renderAttachmentPdfValue(attachmentFilesForQuestion(Number(questionNumber), question?.QuestionLabel || '', attachmentFiles))}</td></tr>`;
    }).join('');
    return `${heading}${answers}${renderAttachmentPdfRows(entry.attachments, entry.files, mergedQuestionNumbers)}`;
  }).join('')).join('');
  const generateSubmissionPdf = async (fileName: string): Promise<File> => {
    const sections = selectedStages.map(stageName => {
      const saved = savedStagesRef.current[stageName] || { answers: {}, comments: {} };
      const attachmentFiles = attachmentFilesByQuestion(props.initialForm?.attachmentsByStage[stageName], files[stageName]);
      const stageQuestions = questionsForPdfStage(stageName);
      const mergedQuestionNumbers = new Set(stageQuestions.map(question => question.QuestionNumber));
      const stageQuestionLabels = new Set(stageQuestions.map(question => question.QuestionLabel));
      Object.keys(attachmentFiles).map(Number).forEach(questionNumber => {
        const attachmentQuestion = props.questions.filter(question => question.QuestionNumber === questionNumber)[0];
        if (attachmentQuestion && stageQuestionLabels.has(attachmentQuestion.QuestionLabel)) mergedQuestionNumbers.add(questionNumber);
      });
      const rows = stageQuestions.map(question => {
        const answer = saved.answers[question.QuestionNumber] || '';
        const comment = saved.comments[question.QuestionNumber];
        const answerHtml = answer.trim() ? formatAnswerForExport(question.QuestionNumber, answer) : '';
        return `<tr><td>${escapeHtml(question.QuestionLabel || `Question ${question.QuestionNumber}`)}</td><td class="a">${answerHtml}${comment ? `<div class="comment">הערה: ${escapeHtml(comment)}</div>` : ''}${renderAttachmentPdfValue(attachmentFilesForQuestion(question.QuestionNumber, question.QuestionLabel, attachmentFiles))}</td></tr>`;
      }).join('');
      const repeatRows = renderRepeatPdfRows(saved.repeatEntries);
      const attachmentRows = renderAttachmentPdfRows(props.initialForm?.attachmentsByStage[stageName], files[stageName], mergedQuestionNumbers);
      const content = `${rows}${repeatRows}${attachmentRows}`;
      return `<section><h2>${escapeHtml(stageLabel(stageName))}</h2>${content ? `<table>${content}</table>` : '<p class="empty">לא הוזנו נתונים לשלב זה.</p>'}</section>`;
    }).join('') || '<p>לא נמצאו נתונים לייצוא.</p>';
    const source = document.createElement('div');
    source.dir = 'rtl';
    source.lang = 'he';
    source.style.cssText = 'position:absolute;left:-10000px;top:0;width:794px;padding:36px 40px;background:#fff;color:#0a0a0a;font-family:Heebo,Assistant,Arial,sans-serif;direction:rtl;';
    source.innerHTML = `<style>h1{font-size:25px;margin:0 0 12px;text-align:right}h2{font-size:15px;background:#f1f0e8;border-right:4px solid #00ff73;border-radius:6px;padding:8px 12px;margin:22px 0 10px}table{width:100%;border-collapse:collapse;font-size:12px}td{border:1px solid #e5e2d6;padding:8px 12px;vertical-align:top;line-height:1.6}td:first-child{width:44%;font-weight:700;background:#faf9f1}.comment{margin-top:8px;padding-top:8px;border-top:1px solid #e5e2d6;font-size:11px}.meta{width:100%;font-size:12px;line-height:1.7;color:#6b6b6b;text-align:right}.meta>div{display:flex;justify-content:space-between;align-items:center;text-align:right}.meta .value{font-weight:700;color:#0a0a0a}.head{border-bottom:3px solid #00ff73;padding-bottom:16px;text-align:right}</style><div class="head"><h1>טופס תיעוד פרויקט</h1><div class="meta"><div><span>רשות:</span><b class="value">${escapeHtml(authority || '—')}</b></div><div><span>שלבים:</span><b class="value">${escapeHtml(selectedStages.map(stageLabel).join(', ') || '—')}</b></div><div><span>תאריך:</span><b class="value">${new Date().toLocaleDateString('he-IL')}</b></div><div><span>ממלא הטופס:</span><b class="value">${escapeHtml(formSubmitterName || '—')}</b></div></div></div>${sections}`;
    document.body.appendChild(source);
    source.querySelectorAll<HTMLElement>('.attachmentFileName').forEach(element => {
      element.style.direction = 'ltr';
      element.style.unicodeBidi = 'isolate';
    });
    // Answers may contain pasted text without spaces. Constrain the exported
    // table columns and wrap those long strings inside their own cell.
    const tableWrapStyle = document.createElement('style');
    tableWrapStyle.textContent = 'table{table-layout:fixed}td{overflow-wrap:anywhere;word-break:break-word;white-space:pre-wrap}';
    source.appendChild(tableWrapStyle);
    source.querySelectorAll('.comment').forEach(comment => { (comment as HTMLElement).style.fontWeight = '700'; });
    try {
      const pdf = new jsPDF({ orientation: 'p', unit: 'pt', format: 'a4' });
      const margin = 28;
      const pageWidth = pdf.internal.pageSize.getWidth() - margin * 2;
      const pageHeight = pdf.internal.pageSize.getHeight() - margin * 2;
      if (document.fonts) await document.fonts.ready;
      const sourceTop = source.getBoundingClientRect().top;
      const canvas = await html2canvas(source, { backgroundColor: '#ffffff', scale: 2, useCORS: true });
      // Do not slice a single image at fixed heights: that can cut a question
      // in two. Instead, end every PDF page at the start of a table row and
      // compose a separate image for that page with top/bottom breathing room.
      const sourceWidth = source.getBoundingClientRect().width;
      const sourceLeft = source.getBoundingClientRect().left;
      const canvasScale = canvas.width / sourceWidth;
      const pageImageHeight = Math.round(pageHeight * canvas.width / pageWidth);
      // Keep the content inset at exactly 15 CSS pixels on every page.
      const insetPixels = Math.round(15 * canvasScale);
      const maxContentHeight = (pageImageHeight - insetPixels * 2) / canvasScale;
      const rows = Array.from(source.querySelectorAll('tr')).map(row => {
        const rect = row.getBoundingClientRect();
        return { top: rect.top - sourceTop, bottom: rect.bottom - sourceTop };
      }).sort((a, b) => a.top - b.top);
      // A row is normally kept whole. For a row taller than a page, collect
      // visual text-line endings so its continuation never cuts a line in half.
      const lineBreaks: number[] = [];
      const textWalker = document.createTreeWalker(source, NodeFilter.SHOW_TEXT);
      let textNode: Node | null;
      while ((textNode = textWalker.nextNode())) {
        if (!textNode.textContent?.trim()) continue;
        const range = document.createRange();
        range.selectNodeContents(textNode);
        Array.from(range.getClientRects()).forEach(rect => lineBreaks.push(rect.bottom - sourceTop + 2));
      }
      lineBreaks.sort((a, b) => a - b);
      const pageCanvas = document.createElement('canvas');
      pageCanvas.width = canvas.width;
      pageCanvas.height = pageImageHeight;
      const pageContext = pageCanvas.getContext('2d');
      if (!pageContext) throw new Error('Unable to prepare PDF pages.');
      let sourceOffset = 0;
      let pageNumber = 0;
      const sourceHeightTotal = canvas.height / canvasScale;
      const attachmentLinks = Array.from(source.querySelectorAll<HTMLAnchorElement>('a.attachmentLink')).reduce<Array<{ url: string; left: number; top: number; right: number; bottom: number }>>((links, link) => links.concat(Array.from(link.getClientRects()).map(rect => ({ url: new URL(link.href, window.location.origin).href, left: rect.left - sourceLeft, top: rect.top - sourceTop, right: rect.right - sourceLeft, bottom: rect.bottom - sourceTop }))), []);
      while (sourceOffset < sourceHeightTotal) {
        const sourceLimit = sourceOffset + maxContentHeight;
        const firstRowThatDoesNotFit = rows.find(row => row.top >= sourceOffset - 0.5 && row.bottom > sourceLimit);
        let nextOffset: number;
        if (!firstRowThatDoesNotFit) {
          nextOffset = sourceHeightTotal;
        } else if (firstRowThatDoesNotFit.top > sourceOffset + 0.5) {
          // Move a normal row in full to the next page.
          nextOffset = firstRowThatDoesNotFit.top;
        } else {
          // This one row is taller than a page: continue only after a fully
          // rendered text line, preserving the original text size.
          const safeLineBreaks = lineBreaks.filter(bottom => bottom > sourceOffset + 4 && bottom <= sourceLimit);
          nextOffset = safeLineBreaks.length ? safeLineBreaks[safeLineBreaks.length - 1] : Math.min(sourceLimit, sourceHeightTotal);
        }
        const sourceHeight = Math.max(1, Math.round((nextOffset - sourceOffset) * canvasScale));
        pageContext.fillStyle = '#ffffff';
        pageContext.fillRect(0, 0, pageCanvas.width, pageCanvas.height);
        pageContext.drawImage(canvas, 0, Math.round(sourceOffset * canvasScale), canvas.width, sourceHeight, 0, insetPixels, canvas.width, sourceHeight);
        if (pageNumber > 0) pdf.addPage();
        pdf.addImage(pageCanvas.toDataURL('image/jpeg', 0.85), 'JPEG', margin, margin, pageWidth, pageHeight, undefined, 'FAST');
        const pdfScale = pageWidth / sourceWidth;
        attachmentLinks.forEach(link => {
          const top = Math.max(link.top, sourceOffset);
          const bottom = Math.min(link.bottom, nextOffset);
          if (bottom <= top || link.right <= link.left) return;
          pdf.link(margin + link.left * pdfScale, margin + (insetPixels / canvasScale + top - sourceOffset) * pdfScale, (link.right - link.left) * pdfScale, (bottom - top) * pdfScale, { url: link.url });
        });
        sourceOffset = nextOffset;
        pageNumber += 1;
      }
      return new File([pdf.output('blob')], fileName, { type: 'application/pdf' });
    } finally {
      source.remove();
    }
  };
  const highlightAndScroll = (target: HTMLElement | null): void => {
    const field = target?.closest(`.${styles.field}`) as HTMLElement | null;
    if (!field) return;
    field.classList.remove(styles.validationError);
    void field.offsetWidth;
    field.classList.add(styles.validationError);
    field.scrollIntoView({ behavior: 'smooth', block: 'center' });
    target?.focus();
  };
  const validateAuthority = (): boolean => { if (authority.trim()) return true; showToast('יש לבחור רשות לפני המעבר לשאלון.', 'error'); highlightAndScroll(document.getElementById('authority')); return false; };
  const saveGeneralDetailsDraft = async (): Promise<void> => saveStage('', {}, {}, 'Draft');
  const saveGeneralDraft = (): void => { void (async () => { setIsSaving(true); try { await saveGeneralDetailsDraft(); showToast('הטיוטה נשמרה בהצלחה.', 'success'); } catch (error) { showToast(`שמירת הטופס נכשלה: ${error instanceof Error ? error.message : 'אירעה שגיאה בלתי צפויה.'}`, 'error'); } finally { setIsSaving(false); } })(); };
  const saveQuestionnaireDraft = (): void => { void (async () => { setIsSaving(true); try { await saveGeneralDetailsDraft(); await Promise.all(selectedStages.map(stageName => questionnaireRefs.current[stageName]?.saveDraft())); showToast('הטיוטה נשמרה בהצלחה.', 'success'); } catch (error) { showToast(`שמירת הטופס נכשלה: ${error instanceof Error ? error.message : 'אירעה שגיאה בלתי צפויה.'}`, 'error'); } finally { setIsSaving(false); } })(); };
  const submitQuestionnaire = (): void => { const handles = selectedStages.map(stageName => questionnaireRefs.current[stageName]).filter((handle): handle is IStageQuestionnaireHandle => !!handle); if (!handles.every(handle => handle.validate())) { showToast('יש למלא את כל שדות החובה המסומנים בכוכבית לפני השליחה.', 'error'); return; } void (async () => { setIsSaving(true); try { const submissionDate = new Date(); await Promise.all(handles.map(handle => handle.submit())); const stageName = selectedStages.join(', '); await props.onSubmitPdf(await generateSubmissionPdf(submissionPdfFileName(authority, stageName, submissionDate)), stageName, authority, submissionDate.toISOString()); showToast('כל שלבי הטופס נשמרו ונשלחו בהצלחה.', 'success'); setStep(3); } catch (error) { showToast(`שמירת הטופס נכשלה: ${error instanceof Error ? error.message : 'אירעה שגיאה בלתי צפויה.'}`, 'error'); } finally { setIsSaving(false); } })(); };
  const continueToQuestionnaire = (): void => { if (props.isQuestionsLoading) return; if (!validateAuthority()) return; if (!selectedStages.length) { highlightAndScroll(document.querySelector(`.${styles.checkList}`)); return; } setStep(2); };
  const exportPdf = (): void => {
    // Open the window in the click event so popup blockers do not reject it,
    // then yield once to let the existing web-part loader render.
    const printWindow = window.open('', '_blank');
    if (!printWindow) { showToast('יש לאפשר חלונות קופצים כדי לייצא PDF.', 'error'); return; }
    setIsExportingPdf(true);
    void (async () => {
      await new Promise<void>(resolve => window.requestAnimationFrame(() => resolve()));
      try {
        const sections = selectedStages.map(savedStage => {
          const saved = savedStages[savedStage] || { answers: {}, comments: {} };
          const rows = questionsForPdfStage(savedStage).map(question => {
            const answer = saved.answers[question.QuestionNumber] || '';
            const comment = saved.comments[question.QuestionNumber];
            const answerHtml = answer.trim() ? formatAnswerForExport(question.QuestionNumber, answer) : '';
            return `<tr><td class="q">${escapeHtml(question.QuestionLabel || `Question ${question.QuestionNumber}`)}</td><td class="a">${answerHtml}${comment ? `<div class="comment">הערה: ${escapeHtml(comment)}</div>` : ''}</td></tr>`;
          }).join('');
          const repeatRows = renderRepeatPdfRows(saved.repeatEntries);
          const attachmentRows = renderAttachmentPdfRows(props.initialForm?.attachmentsByStage[savedStage], files[savedStage]);
          const content = `${rows}${repeatRows}${attachmentRows}`;
          return `<section><h2>${escapeHtml(stageLabel(savedStage))}</h2>${content ? `<table>${content}</table>` : '<p class="empty">לא הוזנו נתונים לשלב זה.</p>'}</section>`;
        }).join('') || '<section><p>לא נמצאו נתונים לייצוא.</p></section>';
        const today = new Date().toLocaleDateString('he-IL');
        printWindow.document.write(`<!doctype html><html lang="he" dir="rtl"><head><meta charset="UTF-8"><title>civix - טופס תיעוד פרויקט</title><link href="https://fonts.googleapis.com/css2?family=Heebo:wght@400;600;700;800&display=swap" rel="stylesheet"><style>*{box-sizing:border-box}body{font-family:Heebo,Arial,sans-serif;color:#0a0a0a;margin:0;padding:36px 40px;direction:rtl}.brand{font-size:12px;letter-spacing:.14em;color:#6b6b6b;font-weight:700;margin-bottom:6px;text-align:right}.head{border-bottom:3px solid #00ff73;padding-bottom:16px;margin-bottom:20px;text-align:right}.head h1{margin:0 0 12px;font-size:25px;font-weight:800;text-align:right}.meta{width:100%;font-size:12.5px;line-height:1.75;color:#6b6b6b;text-align:right}.meta>div{display:flex;justify-content:space-between;align-items:center;text-align:right}.meta b{color:#0a0a0a}section{margin-top:22px;break-inside:auto}h2{font-size:15px;margin:0 0 10px;background:#f1f0e8;border-right:4px solid #00ff73;border-radius:6px;padding:8px 12px}table{width:100%;border-collapse:collapse;font-size:12.5px}td{border:1px solid #e5e2d6;padding:8px 12px;vertical-align:top;line-height:1.6}.q{width:44%;font-weight:700;background:#faf9f1}.a{white-space:pre-wrap}.comment{margin-top:8px;padding-top:8px;border-top:1px solid #e5e2d6;color:#444;font-size:11.5px}.foot{margin-top:28px;padding-top:12px;border-top:1px solid #e5e2d6;text-align:center;color:#9a9a9a;font-size:11px}@media print{body{padding:0}tr{break-inside:avoid}}</style></head><body><div class="brand">CIVIX · SMART FORM · תיעוד פרויקט</div><div class="head"><h1>טופס תיעוד פרויקט</h1><div class="meta"><div><span>רשות:</span><b>${escapeHtml(authority || '—')}</b></div><div><span>שלבים:</span><b>${escapeHtml(selectedStages.join(', ') || '—')}</b></div><div><span>תאריך ייצוא:</span><b>${today}</b></div><div><span>ממלא הטופס:</span><b>${escapeHtml(formSubmitterName || '—')}</b></div></div></div>${sections}<div class="foot">הופק ממערכת השאלונים של civix · בחרו “שמירה כ-PDF” בחלון ההדפסה</div></body></html>`);
        printWindow.document.close();
        Array.from(printWindow.document.querySelectorAll('.comment')).forEach(comment => { (comment as HTMLElement).style.fontWeight = '700'; });
        // The document (including its web font) is now ready before the print
        // dialog is opened, so the loader remains visible for the full wait.
        if (printWindow.document.fonts) await printWindow.document.fonts.ready;
        printWindow.focus();
        printWindow.print();
      } catch (error) {
        printWindow.close();
        showToast(`ייצוא ה-PDF נכשל: ${error instanceof Error ? error.message : 'אירעה שגיאה בלתי צפויה.'}`, 'error');
      } finally {
        setIsExportingPdf(false);
      }
    })();
  };
  const startNewForm = (): void => {
    const url = new URL(window.location.href);
    url.searchParams.delete('formId');
    window.location.assign(url.toString());
  };

  const pageOne = <div className={styles.panel}><div className={styles.stepHeader}><div className={styles.eyebrow}><span>1</span>פרטים כלליים</div><h1 className={styles.stepTitle}>{firstPageHeading}</h1><p className={styles.stepIntro}>{firstPageIntroduction}</p></div><div className={styles.formGrid}>
    <div className={styles.field}><label>שם מלא:</label><input className={styles.input} value={props.initialForm?.submitterName || props.userDisplayName || ''} readOnly /></div>
    <div className={styles.field}><label>מייל של ממלא הטופס:</label><input className={styles.input} type="email" value={props.initialForm?.submitterEmail || props.userEmail || ''} readOnly /></div>
    <div className={styles.field}><label htmlFor="leaders">שמות המלווים:</label><PeoplePicker key={props.initialForm?.leaderEmails.join('|') || 'new-form'} context={props.peoplePickerContext as IPeoplePickerContext} personSelectionLimit={20} principalTypes={[PrincipalType.User]} resolveDelay={300} suggestionsLimit={10} showtooltip={true} placeholder="חיפוש ובחירת משתמשים" defaultSelectedUsers={props.initialForm?.leaderEmails || []} onChange={onLeadersChanged} peoplePickerCntrlclassName={styles.peoplePicker} /></div>
    <div className={styles.field}><label htmlFor="authority">שם הרשות: <span className={styles.requiredIndicator} aria-hidden="true">*</span></label><div className={styles.selectWrap}><select key={authority || 'unselected-authority'} id="authority" className={`${styles.select} ${authority ? '' : styles.selectPlaceholder}`} value={authority} onInput={event => updateAuthority(event.currentTarget.value)} onChange={event => updateAuthority(event.currentTarget.value)} onBlur={event => updateAuthority(event.currentTarget.value)}><option value="" disabled>בחירת רשות</option>{props.municipalities.map(value => <option key={value} value={value}>{value}</option>)}</select><span className={styles.selectIcon}>⌄</span></div></div>
    <div className={styles.field}><label>באיזה שלב הצוות? <span className={styles.requiredIndicator} aria-hidden="true">*</span></label><div className={styles.checkList}>{stages.map(value => <label className={styles.check} key={value}><input type="radio" name="teamStage" checked={selectedStages[0] === value} onChange={() => toggleStage(value)} /><span className={styles.box}>✓</span><span>{stageLabel(value)}</span></label>)}</div></div>
  </div><footer className={styles.navigation}><div className={styles.navigationRight}><button type="button" className={styles.draft} disabled={isSaving} onClick={saveGeneralDraft}><span className={styles.draftIcon}>▣</span> שמירה כטיוטה</button></div><div className={styles.navigationLeft}><button type="button" className={styles.next} disabled={props.isQuestionsLoading} onClick={continueToQuestionnaire}>{props.isQuestionsLoading ? 'טוען שאלות...' : <>המשך לשאלון השלב <span>←</span></>}</button></div></footer></div>;
  const questionnaire = <div className={styles.panel}><div className={styles.stepHeader}><div className={styles.eyebrow}><span>2</span>שאלון השלבים</div><h1 className={styles.stepTitle}>שאלוני השלבים שנבחרו</h1><p className={styles.stepIntro}>השאלות הבאות מחולקות לפי שלבי הצוות שנבחרו. כל שלב מוצג במלואו, לפי הסדר שנבחר, וניתן לשמור או לשלוח את כל השלבים יחד.</p></div><div className={styles.navigation}><div className={styles.navigationLeft}><button type="button" className={styles.back} onClick={() => setStep(1)}>חזרה</button></div></div>{selectedStages.map(stageName => <section className={styles.stageQuestionSection} key={stageName}><h2 className={styles.stageQuestionHeading}>{stageLabel(stageName)}</h2><StageQuestionnaire ref={handle => { questionnaireRefs.current[stageName] = handle; }} selectedStage={stageName} questions={props.questions} municipalities={props.municipalityDetails} authorityValue={authority} canComment={props.canComment} initialAnswers={props.initialForm?.answersByStage[stageName]} initialComments={props.initialForm?.commentsByStage[stageName]} initialRepeatEntries={props.initialForm?.repeatEntriesByStage?.[stageName]} isReadOnly={props.initialForm?.isReadOnly} onSave={(answers, comments, status, repeatEntries) => saveStage(stageName, answers, comments, status, repeatEntries)} onFilesSelected={(questionNumber, selectedFiles) => setFiles(current => ({ ...current, [stageName]: { ...(current[stageName] || {}), [questionNumber]: selectedFiles } }))} onMunicipalityChange={(municipalityId, values) => setMunicipalityUpdate(current => ({ municipalityId, values: { ...(current?.municipalityId === municipalityId ? current.values : {}), ...values } }))} savedAttachments={attachmentsByStage[stageName]} onDeleteSavedAttachment={handleDeleteSavedAttachment} onRenameSavedAttachment={handleRenameSavedAttachment} /></section>)}<footer className={styles.navigation}><div className={styles.navigationRight}><button type="button" className={styles.draft} disabled={isSaving} onClick={saveQuestionnaireDraft}><span className={styles.draftIcon}>▣</span> שמירה כטיוטה</button></div><div className={styles.navigationLeft}><button type="button" className={styles.back} onClick={() => setStep(1)}>חזרה</button><button type="button" className={styles.next} disabled={isSaving} onClick={submitQuestionnaire}>סיום ושליחה <span>←</span></button></div></footer></div>;
  const submittedAt = new Date().toLocaleDateString('he-IL');
  const done = <div className={`${styles.panel} ${styles.thanks}`} dir="rtl" lang="he"><div className={styles.thanksTick}>✓</div><h1>הטופס נשלח בהצלחה</h1><p>הטופס נשמר במערכת. קבצים שצורפו לשאלות הועלו לספריית המסמכים של SharePoint.</p><div className={styles.doneTags}><span>שלב: <b>{selectedStages.map(stageLabel).join(', ') || '—'}</b></span><span>רשות: <b>{authority || '—'}</b></span></div><div className={styles.doneMeta}><div><i>◷</i><small>תאריך העלאה</small><strong>{submittedAt}</strong></div><div><i>◉</i><small>נוצר ע״י</small><strong>{formSubmitterName || '—'}</strong></div><div><i>✎</i><small>השתנה לאחרונה ע״י</small><strong>{props.userDisplayName || '—'}</strong></div></div><div className={styles.doneActions}><button type="button" className={styles.next} disabled={isExportingPdf} onClick={exportPdf}><span className={styles.donePdfIcon} aria-hidden="true" />הורדת PDF</button><button type="button" className={styles.draft} disabled={isExportingPdf} onClick={startNewForm}><span className={styles.donePlusIcon} aria-hidden="true">+</span>טופס חדש</button></div></div>;
  const railSteps = [
    { number: 1, label: 'שלב 1', name: 'פרטים כלליים' },
    { number: 2, label: 'שלב 2', name: 'שאלון השלב' },
    { number: 3, label: 'שלב 3', name: 'סיכום ושליחה' }
  ];
  const progressWidth = `${(step / railSteps.length) * 100}%`;
  return <section className={styles.civixSmartForm} dir="rtl" onInputCapture={() => setHasUnsavedChanges(true)} onChangeCapture={() => setHasUnsavedChanges(true)}>
    {(isSaving || isExportingPdf) && <div className={styles.savingOverlay} role="status" aria-live="polite"><div className={styles.savingCard}><span className={styles.savingSpinner} aria-hidden="true" /><strong>{isExportingPdf ? 'מכין את ה‑PDF...' : 'שומר את הטופס...'}</strong><span>אנא המתן/י רגע</span></div></div>}
    {toast && <div className={`${styles.toast} ${toast.kind === 'success' ? styles.toastSuccess : styles.toastError}`} role="status" aria-live="polite"><span className={styles.toastIcon} aria-hidden="true">{toast.kind === 'success' ? '✓' : '!'}</span><span>{toast.message}</span><button type="button" className={styles.toastClose} onClick={() => setToast(null)} aria-label="סגירת הודעה">×</button></div>}
    <header className={styles.topbar}><div className={styles.topbarInner}><div className={styles.brand}>
      {props.knowledgeBaseHomeUrl?.trim() ? <a className={styles.brandLink} href={props.knowledgeBaseHomeUrl.trim()} target="_blank" rel="noopener noreferrer" data-interception="off" onClick={confirmNavigation} aria-label="פתיחת דף הבית של מאגר הידע">
      <svg className={styles.brandLogo} xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 25" aria-label="civix" role="img">
        <path d="M50.458 21.047h-.178L45.134 8.162h-4.118l6.58 16.292h5.539l6.587-16.292h-4.125l-5.139 12.885Z" />
        <path d="M67.459 11.258h2.271v12.773h3.96V7.752h-6.231v3.506ZM71.642 4.973c1.396 0 2.538-1.113 2.538-2.487S73.044 0 71.642 0s-2.538 1.113-2.538 2.486 1.136 2.487 2.538 2.487ZM25.301 24.031h3.966V11.258h2.271V7.752h-6.237v16.279ZM27.329 4.973c1.396 0 2.538-1.113 2.538-2.487S28.731 0 27.329 0s-2.538 1.113-2.538 2.486 1.136 2.487 2.538 2.487Z" />
        <path d="m13.389 19.09-.012.012c-1.39 1.237-2.57 1.952-4.48 1.952-1.384 0-2.653-.547-3.56-1.547-.889-.97-1.378-2.282-1.378-3.693v-.05c0-1.399.495-2.704 1.39-3.667.913-.982 2.17-1.523 3.54-1.523 1.55 0 2.888.577 4.354 1.883l.012.012 2.4-2.71v-.025c-.889-.857-1.765-1.448-2.755-1.864-1.15-.485-2.456-.715-3.985-.715-2.5 0-4.784.901-6.428 2.548C.882 11.307 0 13.477 0 15.82v.05c0 2.344.888 4.513 2.5 6.11 1.624 1.617 3.852 2.505 6.27 2.505 1.573 0 2.906-.262 4.08-.802 1.028-.473 1.955-1.17 2.925-2.189l.013-.012-2.412-2.387.013-.006Z" />
        <path d="m100 9.971-2.843-2.785-5.965 5.849-5.964-5.849-2.843 2.785 5.965 5.843-5.965 5.843 2.843 2.785 5.964-5.843 5.965 5.843L100 21.657l-5.971-5.843L100 9.971Z" />
      </svg></a> : <svg className={styles.brandLogo} xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 25" aria-label="civix" role="img">
        <path d="M50.458 21.047h-.178L45.134 8.162h-4.118l6.58 16.292h5.539l6.587-16.292h-4.125l-5.139 12.885Z" />
        <path d="M67.459 11.258h2.271v12.773h3.96V7.752h-6.231v3.506ZM71.642 4.973c1.396 0 2.538-1.113 2.538-2.487S73.044 0 71.642 0s-2.538 1.113-2.538 2.486 1.136 2.487 2.538 2.487ZM25.301 24.031h3.966V11.258h2.271V7.752h-6.237v16.279ZM27.329 4.973c1.396 0 2.538-1.113 2.538-2.487S28.731 0 27.329 0s-2.538 1.113-2.538 2.486 1.136 2.487 2.538 2.487Z" />
        <path d="m13.389 19.09-.012.012c-1.39 1.237-2.57 1.952-4.48 1.952-1.384 0-2.653-.547-3.56-1.547-.889-.97-1.378-2.282-1.378-3.693v-.05c0-1.399.495-2.704 1.39-3.667.913-.982 2.17-1.523 3.54-1.523 1.55 0 2.888.577 4.354 1.883l.012.012 2.4-2.71v-.025c-.889-.857-1.765-1.448-2.755-1.864-1.15-.485-2.456-.715-3.985-.715-2.5 0-4.784.901-6.428 2.548C.882 11.307 0 13.477 0 15.82v.05c0 2.344.888 4.513 2.5 6.11 1.624 1.617 3.852 2.505 6.27 2.505 1.573 0 2.906-.262 4.08-.802 1.028-.473 1.955-1.17 2.925-2.189l.013-.012-2.412-2.387.013-.006Z" />
        <path d="m100 9.971-2.843-2.785-5.965 5.849-5.964-5.849-2.843 2.785 5.965 5.843-5.965 5.843 2.843 2.785 5.964-5.843 5.965 5.843L100 21.657l-5.971-5.843L100 9.971Z" />
      </svg>}<span className={styles.divider} /><span className={styles.brandTag}>טופס חכם — תיעוד פרויקט</span>
    </div><div className={styles.topbarActions}>{questionnaireDashboardUrl && <a className={styles.questionnaireDashboardLink} href={questionnaireDashboardUrl} target="_blank" rel="noopener noreferrer" data-interception="off" onClick={confirmNavigation}>חזרה לשאלונים שלי</a>}<div className={styles.siteVersion} aria-label="גרסה 1.0.1.3"><span className={styles.siteVersionLabel}>גרסה</span><span className={styles.siteVersionNumber} dir="ltr">1.0.1.3</span></div></div></div></header>
    <section className={styles.rail} aria-label="התקדמות הטופס"><div className={styles.railInner}><div className={styles.railBar}><span style={{ width: progressWidth, right: 0, left: 'auto' }} /></div><div className={styles.steps}>{railSteps.map(item => <div key={item.number} className={`${styles.step} ${item.number === step ? styles.active : ''} ${item.number < step ? styles.done : ''}`}><div className={styles.dot}><span>{item.number}</span></div><div className={styles.stepMeta}><span className={styles.stepLabel}>{item.label}</span><strong>{item.name}</strong></div></div>)}</div></div></section>
    <StageOptionsContext.Provider value={stages}><main className={styles.stage}>
      <div hidden={step !== 1}>{pageOne}</div>
      <div hidden={step !== 2}>{questionnaire}</div>
      <div hidden={step !== 3}>{done}</div>
    </main></StageOptionsContext.Provider>
  </section>;
};
export default CivixSmartForm;
