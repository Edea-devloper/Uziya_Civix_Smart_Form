import * as React from 'react';
import { useDropzone } from 'react-dropzone';
import { Dialog, DialogType, DialogFooter } from '@fluentui/react/lib/Dialog';
import { PrimaryButton } from '@fluentui/react/lib/Button';
import { Icon } from '@fluentui/react/lib/Icon';
import styles from './CivixSmartForm.module.scss';
import type { ISavedAttachment } from './ICivixSmartFormProps';

export type AnswerType = 'text' | 'number' | 'money' | 'number2' | 'num_text' | 'textarea' | 'bullets' | 'select' | 'authority' | 'citygroup' | 'stage' | 'people' | 'switch' | 'switch_text' | 'switch_textarea' | 'switch_num' | 'switch_num_text' | 'switch_num_multi' | 'switch_repeat' | 'radio3' | 'files' | 'files_richtext' | 'static';

export interface IQuestionConfig {
  QuestionLabel: string;
  QuestionNumber: number;
  Stage: string;
  AnswerType: AnswerType;
  ConditionFieldNumber?: number | null;
  ConditionValue?: string | null;
  ConditionLogic?: 'AND' | 'OR' | '' | null;
  ConditionFieldNumber2?: number | null;
  ConditionValue2?: string | null;
  CrossStageInclude?: string | null;
  Challenge?: string;
  CommentsEnabled: boolean;
  AutofillFromPrevious: boolean;
  IsQuantitative: boolean;
  IsOptional: boolean;
  HelpText?: string;
  OptionsJson?: string;
  PrefillText?: string;
  PlaceholderText?: string;
  SortOrder: number;
  OpensRepeatSection: boolean;
}

export interface IMunicipality {
  Id?: number;
  Title: string;
  MunicipalityName?: string;
  Sector?: string;
  Region?: string;
  Population?: string | number;
  Cluster?: string;
  Mayor?: string;
  Centre?: string;
  Features?: string;
  fieldNames?: Record<string, string>;
}

export interface IQuestionRendererProps {
  question: IQuestionConfig;
  value: string;
  municipalities: IMunicipality[];
  authorityValue?: string;
  allStages: string[];
  onChange: (value: string) => void;
  onFilesSelected?: (questionNumber: number, files: File[]) => void;
  onMunicipalityChange?: (municipalityId: number, updates: Record<string, string>) => void;
  savedAttachments?: ISavedAttachment[];
  onDeleteSavedAttachment?: (attachment: ISavedAttachment) => void;
  onRenameSavedAttachment?: (attachment: ISavedAttachment, name: string) => Promise<ISavedAttachment>;
  readOnly?: boolean;
  onRepeatRequested?: () => void;
}

const parseOptions = (json?: string): string[] => {
  const raw = (json || '').trim();
  if (!raw) return [];
  // OptionsJson normally contains a JSON array. Also accept values entered
  // directly in SharePoint (one per line, comma, or semicolon).
  try {
    const value: unknown = JSON.parse(raw);
    if (Array.isArray(value)) return value.filter((item): item is string => typeof item === 'string').map(item => item.trim()).filter(Boolean);
  } catch {
    // Fall through to the plain-text format below.
  }
  return raw.split(/\r?\n|[,;]+/).map(item => item.trim()).filter(Boolean);
};
const splitValue = (value: string): string[] => value ? value.split('|') : [];
const joinValue = (values: string[]): string => values.join('|');
const toPlainText = (value: string | undefined): string => {
  if (!value) return '';
  const decoder = document.createElement('textarea');
  decoder.innerHTML = value;
  const content = document.createElement('div');
  content.innerHTML = decoder.value;
  return (content.textContent || content.innerText || '').replace(/\u00a0/g, ' ').trim();
};
const NON_DIGIT_REGEX = /[^0-9]/g;
const NON_DIGIT_TEST_REGEX = /[^0-9]/;
const sanitizeQuantitative = (val: string): string => val.replace(NON_DIGIT_REGEX, '');
const handleQuantitativeBeforeInput = (event: React.FormEvent<HTMLInputElement>): void => {
  const data = (event.nativeEvent as { data?: string }).data;
  if (data && NON_DIGIT_TEST_REGEX.test(data)) {
    event.preventDefault();
  }
};

const toggleState = (value: string): 'on' | 'off' | undefined => {
  const normalized = (value.split('|')[0] || '').trim().toLocaleLowerCase();
  if (['on', 'yes', 'true', '1', 'כן'].indexOf(normalized) >= 0) return 'on';
  if (['off', 'no', 'false', '0', 'לא'].indexOf(normalized) >= 0) return 'off';
  return undefined;
};
const yesNoStyles = styles as unknown as Record<string, string>;
const YesNoButtons: React.FC<{ id: string; value: 'on' | 'off' | undefined; onChange: (value: 'on' | 'off') => void }> = ({ id, value, onChange }) => <div className={yesNoStyles.yesNoButtons} role="group" aria-label="בחירת כן או לא"><button id={id} type="button" className={value === 'on' ? yesNoStyles.yesSelected : ''} aria-pressed={value === 'on'} onClick={() => onChange('on')}>כן</button><button type="button" className={value === 'off' ? yesNoStyles.noSelected : ''} aria-pressed={value === 'off'} onClick={() => onChange('off')}>לא</button></div>;
const TagInput: React.FC<{ id: string; value: string; placeholder?: string; onChange: (value: string) => void }> = ({ id, value, placeholder, onChange }) => { const [draft, setDraft] = React.useState(''); const tags = splitValue(value); return <div className={styles.tagsInput}>{tags.map(tag => <span key={tag}>{tag}<button type="button" onClick={() => onChange(joinValue(tags.filter(item => item !== tag)))} aria-label={`הסר ${tag}`}>×</button></span>)}<input id={id} value={draft} onChange={event => setDraft(event.target.value)} onKeyDown={event => { if (event.key === 'Enter' && draft.trim()) { event.preventDefault(); onChange(joinValue([...tags, draft.trim()])); setDraft(''); } }} placeholder={placeholder || "הקלידו שם ולחצו Enter"} /></div>; };
type IDescribedFile = File & { id?: string; originalName?: string; effectiveName?: string };
const ALLOWED_UPLOAD_TYPES: Record<string, string[]> = {
  jpg: ['image/jpeg'], jpeg: ['image/jpeg'], png: ['image/png'], gif: ['image/gif'],
  pdf: ['application/pdf'], doc: ['application/msword'], docx: ['application/vnd.openxmlformats-officedocument.wordprocessingml.document'], txt: ['text/plain'],
  xls: ['application/vnd.ms-excel'], xlsx: ['application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'], csv: ['text/csv', 'application/csv', 'application/vnd.ms-excel'],
  ppt: ['application/vnd.ms-powerpoint'], pptx: ['application/vnd.openxmlformats-officedocument.presentationml.presentation']
};
const ALLOWED_UPLOAD_EXTENSIONS = Object.keys(ALLOWED_UPLOAD_TYPES);
const ALLOWED_UPLOAD_DESCRIPTION = 'JPG, JPEG, PNG, GIF, PDF, DOC, DOCX, TXT, XLS, XLSX, CSV, PPT, PPTX';
const ALLOWED_UPLOAD_ACCEPT = ALLOWED_UPLOAD_EXTENSIONS.map(extension => `.${extension}`).join(',');
const fileNameWithoutExtension = (name: string): string => name.replace(/\.[^.]+$/, '');
const invalidUploadTypeReason = (file: File): string | undefined => {
  const extension = (file.name.split('.').pop() || '').toLocaleLowerCase();
  const allowedMimeTypes = ALLOWED_UPLOAD_TYPES[extension];
  if (!allowedMimeTypes) return `Unsupported file extension. Allowed formats: ${ALLOWED_UPLOAD_DESCRIPTION}.`;
  if (!file.type || allowedMimeTypes.indexOf(file.type.toLocaleLowerCase()) < 0) return `Unsupported or mismatched file type${file.type ? ` (${file.type})` : ''}. Please select a valid ${extension.toUpperCase()} file.`;
  return undefined;
};
/** Characters SharePoint Online does not allow in file names. */
const SHAREPOINT_INVALID_FILE_CHARS = ['"', '*', ':', '<', '>', '?', '/', '\\', '|'];
const invalidFileNameChars = (name: string): string[] => SHAREPOINT_INVALID_FILE_CHARS.filter(char => name.indexOf(char) >= 0);
/** Other SharePoint Online file-name rules, so a bad name is caught on selection rather than on save. */
const invalidFileNameRules = (name: string): string[] => {
  const reasons: string[] = [];
  const baseName = name.replace(/\.[^.]*$/, '').toLocaleUpperCase();
  if (/^\s|\s$/.test(name)) reasons.push('השם מתחיל או מסתיים ברווח');
  if (/\.$/.test(name)) reasons.push('השם מסתיים בנקודה');
  if (/^~\$/.test(name)) reasons.push('השם מתחיל ב-"~$"');
  if (name.toLocaleLowerCase().indexOf('_vti_') >= 0) reasons.push('השם מכיל "_vti_"');
  if (/^(CON|PRN|AUX|NUL|COM\d|LPT\d)$/.test(baseName) || /^\.lock$|^desktop\.ini$/i.test(name)) reasons.push('זהו שם שמור ב-SharePoint');
  if (name.length > 255) reasons.push('השם ארוך מ-255 תווים');
  return reasons;
};
const FileDropzone: React.FC<{ questionNumber: number; onFilesSelected?: (questionNumber: number, files: File[]) => void; savedAttachments?: ISavedAttachment[]; onDeleteSavedAttachment?: (attachment: ISavedAttachment) => void; onRenameSavedAttachment?: (attachment: ISavedAttachment, name: string) => Promise<ISavedAttachment>; readOnly?: boolean }> = ({ questionNumber, onFilesSelected, savedAttachments = [], onDeleteSavedAttachment, onRenameSavedAttachment, readOnly }) => {
  const [files, setFiles] = React.useState<File[]>([]);
  const [existingAttachments, setExistingAttachments] = React.useState<ISavedAttachment[]>(savedAttachments);
  const [rejectedFiles, setRejectedFiles] = React.useState<Array<{ name: string; chars: string[]; reasons: string[] }>>([]);
  React.useEffect(() => { setExistingAttachments(savedAttachments); }, [savedAttachments]);
  const onDrop = React.useCallback((droppedFiles: File[]) => {
    // Files whose names SharePoint cannot store are rejected up front and
    // reported in a warning dialog rather than failing later on save.
    const checked = droppedFiles.map(file => {
      const typeReason = invalidUploadTypeReason(file);
      return { file, name: file.name, chars: invalidFileNameChars(file.name), reasons: [...invalidFileNameRules(file.name), ...(typeReason ? [typeReason] : [])] };
    });
    const rejected = checked.filter(item => item.chars.length > 0 || item.reasons.length > 0).map(({ name, chars, reasons }) => ({ name, chars, reasons }));
    const acceptedFiles = checked.filter(item => !item.chars.length && !item.reasons.length).map(item => {
      const f = item.file as IDescribedFile;
      f.id = f.id || `${Date.now()}_${Math.random().toString(36).slice(2)}`;
      f.originalName = f.name;
      // The editable label intentionally excludes the extension. The upload
      // service restores the selected file's extension automatically.
      f.effectiveName = fileNameWithoutExtension(f.name);
      return f;
    });
    if (rejected.length) setRejectedFiles(rejected);
    if (!acceptedFiles.length) return;
    setFiles(current => {
      const next = [...current, ...acceptedFiles.filter(file => !current.some(existing => ((existing as IDescribedFile).originalName || existing.name) === file.name && existing.size === file.size))];
      onFilesSelected?.(questionNumber, next);
      return next;
    });
  }, [onFilesSelected, questionNumber]);
  const removeFile = (file: File): void => {
    const fileId = (file as IDescribedFile).id;
    setFiles(current => {
    const orig = (file as IDescribedFile).originalName || file.name;
    const next = current.filter(item => item !== file && (fileId ? (item as IDescribedFile).id !== fileId : ((item as IDescribedFile).originalName || item.name) !== orig));
    onFilesSelected?.(questionNumber, next);
    return next;
    });
  };
  const removeSavedAttachment = (attachment: ISavedAttachment): void => {
    setExistingAttachments(current => current.filter(item => item.url !== attachment.url && item.name !== attachment.name));
    onDeleteSavedAttachment?.(attachment);
  };
  const setNewFileName = (file: File, name: string): void => {
    (file as IDescribedFile & { effectiveName?: string }).effectiveName = name;
    setFiles(current => [...current]);
    onFilesSelected?.(questionNumber, files);
  };
  const renameSavedAttachment = async (attachment: ISavedAttachment, name: string): Promise<void> => {
    const baseName = name.trim();
    const originalName = decodeURIComponent(attachment.url.split('/').pop() || attachment.name);
    if (!baseName) {
      setExistingAttachments(current => current.map(item => item.url === attachment.url ? { ...item, name: originalName } : item));
      return;
    }
    const extension = originalName.match(/\.[^.]+$/)?.[0] || '';
    const trimmedName = extension && !baseName.toLocaleLowerCase().endsWith(extension.toLocaleLowerCase()) ? `${baseName}${extension}` : baseName;
    if (trimmedName === originalName) return;
    if (invalidFileNameChars(trimmedName).length || invalidFileNameRules(trimmedName).length) {
      setExistingAttachments(current => current.map(item => item.url === attachment.url ? { ...item, name: originalName } : item));
      return;
    }
    try {
      const renamed = await onRenameSavedAttachment?.(attachment, trimmedName) || { ...attachment, name: trimmedName };
      setExistingAttachments(current => current.map(item => item.url === attachment.url ? renamed : item));
    } catch {
      setExistingAttachments(current => current.map(item => item.url === attachment.url ? { ...item, name: originalName } : item));
    }
  };
  const { getRootProps, getInputProps, isDragActive } = useDropzone({ onDrop, multiple: true });
  const invalidFileDialog = <Dialog
    hidden={!rejectedFiles.length}
    onDismiss={() => setRejectedFiles([])}
    dialogContentProps={{
      type: DialogType.normal,
      title: <span style={{ display: 'flex', alignItems: 'center', gap: 8 }}><Icon iconName="Warning" style={{ color: '#c19c00', fontSize: 22 }} />שם קובץ לא תקין</span>,
      subText: 'לא ניתן להעלות את הקבצים הבאים מפני ששמם אינו נתמך ב-SharePoint. יש לשנות את שם הקובץ ולנסות שוב.'
    }}
    modalProps={{ isBlocking: true }}
    minWidth={360}
  >
    <p style={{ marginTop: 0 }}>Only these file formats are supported: {ALLOWED_UPLOAD_DESCRIPTION}.</p>
    <ul style={{ margin: 0, paddingInlineStart: 20 }}>
      {rejectedFiles.map(item => <li key={item.name} style={{ marginBottom: 6, wordBreak: 'break-all' }}><strong>{item.name}</strong>{item.chars.length > 0 && <><br /><small>תווים לא מורשים: {item.chars.map(char => <code key={char} style={{ margin: '0 2px', padding: '0 4px', background: '#f3f2f1', borderRadius: 2 }}>{char}</code>)}</small></>}{item.reasons.map(reason => <React.Fragment key={reason}><br /><small>{reason}</small></React.Fragment>)}</li>)}
    </ul>
    <p style={{ marginBottom: 0 }}><small>התווים הבאים אינם מורשים בשמות קבצים: {SHAREPOINT_INVALID_FILE_CHARS.join(' ')}</small></p>
    <DialogFooter><PrimaryButton onClick={() => setRejectedFiles([])} text="הבנתי" /></DialogFooter>
  </Dialog>;
  return <div>
    <div {...getRootProps({ className: `${styles.uploadZone} ${isDragActive ? styles.uploadZoneActive : ''}` })}>
      <input {...getInputProps({ accept: ALLOWED_UPLOAD_ACCEPT })} />
      <strong aria-hidden="true">☁↑</strong>
      <span>{isDragActive ? 'שחררו קבצים כאן' : <>גררו קבצים לכאן או <u>בחרו מהמחשב</u></>}</span>
    </div>
    {(existingAttachments.length > 0 || files.length > 0) && (
      <ul className={styles.uploadFileList}>
        {existingAttachments.map(file => (
          <li key={file.url} className={styles.savedFileItem}>
            <div className={styles.savedFileStart}>
              {!readOnly && (
                <button
                  type="button"
                  className={styles.fileRemoveButton}
                  onClick={() => removeSavedAttachment(file)}
                  aria-label={`הסרת ${file.name}`}
                >
                  ×
                </button>
              )}
              <a
                href={file.url}
                target="_blank"
                rel="noopener noreferrer"
                data-interception="off"
                className={styles.savedFileLink}
                title={file.name}
              >
                {file.name}
              </a>
              <label className={styles.fileNameEditor}><span>שם הקובץ</span><input type="text" className={styles.fileNameInput} defaultValue={fileNameWithoutExtension(file.name)} onMouseDown={event => event.stopPropagation()} onClick={event => event.stopPropagation()} onBlur={event => void renameSavedAttachment(file, event.currentTarget.value)} aria-label="שם הקובץ" /></label>
            </div>
          </li>
        ))}
        {files.map(file => {
          const described = file as IDescribedFile;
          const fileId = described.id || `${described.originalName || file.name}-${file.lastModified}-${file.size}`;
          const displayName = file.name;
          return (
            <li key={fileId} className={styles.newUploadItem}>
              <div className={styles.newUploadHeader}>
                {!readOnly && (
                  <button
                    type="button"
                    className={styles.fileRemoveButton}
                    onClick={() => removeFile(file)}
                    aria-label={`הסרת ${displayName}`}
                  >
                    ×
                  </button>
                )}
                <span className={styles.newUploadFileName} title={displayName}>
                  {displayName}
                </span>
              </div>
              <label className={styles.fileNameEditor}><span>שם הקובץ</span><input type="text" className={styles.fileNameInput} defaultValue={described.effectiveName || ''} onMouseDown={event => event.stopPropagation()} onClick={event => event.stopPropagation()} onInput={event => setNewFileName(file, event.currentTarget.value)} aria-label="שם הקובץ" /></label>
            </li>
          );
        })}
      </ul>
    )}
    {invalidFileDialog}
  </div>;
};
const ListIcon: React.FC<{ ordered?: boolean }> = ({ ordered = false }) => ordered
  ? <svg viewBox="0 0 20 16" width="16" height="16" aria-hidden="true"><path d="M3 2v3m-1-2h2M2 9h2l-2 3h2M8 3h10M8 8h10M8 13h10" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" /></svg>
  : <svg viewBox="0 0 20 16" width="16" height="16" aria-hidden="true"><circle cx="3" cy="3" r="1.2" fill="currentColor" /><circle cx="3" cy="8" r="1.2" fill="currentColor" /><circle cx="3" cy="13" r="1.2" fill="currentColor" /><path d="M7 3h10M7 8h10M7 13h10" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" /></svg>;

const RichTextEditor: React.FC<{ id: string; value: string; placeholder?: string; onChange: (value: string) => void }> = ({ id, value, placeholder, onChange }) => {
  const editorRef = React.useRef<HTMLDivElement>(null);
  React.useEffect(() => { if (editorRef.current && editorRef.current.innerHTML !== value) editorRef.current.innerHTML = value; }, [value]);
  const format = (command: 'bold' | 'italic' | 'insertUnorderedList' | 'insertOrderedList'): void => { document.execCommand(command); editorRef.current?.focus(); onChange(editorRef.current?.innerHTML || ''); };
  const formattingControls = <><button type="button" onMouseDown={event => event.preventDefault()} onClick={() => format('bold')} aria-label="מודגש"><b>B</b></button><button type="button" onMouseDown={event => event.preventDefault()} onClick={() => format('italic')} aria-label="נטוי"><i>I</i></button><button type="button" onMouseDown={event => event.preventDefault()} onClick={() => format('insertUnorderedList')} aria-label="רשימת תבליטים"><ListIcon /></button><button type="button" onMouseDown={event => event.preventDefault()} onClick={() => format('insertOrderedList')} aria-label="רשימה ממוספרת"><ListIcon ordered /></button></>;
  return <div className={styles.richTextEditor}><div className={styles.richTextToolbar} role="toolbar" aria-label="עיצוב טקסט">{formattingControls}</div><div id={id} ref={editorRef} data-placeholder={placeholder} className={styles.richTextContent} contentEditable suppressContentEditableWarning role="textbox" aria-multiline="true" onInput={event => onChange(event.currentTarget.innerHTML)} /></div>;
};

const MunicipalityDetailsEditor: React.FC<{ municipality?: IMunicipality; onMunicipalityChange?: (municipalityId: number, updates: Record<string, string>) => void }> = ({ municipality, onMunicipalityChange }) => {
  const [values, setValues] = React.useState<Record<string, string>>({});
  React.useEffect(() => {
    setValues({
      sector: String(municipality?.Sector || ''), population: String(municipality?.Population || ''), cluster: String(municipality?.Cluster || ''),
      mayor: String(municipality?.Mayor || ''), features: toPlainText(municipality?.Features)
    });
  }, [municipality?.Id, municipality?.Title, municipality?.Sector, municipality?.Population, municipality?.Cluster, municipality?.Mayor, municipality?.Features]);
  if (!municipality) return <div className={styles.cityCard}><span>בחרו רשות כדי לצפות בפרטיה.</span></div>;
  const update = (key: string, value: string): void => {
    setValues(current => ({ ...current, [key]: value }));
    const internalName = municipality.fieldNames?.[key];
    if (municipality.Id && internalName) onMunicipalityChange?.(municipality.Id, { [internalName]: value });
  };
  const fields: Array<{ key: string; label: string; multiline?: boolean; numeric?: boolean; readOnly?: boolean }> = [
    { key: 'sector', label: 'מגזר' }, { key: 'population', label: 'מספר תושבים', numeric: true }, { key: 'mayor', label: 'פרטי ראש הרשות', readOnly: true },
    { key: 'cluster', label: 'אשכול חברתי-כלכלי' }, { key: 'features', label: 'מאפיינים מיוחדים', multiline: true }
  ];
  return <div className={styles.cityCard}><div className={styles.cityCardTitle}><span aria-hidden="true">⌂</span> פרטי הרשות</div><p className={styles.cityCardNote}>הנתונים נטענו מרשימת הרשויות. ניתן לערוך אותם; השינויים יעדכנו את הרשומה של רשות זו בעת השמירה.</p><div className={styles.cityEditorGrid}>{fields.map(field => <label key={field.key}><small>{field.label}</small>{field.multiline ? <textarea className={styles.textarea} value={values[field.key] || ''} readOnly={field.readOnly} onChange={event => update(field.key, event.target.value)} /> : <input className={`${styles.input} ${field.numeric ? styles.quantitative : ''}`} type="text" inputMode={field.numeric ? 'numeric' : undefined} value={values[field.key] || ''} readOnly={field.readOnly} onBeforeInput={field.numeric ? handleQuantitativeBeforeInput : undefined} onChange={event => update(field.key, field.numeric ? sanitizeQuantitative(event.target.value) : event.target.value)} />}</label>)}</div></div>;
};

export const QuestionRenderer: React.FC<IQuestionRendererProps> = ({ question, value, municipalities, authorityValue, allStages, onChange, onFilesSelected, onMunicipalityChange, savedAttachments, onDeleteSavedAttachment, onRenameSavedAttachment, readOnly, onRepeatRequested }) => {
  const id = `question-${question.QuestionNumber}`;
  const type = question.AnswerType;
  const options = parseOptions(question.OptionsJson);
  // Persisted toggle values may be the canonical `on` or a translated
  // SharePoint value. Treat Yes/כן as enabled when restoring an existing form.
  const selectedToggle = toggleState(value);
  const isOn = selectedToggle === 'on';
  const subValues = splitValue(value);
  const textareaValue = value || question.PrefillText || '';
  const placeholder = (question.PlaceholderText || '').trim() || undefined;
  const setSubValue = (index: number, next: string): void => { const nextValues = [...subValues]; nextValues[index] = next; onChange(joinValue(nextValues)); };
  // Numeric answers are stored as text. Using a text input here also allows
  // fractional notation (for example, "4/5"), which native number inputs reject.
  const input = (kind: 'text' | 'number', suffix = ''): React.ReactElement => {
    const isQuantitative = kind === 'number' || question.IsQuantitative;
    return (
      <input
        id={`${id}${suffix}`}
        className={`${styles.input} ${isQuantitative ? styles.quantitative : ''}`}
        type="text"
        inputMode={isQuantitative ? 'numeric' : undefined}
        value={value}
        placeholder={placeholder}
        onBeforeInput={isQuantitative ? handleQuantitativeBeforeInput : undefined}
        onChange={event => {
          const val = isQuantitative ? sanitizeQuantitative(event.target.value) : event.target.value;
          if (event.target.value !== val) {
            event.target.value = val;
          }
          onChange(val);
        }}
      />
    );
  };
  // Repeat entries are created by their configured Yes/No trigger. The old
  // manual add button is intentionally not rendered.
  const repeatAction = null;
  const switched = (content: React.ReactNode): React.ReactElement => <><YesNoButtons id={id} value={selectedToggle} onChange={onChange} /><div className={`${styles.revealedControl} ${isOn ? styles.revealedControlOpen : ''}`}>{content}{repeatAction}</div></>;

  if (type === 'static') return <div className={styles.staticInfo}>{question.HelpText || question.QuestionLabel}</div>;
  if (type === 'text') return input('text');
  if (type === 'number') return input('number');
  if (type === 'money') return <div className={styles.moneyInput}><span className={styles.controlIcon} aria-hidden="true">₪</span>{input('number')}</div>;
  if (type === 'bullets') return <RichTextEditor id={id} value={value} placeholder={placeholder} onChange={onChange} />;
  if (type === 'textarea') return <textarea id={id} className={styles.textarea} value={textareaValue} placeholder={placeholder || (question.IsOptional ? 'לא חובה' : undefined)} onChange={event => onChange(event.target.value)} />;
  if (type === 'select' || type === 'authority') { const items = type === 'authority' ? municipalities.map(item => item.Title) : options; return <div className={styles.selectWrap}><select id={id} className={styles.select} value={value} onChange={event => onChange(event.target.value)}><option value="">{placeholder || 'בחרו אפשרות'}</option>{items.map(item => <option key={item} value={item}>{item}</option>)}</select><span className={styles.selectIcon} aria-hidden="true">⌄</span></div>; }
  if (type === 'citygroup') {
    const normalizeMunicipalityName = (name: string | undefined): string => (name || '').trim().toLocaleLowerCase().replace(/\s+/g, ' ');
    const selectedMunicipalityName = normalizeMunicipalityName(authorityValue);
    const municipality = municipalities.find(item => normalizeMunicipalityName(item.Title) === selectedMunicipalityName || normalizeMunicipalityName(item.MunicipalityName) === selectedMunicipalityName);
    return <MunicipalityDetailsEditor municipality={municipality} onMunicipalityChange={onMunicipalityChange} />;
  }
  if (type === 'number2' || type === 'num_text') {
    return (
      <div className={styles.dualControls}>
        {[0, 1].map(index => {
          const isQuantField = type === 'number2' || index === 0;
          return (
            <div key={index}>
              <label htmlFor={`${id}-${index}`}>{options[index] || (index ? 'פירוט' : 'כמות')}</label>
              <input
                id={`${id}-${index}`}
                placeholder={placeholder}
                className={`${styles.input} ${isQuantField ? styles.quantitative : ''}`}
                type="text"
                value={subValues[index] || ''}
                onBeforeInput={isQuantField ? handleQuantitativeBeforeInput : undefined}
                onChange={event => {
                  const val = isQuantField ? sanitizeQuantitative(event.target.value) : event.target.value;
                  if (event.target.value !== val) {
                    event.target.value = val;
                  }
                  setSubValue(index, val);
                }}
              />
            </div>
          );
        })}
      </div>
    );
  }
  if (type === 'stage') return <div className={styles.checkList}>{allStages.map(stage => { const selected = splitValue(value).indexOf(stage) !== -1; return <label className={styles.check} key={stage}><input type="checkbox" checked={selected} onChange={() => onChange(joinValue(selected ? splitValue(value).filter(item => item !== stage) : [...splitValue(value), stage]))} /><span className={styles.box}>✓</span><span>{stage}</span></label>; })}</div>;
  if (type === 'people') return <TagInput id={id} value={value} placeholder={placeholder} onChange={onChange} />;
  if (type === 'switch') return <><YesNoButtons id={id} value={selectedToggle} onChange={onChange} />{isOn && repeatAction}</>;
  if (type === 'switch_text') return switched(<input id={`${id}-detail`} className={styles.input} placeholder={placeholder} value={subValues[1] || ''} onChange={event => onChange(`on|${event.target.value}`)} />);
  if (type === 'switch_textarea') return switched(<textarea id={`${id}-detail`} className={styles.textarea} placeholder={placeholder || (question.IsOptional ? 'לא חובה' : undefined)} value={subValues[1] || ''} onChange={event => onChange(`on|${event.target.value}`)} />);
  if (type === 'switch_num') {
    return switched(
      <input
        id={`${id}-detail`}
        className={`${styles.input} ${styles.quantitative}`}
        type="text"
        placeholder={placeholder}
        value={subValues[1] || ''}
        onBeforeInput={handleQuantitativeBeforeInput}
        onChange={event => {
          const val = sanitizeQuantitative(event.target.value);
          if (event.target.value !== val) {
            event.target.value = val;
          }
          onChange(`on|${val}`);
        }}
      />
    );
  }
  if (type === 'switch_num_text') {
    return switched(
      <div className={styles.dualControls}>
        <input
          className={`${styles.input} ${styles.quantitative}`}
          type="text"
          placeholder={placeholder}
          value={subValues[1] || ''}
          onBeforeInput={handleQuantitativeBeforeInput}
          onChange={event => {
            const val = sanitizeQuantitative(event.target.value);
            if (event.target.value !== val) {
              event.target.value = val;
            }
            onChange(`on|${val}|${subValues[2] || ''}`);
          }}
        />
        <input
          className={styles.input}
          value={subValues[2] || ''}
          onChange={event => onChange(`on|${subValues[1] || ''}|${event.target.value}`)}
        />
      </div>
    );
  }
  if (type === 'switch_num_multi') {
    const count = Number(subValues[1] || 0);
    return switched(
      <>
        <input
          className={`${styles.input} ${styles.quantitative}`}
          type="text"
          inputMode="numeric"
          placeholder={placeholder}
          value={subValues[1] || ''}
          onBeforeInput={handleQuantitativeBeforeInput}
          onChange={event => {
            const nextCount = sanitizeQuantitative(event.target.value);
            if (event.target.value !== nextCount) event.target.value = nextCount;
            // Discard fields beyond the current count. If the count increases
            // again later, those positions render as new empty editors rather
            // than restoring content from removed fields.
            const values = ['on', nextCount, ...subValues.slice(2, Number(nextCount) + 2)];
            onChange(joinValue(values));
          }}
        />
        {Array.from({ length: Math.min(count, 50) }, (_, index) => (
          <RichTextEditor
            key={index}
            id={`${id}-${index + 1}`}
            value={subValues[index + 2] || ''}
            onChange={nextHtml => {
              const values = ['on', subValues[1] || ''];
              const maxLen = Math.max(subValues.length, index + 3);
              for (let i = 2; i < maxLen; i++) {
                values[i] = subValues[i] || '';
              }
              values[index + 2] = nextHtml;
              onChange(joinValue(values));
            }}
          />
        ))}
      </>
    );
  }
  if (type === 'switch_repeat') return switched(null);
  if (type === 'radio3') return <div className={styles.radioPills}>{options.map(option => <label key={option} title={option}><input type="radio" name={id} checked={value === option} onChange={() => onChange(option)} /><span>{option}</span></label>)}</div>;
  if (type === 'files') return <FileDropzone questionNumber={question.QuestionNumber} onFilesSelected={onFilesSelected} savedAttachments={savedAttachments} onDeleteSavedAttachment={onDeleteSavedAttachment} onRenameSavedAttachment={onRenameSavedAttachment} readOnly={readOnly} />;
  if (type === 'files_richtext') return <><RichTextEditor id={id} value={value} placeholder={placeholder} onChange={onChange} /><FileDropzone questionNumber={question.QuestionNumber} onFilesSelected={onFilesSelected} savedAttachments={savedAttachments} onDeleteSavedAttachment={onDeleteSavedAttachment} onRenameSavedAttachment={onRenameSavedAttachment} readOnly={readOnly} /></>;
  return input('text');
};
