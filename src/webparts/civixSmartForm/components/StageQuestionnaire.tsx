import * as React from 'react';
import styles from './CivixSmartForm.module.scss';
import { IMunicipality, IQuestionConfig, QuestionRenderer } from './QuestionRenderer';
import { getInitialFormRuntime, getPreviousAnswersRuntime } from './formRuntimeState';
import type { IRepeatSectionEntry, ISavedAttachment } from './ICivixSmartFormProps';

export interface IStageQuestionnaireProps {
  selectedStage: string; questions: IQuestionConfig[]; municipalities: IMunicipality[]; canComment: boolean;
  authorityValue?: string; onMunicipalityChange?: (municipalityId: number, updates: Record<string, string>) => void;
  onSave: (answers: Record<number, string>, comments: Record<number, string>, status: 'Draft' | 'Submitted', repeatEntries?: Record<number, IRepeatSectionEntry[]>) => Promise<void>;
  onFilesSelected?: (questionNumber: number, files: File[]) => void; initialAnswers?: Record<number, string>;
  initialComments?: Record<number, string>; previousAnswers?: Record<number, string>; isReadOnly?: boolean;
  initialRepeatEntries?: Record<number, IRepeatSectionEntry[]>;
  savedAttachments?: Record<number, ISavedAttachment[]>;
  onDeleteSavedAttachment?: (stageName: string, questionNumber: number, attachment: ISavedAttachment) => void;
  onRenameSavedAttachment?: (stageName: string, questionNumber: number, attachment: ISavedAttachment, name: string) => Promise<ISavedAttachment>;
}
export interface IStageQuestionnaireHandle { validate: () => boolean; submit: () => Promise<boolean>; saveDraft: () => Promise<void>; }
export const StageOptionsContext = React.createContext<string[]>([]);
const FIRST_PAGE_ONLY = [2, 3];
const RICH_TEXT_ANSWER_TYPES: IQuestionConfig['AnswerType'][] = ['bullets', 'files_richtext'];

// Previous answers come from persisted editor HTML. Render only the small set
// of formatting elements created by the editor, and discard all attributes
// before supplying the result to dangerouslySetInnerHTML.
const sanitizePreviousRichText = (value: string): string => {
  const container = document.createElement('div');
  container.innerHTML = value;
  const allowedTags = ['B', 'STRONG', 'I', 'EM', 'U', 'BR', 'P', 'DIV', 'UL', 'OL', 'LI'];
  Array.from(container.querySelectorAll('*')).reverse().forEach(element => {
    if (allowedTags.indexOf(element.tagName) === -1) {
      element.replaceWith(...Array.from(element.childNodes));
      return;
    }
    Array.from(element.attributes).forEach(attribute => element.removeAttribute(attribute.name));
  });
  return container.innerHTML;
};
/**
 * Choice fields can be returned by SharePoint as a single string, an array,
 * or a legacy \"value;#value\" string.  Compare their display values rather
 * than relying on an exact JavaScript representation.
 */
const matchesSelectedStage = (questionStage: unknown, selectedStage: string): boolean => {
  const normalise = (value: string): string => value.trim().toLocaleLowerCase();
  const selected = normalise(selectedStage);
  if (!selected) return false;
  const rawValues: unknown[] = Array.isArray(questionStage) ? questionStage : [String(questionStage || '')];
  // Preserve an exact choice first: some legitimate stage names contain a
  // comma.  The extra split only supports older SharePoint serialisations of
  // a multi-choice field (for example, \"Prototype;#Implementation\").
  if (rawValues.some(value => typeof value === 'string' && normalise(value) === selected)) return true;
  const values: string[] = rawValues.reduce<string[]>((all, value) => typeof value === 'string' ? all.concat(value.split(/;#|\r?\n|,/)) : all, []);
  return values.some(value => typeof value === 'string' && normalise(value) === selected);
};
const toggleValue = (value: string): 'on' | 'off' | undefined => {
  // Toggle answers are persisted as `on` (or `on|...` for toggle/detail
  // questions), while a SharePoint condition can be configured as Yes/No,
  // true/false, or 1/0. Treat those representations as the same value.
  const normalised = value.trim().toLocaleLowerCase();
  if (['on', 'yes', 'true', '1', 'כן'].indexOf(normalised) >= 0) return 'on';
  if (['off', 'no', 'false', '0', 'לא'].indexOf(normalised) >= 0) return 'off';
  return undefined;
};
const matches = (answer: string | undefined, expected: string | null | undefined, isToggleAnswer = false): boolean => {
  const actual = (answer || '').trim().toLocaleLowerCase();
  const wanted = (expected || '').trim().toLocaleLowerCase();
  if (!isToggleAnswer) return actual === wanted || actual.split('|').some(value => value.trim() === wanted);
  const answerToggleValue = toggleValue(actual.split('|')[0]);
  const expectedToggleValue = toggleValue(wanted);
  return actual === wanted
    || actual.split('|').some(value => value.trim() === wanted)
    || (answerToggleValue !== undefined && answerToggleValue === expectedToggleValue);
};
const visible = (q: IQuestionConfig, answers: Record<number, string>, availableQuestions: Map<number, IQuestionConfig>): boolean => {
  // SharePoint can serialise an unset Number column as 0. It is not a
  // question ID and must not make the question conditional.
  const first = typeof q.ConditionFieldNumber === 'number' && q.ConditionFieldNumber > 0 && availableQuestions.has(q.ConditionFieldNumber);
  const second = typeof q.ConditionFieldNumber2 === 'number' && q.ConditionFieldNumber2 > 0 && availableQuestions.has(q.ConditionFieldNumber2);
  if (!first && !second) return true;
  const firstQuestion = availableQuestions.get(q.ConditionFieldNumber as number);
  const secondQuestion = availableQuestions.get(q.ConditionFieldNumber2 as number);
  const firstMatches = first && matches(answers[q.ConditionFieldNumber as number], q.ConditionValue, firstQuestion?.AnswerType.indexOf('switch') === 0);
  const secondMatches = second && matches(answers[q.ConditionFieldNumber2 as number], q.ConditionValue2, secondQuestion?.AnswerType.indexOf('switch') === 0);
  if (first && second) return q.ConditionLogic === 'OR' ? firstMatches || secondMatches : firstMatches && secondMatches;
  return first ? firstMatches : secondMatches;
};

interface IRepeatSection {
  trigger: IQuestionConfig;
  questions: IQuestionConfig[];
}

const PROTOTYPE_STAGE_NAMES = ['prototype', 'פרוטוטיפ'];
const isPrototypeStage = (stage: unknown): boolean => {
  const values = Array.isArray(stage) ? stage : [String(stage || '')];
  return values.some(value => typeof value === 'string' && value.split(/;#|\r?\n|,/).some(name => PROTOTYPE_STAGE_NAMES.indexOf(name.trim().toLocaleLowerCase()) >= 0));
};
const isRepeatEnabled = (value: string | undefined): boolean => toggleValue((value || '').split('|')[0]) === 'on';

const getRepeatSections = (questions: IQuestionConfig[], prototypeQuestions: IQuestionConfig[]): IRepeatSection[] => {
  const triggers = questions.filter(question => question.AnswerType === 'switch_repeat' || question.OpensRepeatSection);
  // OpensRepeatSection is configured to duplicate the complete Prototype
  // section, regardless of whether that stage is named in English or Hebrew.
  // Legacy switch_repeat questions retain their current-stage behavior.
  const currentStageQuestions = questions.filter(question => triggers.indexOf(question) === -1);
  // A Prototype entry includes its nested repeat trigger as well. Selecting
  // Yes on that trigger creates the following blank Prototype entry.
  const prototypeSectionQuestions = prototypeQuestions;
  return triggers.map(trigger => ({
    trigger,
    questions: trigger.OpensRepeatSection ? prototypeSectionQuestions : currentStageQuestions
  }));
};

export const StageQuestionnaire = React.forwardRef<IStageQuestionnaireHandle, IStageQuestionnaireProps>((props, ref) => {
  const runtime = getInitialFormRuntime();
  const restoredAnswers = props.initialAnswers || runtime?.answersByStage[props.selectedStage] || {};
  const restoredComments = props.initialComments || runtime?.commentsByStage[props.selectedStage] || {};
  const readOnly = props.isReadOnly ?? runtime?.isReadOnly ?? false;
  const [answers, setAnswers] = React.useState<Record<number, string>>(restoredAnswers);
  const [comments, setComments] = React.useState<Record<number, string>>(restoredComments);
  const [openComments, setOpenComments] = React.useState<Record<number, boolean>>({});
  const [clearedConditionalAttachments, setClearedConditionalAttachments] = React.useState<Set<number>>(() => new Set<number>());
  const [previousAnswers, setPreviousAnswers] = React.useState<Record<number, string>>(props.previousAnswers || getPreviousAnswersRuntime());
  const allStages = React.useContext(StageOptionsContext);
  const stageQuestions = React.useMemo(() => props.questions
    .filter(q => FIRST_PAGE_ONLY.indexOf(q.QuestionNumber) === -1 && ['people', 'authority', 'stage'].indexOf(q.AnswerType) === -1)
    .filter(q => !(q.AnswerType === 'static' && q.QuestionLabel.trim().toLowerCase() === 'section' && !q.HelpText?.trim()))
    .filter(q => matchesSelectedStage(q.Stage, props.selectedStage))
    .sort((a, b) => a.SortOrder - b.SortOrder), [props.questions, props.selectedStage]);
  const questions = React.useMemo(() => {
    const availableQuestions = new Map(stageQuestions.map(question => [question.QuestionNumber, question]));
    return stageQuestions
      .filter(q => visible(q, answers, availableQuestions));
  }, [stageQuestions, answers]);
  const prototypeQuestions = React.useMemo(() => props.questions
    .filter(q => FIRST_PAGE_ONLY.indexOf(q.QuestionNumber) === -1 && ['people', 'authority', 'stage'].indexOf(q.AnswerType) === -1)
    .filter(q => !(q.AnswerType === 'static' && q.QuestionLabel.trim().toLowerCase() === 'section' && !q.HelpText?.trim()))
    .filter(q => isPrototypeStage(q.Stage))
    .sort((a, b) => a.SortOrder - b.SortOrder), [props.questions]);
  const repeatSections = React.useMemo(() => getRepeatSections(questions, prototypeQuestions), [questions, prototypeQuestions]);
  const [repeatEntries, setRepeatEntries] = React.useState<Record<number, IRepeatSectionEntry[]>>(props.initialRepeatEntries || runtime?.repeatEntriesByStage?.[props.selectedStage] || {});
  const repeatedQuestionNumbers = React.useMemo(() => new Set<number>(), []);
  React.useEffect(() => { const refresh = (): void => setPreviousAnswers(props.previousAnswers || getPreviousAnswersRuntime()); window.addEventListener('civix-previous-answers-changed', refresh); return () => window.removeEventListener('civix-previous-answers-changed', refresh); }, [props.previousAnswers]);
  React.useEffect(() => { if (props.initialRepeatEntries) setRepeatEntries(props.initialRepeatEntries); }, [props.initialRepeatEntries]);
  React.useEffect(() => {
    if (!readOnly) return undefined;
    const preventEdit = (event: Event): void => { const target = event.target as HTMLElement; if (target.closest('a[href]') || target.closest(`.${styles.fileNameInput}`)) return; /* file links and file-name edits stay usable in view mode */ if (target.closest(`.${styles.questionSet}`)) event.preventDefault(); };
    document.addEventListener('click', preventEdit, true); document.addEventListener('input', preventEdit, true); document.addEventListener('keydown', preventEdit, true);
    return () => { document.removeEventListener('click', preventEdit, true); document.removeEventListener('input', preventEdit, true); document.removeEventListener('keydown', preventEdit, true); };
  }, [readOnly]);
  const triggerValidationHighlight = (block: HTMLElement | null, fallbackTarget?: HTMLElement | null): void => {
    if (!block) return;
    block.classList.remove(styles.validationError);
    void block.offsetWidth;
    block.classList.add(styles.validationError);
    block.scrollIntoView({ behavior: 'smooth', block: 'center' });
    const focusable = fallbackTarget || block.querySelector<HTMLElement>(
      'input:not([type="hidden"]):not([disabled]), select:not([disabled]), textarea:not([disabled]), button:not([disabled]), [contenteditable="true"]'
    );
    if (focusable) {
      try {
        focusable.focus({ preventScroll: true });
      } catch (_) {
        // Safe focus fallback
      }
    }
  };
  const validate = (): boolean => {
    const supported: IQuestionConfig['AnswerType'][] = ['text', 'number', 'money', 'number2', 'num_text', 'textarea', 'bullets', 'select', 'radio3', 'switch', 'switch_text', 'switch_textarea', 'switch_num', 'switch_num_text', 'switch_num_multi', 'switch_repeat'];
    const hasAnswer = (question: IQuestionConfig, value: string | undefined): boolean => question.AnswerType.indexOf('switch') === 0 ? toggleValue((value || '').split('|')[0]) !== undefined : !!value?.trim();
    const missing = questions.find(q => !repeatedQuestionNumbers.has(q.QuestionNumber) && !q.IsOptional && supported.indexOf(q.AnswerType) !== -1 && !hasAnswer(q, answers[q.QuestionNumber]));
    if (missing) {
      const block = document.getElementById(`question-block-${missing.QuestionNumber}`) ||
                    document.getElementById(`question-${missing.QuestionNumber}`)?.closest(`.${styles.questionBlock}`) as HTMLElement | null;
      triggerValidationHighlight(block, document.getElementById(`question-${missing.QuestionNumber}`));
      return false;
    }
    for (const section of repeatSections) {
      const entries = repeatEntries[section.trigger.QuestionNumber] || [];
      for (const entry of entries) {
        const missingRepeated = section.questions.find(
          question => !question.IsOptional && supported.indexOf(question.AnswerType) !== -1 && !hasAnswer(question, entry.answers[question.QuestionNumber])
        );
        if (missingRepeated) {
          const repBlock = document.getElementById(`question-block-${section.trigger.QuestionNumber}-${entry.id}-${missingRepeated.QuestionNumber}`) ||
                           document.getElementById(`question-block-${section.trigger.QuestionNumber}`);
          triggerValidationHighlight(repBlock);
          return false;
        }
      }
    }
    return true;
  };
  const addRepeatEntry = (triggerQuestionNumber: number): void => {
    setRepeatEntries(current => {
      const existing = current[triggerQuestionNumber] || [];
      const instanceNumber = existing.reduce((highest, entry) => Math.max(highest, entry.instanceNumber || 0), 0) + 1;
      return { ...current, [triggerQuestionNumber]: [...existing, { id: `instance-${instanceNumber}`, instanceNumber, answers: {} }] };
    });
  };
  const setAnswer = (question: IQuestionConfig, value: string): void => {
    if (readOnly) return;
    const block = document.getElementById(`question-block-${question.QuestionNumber}`);
    block?.classList.remove(styles.validationError);
    const wasRepeatEnabled = isRepeatEnabled(answers[question.QuestionNumber]);
    const isRepeatTrigger = question.AnswerType === 'switch_repeat' || question.OpensRepeatSection;
    const willRepeatBeEnabled = isRepeatEnabled(value);
    const nextAnswers = { ...answers, [question.QuestionNumber]: value };
    const availableQuestions = new Map(stageQuestions.map(item => [item.QuestionNumber, item]));
    const hiddenQuestionNumbers = new Set<number>();
    // A hidden answer can itself control another question. Re-evaluate until
    // all dependent fields have been cleared as well.
    let didClearAnswer = true;
    while (didClearAnswer) {
      didClearAnswer = false;
      stageQuestions.forEach(item => {
        const isConditional = (item.ConditionFieldNumber || 0) > 0 || (item.ConditionFieldNumber2 || 0) > 0;
        if (isConditional && !visible(item, nextAnswers, availableQuestions)) {
          hiddenQuestionNumbers.add(item.QuestionNumber);
          if (nextAnswers[item.QuestionNumber]) {
            nextAnswers[item.QuestionNumber] = '';
            didClearAnswer = true;
          }
        }
      });
    }
    setAnswers(nextAnswers);
    if (hiddenQuestionNumbers.size) {
      const hidden = Array.from(hiddenQuestionNumbers);
      setComments(current => {
        const next = { ...current };
        // Keep an explicit empty value so saving this form clears an existing
        // persisted comment instead of merging it back into the answer row.
        hidden.forEach(questionNumber => { next[questionNumber] = ''; });
        return next;
      });
      setOpenComments(current => {
        const next = { ...current };
        hidden.forEach(questionNumber => { delete next[questionNumber]; });
        return next;
      });
      setRepeatEntries(current => {
        const next = { ...current };
        hidden.forEach(questionNumber => { next[questionNumber] = []; });
        return next;
      });
      setClearedConditionalAttachments(current => new Set([...Array.from(current), ...hidden]));
      hidden.forEach(questionNumber => props.onFilesSelected?.(questionNumber, []));
    }
    // A repeat toggle creates its first nested instance
    // immediately when it becomes Yes/כן. Additional instances still use the
    // existing explicit action. Switching off clears the nested section.
    if (!isRepeatTrigger) return;
    if (!willRepeatBeEnabled) {
      // Keep an explicit empty collection so a save cannot restore an older
      // nested section, including its answers and pending uploads.
      setRepeatEntries(current => ({ ...current, [question.QuestionNumber]: [] }));
      return;
    }
    if (wasRepeatEnabled === willRepeatBeEnabled) return;
    // Each No -> Yes transition creates one brand-new, empty nested form.
    addRepeatEntry(question.QuestionNumber);
  };
  const updateRepeatAnswer = (triggerQuestionNumber: number, entryId: string, questionNumber: number, value: string): void => {
    setRepeatEntries(current => ({ ...current, [triggerQuestionNumber]: (current[triggerQuestionNumber] || []).map(entry => entry.id === entryId ? { ...entry, answers: { ...entry.answers, [questionNumber]: value } } : entry) }));
    const entry = (repeatEntries[triggerQuestionNumber] || []).find(item => item.id === entryId);
    const repeatedQuestion = repeatSections
      .find(section => section.trigger.QuestionNumber === triggerQuestionNumber)
      ?.questions.find(item => item.QuestionNumber === questionNumber);
    const isNestedRepeatTrigger = !!repeatedQuestion && (repeatedQuestion.AnswerType === 'switch_repeat' || repeatedQuestion.OpensRepeatSection);
    if (!isNestedRepeatTrigger) return;

    if (!isRepeatEnabled(value)) {
      // Repeated Prototype entries form a sequence. When an entry is changed
      // back to No, it no longer requests the following entry, so discard that
      // entry and anything created after it (including their pending files).
      setRepeatEntries(current => {
        const entries = current[triggerQuestionNumber] || [];
        const entryIndex = entries.findIndex(item => item.id === entryId);
        return entryIndex < 0 ? current : { ...current, [triggerQuestionNumber]: entries.slice(0, entryIndex + 1) };
      });
      return;
    }

    if (!isRepeatEnabled(entry?.answers[questionNumber])) {
      addRepeatEntry(triggerQuestionNumber);
    }
  };
  const updateRepeatFiles = (triggerQuestionNumber: number, entryId: string, questionNumber: number, files: File[]): void => {
    setRepeatEntries(current => ({ ...current, [triggerQuestionNumber]: (current[triggerQuestionNumber] || []).map(entry => entry.id === entryId ? { ...entry, files: { ...(entry.files || {}), [questionNumber]: files } } : entry) }));
  };
  const removeRepeatEntry = (triggerQuestionNumber: number, entryId: string): void => {
    setRepeatEntries(current => ({ ...current, [triggerQuestionNumber]: (current[triggerQuestionNumber] || []).filter(entry => entry.id !== entryId) }));
  };
  const renderCommentEditor = (question: IQuestionConfig): React.ReactNode => {
    if (!props.canComment || readOnly || !question.CommentsEnabled) return null;
    const questionNumber = question.QuestionNumber;
    const isOpen = !!openComments[questionNumber];
    const hasComment = !!comments[questionNumber]?.trim();
    return <><button type="button" className={`${styles.commentToggle} ${isOpen ? styles.commentOpen : ''} ${hasComment ? styles.commentPresent : ''}`} onClick={() => setOpenComments(current => ({ ...current, [questionNumber]: !isOpen }))}><span aria-hidden="true">+</span><span>{hasComment ? 'הערה נוספה' : 'הוספת הערה'}</span></button><div className={`${styles.commentPanel} ${isOpen ? styles.commentPanelOpen : ''}`}><textarea className={styles.commentTextarea} value={comments[questionNumber] || ''} onChange={event => setComments(current => ({ ...current, [questionNumber]: event.target.value }))} placeholder="כתבו הערה או הנחיה" /></div></>;
  };
  React.useImperativeHandle(ref, () => ({ validate, submit: async (): Promise<boolean> => { if (readOnly || !validate()) return false; await props.onSave(answers, comments, 'Submitted', repeatEntries); return true; }, saveDraft: async (): Promise<void> => { if (!readOnly) await props.onSave(answers, comments, 'Draft', repeatEntries); } }), [answers, comments, props.onSave, questions, readOnly, repeatEntries]);
  const preventNumberWheelChange = (event: React.WheelEvent<HTMLElement>): void => {
    const target = event.target as HTMLInputElement;
    if (target.tagName === 'INPUT' && target.type === 'number') target.blur();
  };
  const applyPreviousAnswer = (question: IQuestionConfig, previous: string): void => {
    const block = document.getElementById(`question-block-${question.QuestionNumber}`);
    // The comment editor is also a textarea inside this block. Target the
    // question control's stable ID so a previous answer never goes into a
    // comment by mistake.
    const questionField = document.getElementById(`question-${question.QuestionNumber}`);
    const plainField = questionField instanceof HTMLInputElement || questionField instanceof HTMLTextAreaElement ? questionField : undefined;
    let applied = false;

    if (plainField) {
      try {
        plainField.focus();
        plainField.setSelectionRange(0, plainField.value.length);
        applied = document.execCommand('insertText', false, previous);
      } catch (_) {
        // Some browser/input-type combinations do not support text selection.
      }
    } else {
      const editor = questionField instanceof HTMLElement && questionField.getAttribute('contenteditable') === 'true'
        ? questionField
        : block?.querySelector<HTMLElement>('[contenteditable="true"]');
      if (editor) {
        editor.focus();
        const range = document.createRange();
        range.selectNodeContents(editor);
        const selection = window.getSelection();
        selection?.removeAllRanges();
        selection?.addRange(range);
        applied = document.execCommand('insertHTML', false, sanitizePreviousRichText(previous));
      }
    }

    if (!applied) {
      setAnswers(current => ({ ...current, [question.QuestionNumber]: previous }));
    }
  };
  const displayQuestions = questions;
  return <><section className={styles.questionSet} onWheel={preventNumberWheelChange}>{displayQuestions.map(question => {
    const previous = question.AutofillFromPrevious ? previousAnswers[question.QuestionNumber] : undefined;
    const repeatSection = repeatSections.find(section => section.trigger.QuestionNumber === question.QuestionNumber);
    return <React.Fragment key={question.QuestionNumber}>
      <div id={`question-block-${question.QuestionNumber}`} className={styles.questionBlock}>
        {question.AnswerType !== 'static' && <div className={styles.questionHeader}><label className={styles.questionLabel} htmlFor={`question-${question.QuestionNumber}`}>{question.IsQuantitative && question.AnswerType !== 'citygroup' && <span className={(styles as unknown as Record<string, string>).quantHint || 'quant-hint'}><i className="fa-solid fa-hashtag" /> מלא מספר בלבד</span>}<span>{`${question.QuestionNumber}: `}</span>{question.QuestionLabel}{!question.IsOptional && <em>*</em>}</label></div>}
        {question.HelpText && question.AnswerType !== 'static' && <p className={styles.helpText}>{question.HelpText}</p>}
        <div className={previous ? styles.answerComparison : undefined}>
          <div className={styles.currentAnswer}><QuestionRenderer question={question} value={answers[question.QuestionNumber] || ''} municipalities={props.municipalities} authorityValue={props.authorityValue} onMunicipalityChange={props.onMunicipalityChange} allStages={allStages} onChange={value => setAnswer(question, value)} onFilesSelected={props.onFilesSelected} savedAttachments={clearedConditionalAttachments.has(question.QuestionNumber) ? [] : props.savedAttachments?.[question.QuestionNumber]} onDeleteSavedAttachment={att => props.onDeleteSavedAttachment?.(props.selectedStage, question.QuestionNumber, att)} onRenameSavedAttachment={(att, name) => props.onRenameSavedAttachment ? props.onRenameSavedAttachment(props.selectedStage, question.QuestionNumber, att, name) : Promise.resolve(att)} readOnly={readOnly} onRepeatRequested={repeatSection && !readOnly ? () => addRepeatEntry(question.QuestionNumber) : undefined} />{renderCommentEditor(question)}</div>
          {previous && <aside className={styles.previousAnswer}><div className={styles.previousAnswerReadOnlyLabel}>מהשאלון הקודם — לצפייה בלבד</div><div className={styles.previousAnswerHead}><span className={styles.previousAnswerWarning} role="note">⚠ מצריך וידוא</span></div>{RICH_TEXT_ANSWER_TYPES.indexOf(question.AnswerType) !== -1 ? <div className={`${styles.previousAnswerValue} ${styles.previousRichTextValue}`} dangerouslySetInnerHTML={{ __html: sanitizePreviousRichText(previous) }} /> : <div className={styles.previousAnswerValue}>{previous}</div>}{!readOnly && <button type="button" className={styles.copyPreviousButton} onClick={() => applyPreviousAnswer(question, previous)}><span aria-hidden="true">⧉</span>השתמש בטקסט זה</button>}</aside>}
        </div>
      </div>
      {repeatSection && isRepeatEnabled(answers[question.QuestionNumber]) && (repeatEntries[question.QuestionNumber] || []).map((entry, index) => <section className={styles.repeatSection} key={entry.id}><div className={styles.repeatSectionHeader}><h3 className={styles.repeatHeading}>{`מופע ${entry.instanceNumber || index + 1}`}</h3>{!readOnly && <button type="button" className={styles.repeatRemoveButton} onClick={() => removeRepeatEntry(question.QuestionNumber, entry.id)}>הסרת מופע</button>}</div>{repeatSection.questions.length === 0 ? <p className={styles.repeatEmpty}>לא הוגדרו שדות לשכפול. יש להוסיף שאלות מיד אחרי שאלת ההפעלה ברשימת השאלות.</p> : repeatSection.questions.map(repeatedQuestion => <div id={`question-block-${question.QuestionNumber}-${entry.id}-${repeatedQuestion.QuestionNumber}`} className={styles.questionBlock} key={repeatedQuestion.QuestionNumber}>{repeatedQuestion.AnswerType !== 'static' && <div className={styles.questionHeader}><label className={styles.questionLabel}>{repeatedQuestion.IsQuantitative && repeatedQuestion.AnswerType !== 'citygroup' && <span className={(styles as unknown as Record<string, string>).quantHint || 'quant-hint'}><i className="fa-solid fa-hashtag" /> מלא מספר בלבד</span>}{repeatedQuestion.QuestionLabel}{!repeatedQuestion.IsOptional && <em>*</em>}</label></div>}{repeatedQuestion.HelpText && repeatedQuestion.AnswerType !== 'static' && <p className={styles.helpText}>{repeatedQuestion.HelpText}</p>}<QuestionRenderer question={repeatedQuestion} value={entry.answers[repeatedQuestion.QuestionNumber] || ''} municipalities={props.municipalities} authorityValue={props.authorityValue} onMunicipalityChange={props.onMunicipalityChange} allStages={allStages} onChange={value => { if (!readOnly) updateRepeatAnswer(question.QuestionNumber, entry.id, repeatedQuestion.QuestionNumber, value); }} onFilesSelected={(questionNumber, files) => { if (!readOnly) updateRepeatFiles(question.QuestionNumber, entry.id, questionNumber, files); }} savedAttachments={entry.attachments?.[repeatedQuestion.QuestionNumber]} onDeleteSavedAttachment={att => { if (!readOnly) { setRepeatEntries(current => ({ ...current, [question.QuestionNumber]: (current[question.QuestionNumber] || []).map(item => item.id === entry.id ? { ...item, attachments: { ...(item.attachments || {}), [repeatedQuestion.QuestionNumber]: (item.attachments?.[repeatedQuestion.QuestionNumber] || []).filter(a => a.url !== att.url && a.name !== att.name) } } : item) })); props.onDeleteSavedAttachment?.(props.selectedStage, repeatedQuestion.QuestionNumber, att); } }} onRenameSavedAttachment={async (att, name) => { const renamed = props.onRenameSavedAttachment ? await props.onRenameSavedAttachment(props.selectedStage, repeatedQuestion.QuestionNumber, att, name) : { ...att, name }; setRepeatEntries(current => ({ ...current, [question.QuestionNumber]: (current[question.QuestionNumber] || []).map(item => item.id === entry.id ? { ...item, attachments: { ...(item.attachments || {}), [repeatedQuestion.QuestionNumber]: (item.attachments?.[repeatedQuestion.QuestionNumber] || []).map(a => a.url === att.url ? renamed : a) } } : item) })); return renamed; }} readOnly={readOnly} /></div>)}</section>)}
    </React.Fragment>;
  })}</section></>;
});
