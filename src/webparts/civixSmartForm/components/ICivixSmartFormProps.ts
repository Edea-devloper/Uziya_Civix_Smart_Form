export interface ICivixSmartFormProps {
  description: string;
  firstPageHeading?: string;
  firstPageIntroduction?: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  userDisplayName: string;
  userEmail: string;
  municipalities: string[];
  peoplePickerContext: unknown;
  initialForm?: IInitialForm;
  loadPreviousAnswers?: (authority: string, stages: string[]) => Promise<Record<number, string>>;
  teamStages: string[];
  questions: import('./QuestionRenderer').IQuestionConfig[];
  isQuestionsLoading: boolean;
  municipalityDetails: import('./QuestionRenderer').IMunicipality[];
  canComment: boolean;
  onSave: (saveData: IFormSaveData) => Promise<void>;
  onSubmitPdf: (pdfFile: File, stageName?: string, authorityName?: string, submissionDate?: string) => Promise<void>;
  onFilesSelected?: (questionNumber: number, files: File[]) => void;
  onDeleteSavedAttachment?: (attachment: ISavedAttachment) => Promise<void> | void;
  onRenameSavedAttachment?: (attachment: ISavedAttachment, name: string) => Promise<ISavedAttachment>;
  knowledgeBaseHomeUrl?: string;
  questionnaireDashboardUrl?: string;
}

export interface IInitialForm {
  authority: string;
  teamStages: string[];
  submitterName?: string;
  submitterEmail?: string;
  leaderEmails: string[];
  status: 'Draft' | 'Submitted';
  answersByStage: Record<string, Record<number, string>>;
  commentsByStage: Record<string, Record<number, string>>;
  attachmentsByStage: Record<string, Record<number, ISavedAttachment[]>>;
  repeatEntriesByStage?: Record<string, Record<number, IRepeatSectionEntry[]>>;
  isReadOnly: boolean;
  versionHistoryUrl?: string;
}

export interface IRepeatSectionEntry {
  id: string;
  instanceNumber?: number;
  answers: Record<number, string>;
  files?: Record<number, File[]>;
  attachments?: Record<number, ISavedAttachment[]>;
}

export interface ISavedAttachment {
  name: string;
  url: string;
  description?: string;
}

export interface IFormSaveData {
  answers: Record<number, string>;
  comments: Record<number, string>;
  activeStage: string;
  teamStages: string[];
  authority: string;
  files: Record<number, File[]>;
  leaderLogins: string[];
  municipalityUpdate?: { municipalityId: number; values: Record<string, string> };
  status: 'Draft' | 'Submitted';
  repeatEntries?: Record<number, IRepeatSectionEntry[]>;
}
