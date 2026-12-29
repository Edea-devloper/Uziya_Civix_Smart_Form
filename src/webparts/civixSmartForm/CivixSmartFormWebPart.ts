import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneDropdown,
  type IPropertyPaneDropdownOption,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';
import { SPHttpClient } from '@microsoft/sp-http';

import * as strings from 'CivixSmartFormWebPartStrings';
import CivixSmartForm from './components/CivixSmartForm';
import { ICivixSmartFormProps } from './components/ICivixSmartFormProps';
import { IMunicipality, IQuestionConfig } from './components/QuestionRenderer';
import type { IFormSaveData, IInitialForm, IRepeatSectionEntry, ISavedAttachment } from './components/ICivixSmartFormProps';
import { DashboardDataService } from '../civixFormsManagementDashboard/services/DashboardDataService';
import { setInitialFormRuntime } from './components/formRuntimeState';

const PAGE_CHROME_STYLE_ID: string = 'civix-smart-form-page-chrome-style';
const PAGE_CHROME_HIDING_STYLES: string = `
  #SuiteNavWrapper, #spSiteHeader, #spCommandBar, .commandBarWrapper,
  #spLeftNav, #spSiteFooter, #sp-appBar, #CommentsWrapper,
  div[data-automation-id="pageHeader"], div[data-automationid="SimpleFooter"] {
    display: none !important;
  }
  div[data-automation-id="CanvasZone-SectionContainer"] { max-width: none !important; }
  div[data-automation-id="CanvasControl"], div[data-automation-id="CanvasSection"],
  div[data-automation-id="CanvasZone"] { padding: 0 !important; margin: 0 !important; }
  #spPageCanvasContent, #spPageCanvasContent .SPCanvas,
  #spPageCanvasContent .SPCanvas .SPCanvas-canvas { height: 100% !important; }
`;

export interface ICivixSmartFormWebPartProps {
  description: string;
  firstPageHeading?: string;
  firstPageIntroduction?: string;
  authorityListUrl?: string;
  municipalityListId: string;
  questionnaireListId: string;
  documentLibraryId: string;
  targetDocumentLibraryUrl?: string;
  knowledgeBaseHomeUrl?: string;
  questionnaireDashboardUrl?: string;
  /** List that stores the form header, status, and selected stages. */
  dashboardListTitle?: string;
  /** List that stores each form stage's serialized question responses. */
  answersListTitle?: string;
  subFormAnswersListName: string;
  adminGroupId: string;
  programManagerGroupId: string;
  innovationLeaderGroupId: string;
  dataPersonGroupId: string;
}

export default class CivixSmartFormWebPart extends BaseClientSideWebPart<ICivixSmartFormWebPartProps> {

  private _isDarkTheme: boolean = false;
  private _environmentMessage: string = '';
  private _isPageChromeHidden: boolean = true;
  private _isModifierShortcutActive: boolean = false;
  private _municipalityListOptions: IPropertyPaneDropdownOption[] = [];
  private _documentLibraryOptions: IPropertyPaneDropdownOption[] = [];
  private _municipalities: string[] = [];
  private _municipalityDetails: IMunicipality[] = [];
  private _teamStages: string[] = [];
  private _questions: IQuestionConfig[] = [];
  private _isQuestionsLoading: boolean = true;
  private _activeFormId?: number;
  /** Memoised SharePoint lookups that do not change while the page is open. */
  private _memo: Map<string, Promise<unknown>> = new Map();
  /** Folders already ensured in this session. */
  private _ensuredFolders: Map<string, Promise<void>> = new Map();
  /** Permission details read at the start of a save, reused by the stage saves of the same click. */
  private _accessCache?: { formId: number; at: number; details: Promise<{ status: string; submitterEmail: string; authority: string; leaderEmails: string[]; leaderIds: number[] } | undefined> };
  /** The last Dashboard / municipality write, so identical writes from the same click are skipped. */
  private _lastDashboardWrite?: { key: string; at: number; write: Promise<void> };
  private _lastMunicipalityWrite?: { key: string; at: number; write: Promise<void> };
  /** In-flight creation of a new Dashboard item, so parallel stage saves never create duplicates. */
  private _formCreation?: Promise<void>;
  private _finishFormCreation?: () => void;
  /** Forms created on this page, whose stage answer items are all known locally. */
  private _formsCreatedHere: Set<number> = new Set();
  /** Answer items written on this page, keyed by `${formId}|${stage}`, so later saves need not query them. */
  private _knownAnswerItems: Map<string, { id: number; rows: Array<{ questionId: number; answerValue?: string; commentValue?: string; repeatEntries?: IRepeatSectionEntry[] }> }> = new Map();
  private static readonly _SAVE_SESSION_MS: number = 30000;
  private _initialForm?: IInitialForm;
  private _canComment: boolean = false;
  private get _dashboardListTitle(): string {
    const listTitle = this.properties.dashboardListTitle?.trim();
    if (!listTitle) throw new Error('Select the Forms / Dashboard list in the web part properties.');
    return listTitle;
  }

  private get _answersListTitle(): string {
    const listTitle = this.properties.answersListTitle?.trim();
    if (!listTitle) throw new Error('Select the Form Answers list in the web part properties.');
    return listTitle;
  }

  protected get supportsFullWidth(): boolean {
    return true;
  }

  public render(): void {
    setInitialFormRuntime(this._initialForm);
    const element: React.ReactElement<ICivixSmartFormProps> = React.createElement(
      CivixSmartForm,
      {
        description: this.properties.description,
        firstPageHeading: this.properties.firstPageHeading,
        firstPageIntroduction: this.properties.firstPageIntroduction,
        isDarkTheme: this._isDarkTheme,
        environmentMessage: this._environmentMessage,
        userDisplayName: this.context.pageContext.user.displayName,
        userEmail: this.context.pageContext.user.email,
        municipalities: this._municipalities
        , peoplePickerContext: {
          absoluteUrl: this.context.pageContext.web.absoluteUrl,
          msGraphClientFactory: this.context.msGraphClientFactory,
          spHttpClient: this.context.spHttpClient
        }
        , initialForm: this._initialForm
        , loadPreviousAnswers: this._loadPreviousAnswers
        , teamStages: this._teamStages
        , questions: this._questions
        , isQuestionsLoading: this._isQuestionsLoading
        , municipalityDetails: this._municipalityDetails
        , canComment: this._canComment
        , onSave: this._saveDraft
        , onSubmitPdf: this._uploadGeneratedPdf
        , onDeleteSavedAttachment: this._deleteSavedAttachment
        , onRenameSavedAttachment: this._renameSavedAttachment
        , knowledgeBaseHomeUrl: this.properties.knowledgeBaseHomeUrl
        , questionnaireDashboardUrl: this.properties.questionnaireDashboardUrl
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected onInit(): Promise<void> {
    const formId = Number(new URLSearchParams(window.location.search).get('formId'));
    this._activeFormId = Number.isInteger(formId) && formId > 0 ? formId : undefined;
    this._applyPageChromeHidingStyles();
    document.addEventListener('keydown', this._onKeyDown);
    document.addEventListener('keyup', this._onKeyUp);
    // Render the shell immediately.  A configuration or list-permission issue
    // must never leave SharePoint with an empty web part.
    this.render();
    return this._getEnvironmentMessage().then(async message => {
      this._environmentMessage = message;
      // These requests do not depend on one another. Loading them together
      // avoids making the question list wait behind every other list call.
      await Promise.all([
        this._loadMunicipalityListOptions(),
        this._loadDocumentLibraryOptions(),
        this._loadMunicipalities(),
        this._loadTeamStages(),
        this._loadQuestions(),
        this._loadRolePermissions()
      ]);
      await this._loadExistingForm();
      this.render();
    }).catch((error: unknown) => {
      // Individual loaders already handle expected list errors. This protects
      // the initial React render against an unexpected REST/network failure.
      console.error('Civix Smart Form initialization failed:', error);
      this.render();
    });
  }

  private async _loadMunicipalityListOptions(): Promise<void> {
    try {
      const url = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists?$select=Id,Title&$filter=Hidden eq false&$orderby=Title`;
      const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
      if (!response.ok) return;
      const data = await response.json() as { value: Array<{ Id: string; Title: string }> };
      this._municipalityListOptions = data.value.map((list) => ({ key: list.Id, text: list.Title }));
    } catch {
      this._municipalityListOptions = [];
    }
  }

  private async _loadDocumentLibraryOptions(): Promise<void> {
    try {
      const url = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists?$select=Id,Title,BaseTemplate&$filter=Hidden eq false and BaseTemplate eq 101&$orderby=Title`;
      const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
      if (!response.ok) return;
      const data = await response.json() as { value: Array<{ Id: string; Title: string }> };
      this._documentLibraryOptions = data.value.map(library => ({ key: library.Id, text: library.Title }));
    } catch {
      this._documentLibraryOptions = [];
    }
  }

  private async _getAuthorityListContext(): Promise<{ endpoint: string } | undefined> {
    const configuredUrl = this.properties.authorityListUrl?.trim();
    if (!configuredUrl) {
      const listId = this.properties.municipalityListId;
      return listId ? { endpoint: `${this.context.pageContext.web.absoluteUrl}/_api/web/lists(guid'${listId}')` } : undefined;
    }

    const cleanUrl = configuredUrl.replace(/[?#].*$/, '').replace(/\/(?:Forms\/)?[^/]+\.aspx$/i, '').replace(/\/+$/, '');
    let targetWebUrl = this.context.pageContext.web.absoluteUrl;
    let listServerRelativeUrl = cleanUrl;
    if (/^https?:\/\//i.test(cleanUrl)) {
      const parsedUrl = new URL(cleanUrl);
      const listsIndex = parsedUrl.pathname.toLocaleLowerCase().indexOf('/lists/');
      if (listsIndex >= 0) targetWebUrl = `${parsedUrl.origin}${parsedUrl.pathname.slice(0, listsIndex)}`;
      try {
        const pageUrl = encodeURIComponent(cleanUrl.replace(/'/g, "''"));
        const resolverUrl = `${this.context.pageContext.web.absoluteUrl}/_api/SP.Web.GetWebUrlFromPageUrl(@v)?@v='${pageUrl}'`;
        const response = await this.context.spHttpClient.get(resolverUrl, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
        if (response.ok) targetWebUrl = (await response.json() as { value?: string }).value || targetWebUrl;
      } catch {
        // The list URL is still valid when it belongs to the current web.
      }
      listServerRelativeUrl = parsedUrl.pathname;
    }
    listServerRelativeUrl = decodeURIComponent(listServerRelativeUrl).replace(/\/+$/, '');
    if (!listServerRelativeUrl.startsWith('/')) listServerRelativeUrl = `/${listServerRelativeUrl}`;
    return { endpoint: `${targetWebUrl}/_api/web/GetList('${this._escapeOData(listServerRelativeUrl)}')` };
  }

  private async _loadMunicipalities(): Promise<void> {
    let authorityList: { endpoint: string } | undefined;
    try {
      authorityList = await this._getAuthorityListContext();
    } catch {
      authorityList = undefined;
    }
    if (!authorityList) {
      this._municipalities = [];
      this._municipalityDetails = [];
      this.render();
      return;
    }
    try {
      const fieldNames = this._getMunicipalityFieldNames();
      const selectFields = `Id,Title,${fieldNames.sector},${fieldNames.population},${fieldNames.cluster},${fieldNames.features},${fieldNames.mayor}/Title`;
      const url = `${authorityList.endpoint}/items?$select=${selectFields}&$expand=${fieldNames.mayor}&$filter=Title ne null&$orderby=Title&$top=5000`;
      let response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
      // Optional municipality-detail columns must never prevent Q5 from loading.
      if (!response.ok) {
        const fallbackUrl = `${authorityList.endpoint}/items?$select=Id,Title,${fieldNames.sector},${fieldNames.population},${fieldNames.cluster},${fieldNames.features}&$filter=Title ne null&$orderby=Title&$top=5000`;
        response = await this.context.spHttpClient.get(fallbackUrl, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
      }
      // The Authority picker itself only requires Id and Title. Optional
      // municipality-detail columns must never leave its option list empty.
      if (!response.ok) {
        const titleOnlyUrl = `${authorityList.endpoint}/items?$select=Id,Title&$filter=Title ne null&$orderby=Title&$top=5000`;
        response = await this.context.spHttpClient.get(titleOnlyUrl, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
      }
      if (!response.ok) {
        this._municipalities = [];
      } else {
        const data = await response.json() as { value: Array<{ Id: number; Title?: string;[key: string]: unknown }> };
        if (!data.value.some(item => item[fieldNames.mayor])) {
          try {
            const mayorUrl = `${authorityList.endpoint}/items?$select=Id,${fieldNames.mayor}/Title&$expand=${fieldNames.mayor}&$filter=Title ne null&$top=5000`;
            const mayorResponse = await this.context.spHttpClient.get(mayorUrl, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
            if (mayorResponse.ok) {
              const mayors = (await mayorResponse.json() as { value: Array<{ Id: number; [key: string]: unknown }> }).value;
              const mayorsById = new Map<number, unknown>(mayors.map(item => [item.Id, item[fieldNames.mayor]]));
              data.value.forEach(item => { item[fieldNames.mayor] = mayorsById.get(item.Id); });
            }
          } catch {
            // The other authority details remain available if MayorInfo cannot be read.
          }
        }
        this._municipalityDetails = data.value.filter(item => !!item.Title?.trim()).map(item => ({
          Id: item.Id, Title: item.Title as string, Sector: this._municipalityText(item, fieldNames.sector),
          Population: this._municipalityValue(item, fieldNames.population), Cluster: this._municipalityText(item, fieldNames.cluster),
          Mayor: this._municipalityPersonName(item, fieldNames.mayor), Features: this._municipalityText(item, fieldNames.features), fieldNames
        }));
        this._municipalities = this._municipalityDetails.map(item => item.Title.trim());
      }
    } catch {
      this._municipalities = [];
    }
    this.render();
  }

  /** Internal names confirmed for the configured Smart_Municipalities list. */
  private _getMunicipalityFieldNames(): Record<string, string> {
    return {
      sector: 'Sector', population: 'NumberOfResidents', cluster: 'SocioeconomicCluster',
      mayor: 'MayorInfo', features: 'SpecialCharacteristics'
    };
  }

  private _municipalityValue(item: { [key: string]: unknown }, fieldName?: string): string | number | undefined {
    const value = fieldName ? item[fieldName] : undefined;
    return typeof value === 'string' || typeof value === 'number' ? value : undefined;
  }

  private _municipalityText(item: { [key: string]: unknown }, fieldName?: string): string | undefined {
    const value = this._municipalityValue(item, fieldName);
    return value === undefined ? undefined : String(value);
  }

  private _municipalityPersonName(item: { [key: string]: unknown }, fieldName: string): string | undefined {
    const rawPerson = item[fieldName];
    const people = Array.isArray(rawPerson) ? rawPerson : Array.isArray((rawPerson as { results?: unknown[] } | undefined)?.results) ? (rawPerson as { results: unknown[] }).results : rawPerson ? [rawPerson] : [];
    return people.map(person => (person as { Title?: string }).Title || '').filter(Boolean).join(', ') || undefined;
  }

  private async _loadQuestions(): Promise<void> {
    const listId = this.properties.questionnaireListId;
    if (!listId) { this._questions = []; this._isQuestionsLoading = false; this.render(); return; }
    try {
      this._questions = [];
      const baseSelect = 'QuestionLabel,QuestionNumber,Stage,AnswerType,ConditionFieldNumber,ConditionValue,ConditionLogic,ConditionFieldNumber2,ConditionValue2,CrossStageInclude,CommentsEnabled,AutofillFromPrevious,IsQuantitative,IsOptional,HelpText,OptionsJson,PrefillText,PlaceholderText,SortOrder,OpensRepeatSection';
      const url = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists(guid'${listId}')/items?$select=${baseSelect},Challenge&$orderby=SortOrder&$top=5000`;
      let response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
      // Challenge metadata is optional in older questionnaire lists. Do not
      // prevent the entire form from loading when that column is absent.
      if (!response.ok) {
        const fallbackUrl = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists(guid'${listId}')/items?$select=${baseSelect}&$orderby=SortOrder&$top=5000`;
        response = await this.context.spHttpClient.get(fallbackUrl, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
      }
      this._questions = response.ok ? (await response.json() as { value: IQuestionConfig[] }).value : [];
    } catch { this._questions = []; }
    this._isQuestionsLoading = false;
    this.render();
  }

  /** Loads the tenant's configured stage choices from the dashboard list. */
  private async _loadTeamStages(): Promise<void> {
    try {
      const url = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/${this._getListEndpoint(this._dashboardListTitle)}/fields?$select=Choices&$filter=InternalName eq 'TeamStage'`;
      const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
      if (!response.ok) { this._teamStages = []; return; }
      const fields = (await response.json() as { value?: Array<{ Choices?: string[] | { results?: string[] } }> }).value || [];
      const choices = fields[0]?.Choices;
      const values = Array.isArray(choices) ? choices : choices?.results || [];
      this._teamStages = values.filter(value => typeof value === 'string' && Boolean(value.trim()));
    } catch {
      this._teamStages = [];
    }
  }

  private _saveDraft = async (saveData: IFormSaveData): Promise<void> => {
    // A new form is created by exactly one save. Stage saves running in
    // parallel wait only until the Dashboard item exists (not for the whole
    // stage save), then continue in parallel against the same item.
    let isCreator = false;
    if (!this._activeFormId) {
      if (this._formCreation) await this._formCreation;
      else {
        isCreator = true;
        this._formCreation = new Promise<void>(resolve => { this._finishFormCreation = resolve; });
      }
    }
    try {
      await this._saveFormStage(saveData);
    } finally {
      // Also releases waiters when creation failed, so they can retry.
      if (isCreator) this._releaseFormCreation();
    }
  };

  private _releaseFormCreation(): void {
    const finish = this._finishFormCreation;
    this._formCreation = undefined;
    this._finishFormCreation = undefined;
    if (finish) finish();
  }

  /** Short-lived permission details shared by the stage saves of one click. */
  private _getSaveAccessDetails(formId: number): Promise<{ status: string; submitterEmail: string; authority: string; leaderEmails: string[]; leaderIds: number[] } | undefined> {
    const now = Date.now();
    if (!this._accessCache || this._accessCache.formId !== formId || now - this._accessCache.at > CivixSmartFormWebPart._SAVE_SESSION_MS) {
      const details = this._getFormAccessDetails(formId);
      this._accessCache = { formId, at: now, details };
      details.catch(() => { if (this._accessCache?.details === details) this._accessCache = undefined; });
    }
    return this._accessCache.details;
  }

  /** Runs `write` unless an identical write ran within the current save session. */
  private _writeOnce(slot: '_lastDashboardWrite' | '_lastMunicipalityWrite', key: string, write: () => Promise<void>): Promise<void> {
    const now = Date.now();
    const last = this[slot];
    if (last && last.key === key && now - last.at <= CivixSmartFormWebPart._SAVE_SESSION_MS) return last.write;
    const promise = write();
    this[slot] = { key, at: now, write: promise };
    promise.catch(() => { if (this[slot]?.write === promise) this[slot] = undefined; });
    return promise;
  }

  private async _saveFormStage(saveData: IFormSaveData): Promise<void> {
    // Authority is a Single Line of Text column in both form lists. Normalize
    // it once so the exact selected value is sent on the first item creation
    // and on every later update.
    const selectedAuthority = saveData.authority.trim();
    const hasAuthority = !!selectedAuthority;
    // Drafts can be saved before their general details are completed. The
    // client prevents moving to the questionnaire until an authority is set.
    if (!hasAuthority && saveData.status === 'Submitted') throw new Error('Select a municipality before submitting the form.');
    const startFormId = this._activeFormId;
    const userEmail = this.context.pageContext.user.email;
    // Every lookup below is independent, so they run in parallel. Most are
    // cached after the first save and cost no request at all.
    const [roleContext, existingForm, userId, leaderIds, dashboardLeaderFieldName, answerLeaderFieldName, dashboardAuthorityFieldName, answerAuthorityFieldName] = await Promise.all([
      DashboardDataService.getUserRoleContext(this.context, this._roleGroupIds()),
      startFormId ? this._getSaveAccessDetails(startFormId) : Promise.resolve(undefined),
      this._getCurrentUserId(),
      Promise.all(saveData.leaderLogins.map(login => this._resolvePersonId(login))),
      this._getLeaderFieldInternalName(this._dashboardListTitle),
      this._getLeaderFieldInternalName(this._answersListTitle),
      this._getAuthorityTextFieldInternalName(this._dashboardListTitle),
      this._getAuthorityTextFieldInternalName(this._answersListTitle)
    ]);
    if (!DashboardDataService.hasFormAccess(roleContext) && saveData.status === 'Submitted') throw new Error('You do not have permission to submit this form.');
    const isOwnForm = !existingForm || existingForm.submitterEmail.toLowerCase() === userEmail.toLowerCase() || existingForm.leaderEmails.indexOf(userEmail.toLowerCase()) >= 0;
    // Admins and Program Managers can edit every form. Everyone else
    // (including Innovation Leads and Data Persons) can edit their own forms,
    // or forms where they are a leader, whatever the form's status. Any user
    // may save or submit a form for any municipality and stage.
    // Previous rule also required an own form to still be a Draft:
    //   (isOwnForm && (!existingForm || existingForm.status === 'Draft'))
    const canSave = roleContext.isAdmin || roleContext.isProgramManager || isOwnForm;
    if (!canSave) throw new Error('You do not have permission to save this form.');

    // A final submission must always promote a Draft to Submitted. A later
    // draft save must not downgrade an already completed form.
    const formStatus = saveData.status === 'Submitted' || (!!existingForm && !DashboardDataService.isDraftStatus(existingForm.status)) ? 'Submitted' : 'Draft';
    // A dashboard item represents one form submission and one stage. The UI
    // and SharePoint TeamStage column are both single-select, so persist one
    // scalar value rather than an array.
    const selectedStage = saveData.teamStages[0] || saveData.activeStage;
    const dashboardPayload: Record<string, string | string[] | number | number[] | null> = {
      Title: `Questionnaire: ${selectedStage}`,
      Status: formStatus,
      TeamStage: selectedStage,
      // Drafts remain incomplete; only a final submission receives a completion timestamp.
      CompletionDate: saveData.status === 'Submitted' ? new Date().toISOString() : null
    };
    dashboardPayload[dashboardAuthorityFieldName] = selectedAuthority;
    if (dashboardLeaderFieldName) {
      // With the nometadata REST format SharePoint expects a JSON array for a
      // multi-person field. The OData { results: [...] } wrapper is rejected
      // with “StartObject ... StartArray was expected”.
      Object.assign(dashboardPayload, { [`${dashboardLeaderFieldName}Id`]: leaderIds });
    }

    // The stage's existing answer item is read while the Dashboard item is written.
    const answerItemPromise = startFormId && saveData.activeStage ? this._getKnownOrSavedAnswerItem(startFormId, saveData.activeStage) : Promise.resolve(undefined);
    const municipalityUpdate = saveData.municipalityUpdate;
    const municipalityWrite = municipalityUpdate && Object.keys(municipalityUpdate.values).length
      ? this._writeOnce('_lastMunicipalityWrite', JSON.stringify(municipalityUpdate), () => this._updateMunicipalityItem(municipalityUpdate.municipalityId, municipalityUpdate.values))
      : Promise.resolve();
    let dashboardWrite: Promise<void>;
    if (startFormId) {
      // Every stage save of one click sends the same Dashboard values; only the first is written.
      // CompletionDate is excluded from the key because it is a fresh timestamp on each call.
      const { CompletionDate, ...comparable } = dashboardPayload;
      const key = JSON.stringify({ formId: startFormId, ...comparable, completed: CompletionDate !== null });
      dashboardWrite = this._writeOnce('_lastDashboardWrite', key, () => this._updateItem(this._dashboardListTitle, startFormId, dashboardPayload));
    } else {
      const { CompletionDate, ...comparable } = dashboardPayload;
      Object.assign(dashboardPayload, { SubmitterNameId: userId, SubmitterEmail: userEmail });
      dashboardWrite = this._createItem(this._dashboardListTitle, dashboardPayload).then(id => {
        this._activeFormId = id;
        this._formsCreatedHere.add(id);
        const now = Date.now();
        // Stage saves waiting on this creation would send the same values: record
        // the write so they skip it, and seed the permission details so they need
        // not read the item back.
        this._lastDashboardWrite = { key: JSON.stringify({ formId: id, ...comparable, completed: CompletionDate !== null }), at: now, write: Promise.resolve() };
        this._accessCache = { formId: id, at: now, details: Promise.resolve({ status: formStatus, submitterEmail: userEmail, authority: selectedAuthority, leaderEmails: [], leaderIds }) };
        this._releaseFormCreation();
      });
    }
    const [, , existingAnswer] = await Promise.all([dashboardWrite, municipalityWrite, answerItemPromise]);
    const formId = this._activeFormId as number;
    // Keep the cached permission details in step with what was just written, so
    // a later save in the same session never downgrades a submitted form.
    if (this._accessCache?.formId === formId && formStatus === 'Submitted') {
      const cached = this._accessCache.details;
      this._accessCache = { ...this._accessCache, details: cached.then(details => details ? { ...details, status: 'Submitted' } : details) };
    }

    // The General Details step has no stage answers; the Dashboard item holds everything it needs.
    if (!saveData.activeStage) return;

    const existingAnswerId = existingAnswer?.id;
    const existingAnswerRows = existingAnswer?.rows || [];
    const existingByQuestion = existingAnswerRows.reduce((result: Record<number, { answerValue?: string; commentValue?: string; repeatEntries?: IRepeatSectionEntry[] }>, row) => { result[row.questionId] = row; return result; }, {});
    const answerRows = Object.keys({ ...saveData.answers, ...saveData.comments, ...saveData.repeatEntries, ...existingByQuestion }).map(questionNumber => {
      const questionId = Number(questionNumber);
      const question = this._questions.filter(item => item.QuestionNumber === questionId)[0];
      const hasCurrentAnswer = Object.prototype.hasOwnProperty.call(saveData.answers, questionId);
      const hasCurrentComment = Object.prototype.hasOwnProperty.call(saveData.comments, questionId);
      const row: { questionId: number; questionLabel: string; isQuantitative?: boolean; answerValue: string; commentValue?: string; repeatEntries?: IRepeatSectionEntry[] } = {
        questionId,
        questionLabel: question?.QuestionLabel || `Question ${questionId}`,
        isQuantitative: !!(question?.IsQuantitative),
        answerValue: hasCurrentAnswer ? saveData.answers[questionId] || '' : existingByQuestion[questionId]?.answerValue || ''
      };
      const commentValue = hasCurrentComment ? saveData.comments[questionId] : existingByQuestion[questionId]?.commentValue;
      if (commentValue) row.commentValue = commentValue;
      if (saveData.repeatEntries && Object.prototype.hasOwnProperty.call(saveData.repeatEntries, questionId)) row.repeatEntries = saveData.repeatEntries[questionId];
      else if (existingByQuestion[questionId]?.repeatEntries) row.repeatEntries = existingByQuestion[questionId].repeatEntries;
      return row;
    });
    const answerPayload: Record<string, string | string[] | number | number[] | null> = {
      Title: `${formId}-${saveData.activeStage}`,
      FormIDId: formId,
      TeamStage: saveData.activeStage,
      FormAnswer: JSON.stringify(answerRows.map(row => row.repeatEntries
        ? { ...row, repeatEntries: this._serialiseRepeatEntries({ [row.questionId]: row.repeatEntries })[row.questionId] }
        : row))
    };
    answerPayload[answerAuthorityFieldName] = selectedAuthority;
    if (answerLeaderFieldName) Object.assign(answerPayload, { [`${answerLeaderFieldName}Id`]: leaderIds });
    if (!existingAnswerId) Object.assign(answerPayload, { SubmitterNameId: userId, SubmitterEmail: userEmail });
    const answerItemId = existingAnswerId || await this._createItem(this._answersListTitle, answerPayload);
    if (existingAnswerId) await this._updateItem(this._answersListTitle, answerItemId, answerPayload);
    this._knownAnswerItems.set(`${formId}|${saveData.activeStage}`, { id: answerItemId, rows: answerRows });
    const files = Object.keys(saveData.files).reduce((all: Array<{ questionNumber: number; file: File }>, questionNumber) => {
      saveData.files[Number(questionNumber)].forEach(file => all.push({ questionNumber: Number(questionNumber), file }));
      return all;
    }, []);
    const postSaveTasks: Array<Promise<void>> = [];
    if (saveData.repeatEntries && Object.keys(saveData.repeatEntries).length) postSaveTasks.push(this._saveRepeatSections(answerItemId, saveData.repeatEntries));
    if (files.length) postSaveTasks.push(this._uploadFiles(files, answerItemId, saveData.activeStage, selectedAuthority));
    if (saveData.repeatEntries) postSaveTasks.push(this._uploadRepeatFiles(saveData.repeatEntries, answerItemId, saveData.activeStage, selectedAuthority));
    await Promise.all(postSaveTasks);
  }

  private _roleGroupIds(): { adminGroupId: string; programManagerGroupId: string; innovationLeaderGroupId: string; dataPersonGroupId: string } {
    return { adminGroupId: this.properties.adminGroupId, programManagerGroupId: this.properties.programManagerGroupId, innovationLeaderGroupId: this.properties.innovationLeaderGroupId, dataPersonGroupId: this.properties.dataPersonGroupId };
  }

  /** Updates the selected municipality item only; this method never creates a municipality record. */
  private async _updateMunicipalityItem(itemId: number, values: Record<string, string>): Promise<void> {
    const authorityList = await this._getAuthorityListContext();
    if (!authorityList || !itemId) return;
    const response = await this.context.spHttpClient.post(`${authorityList.endpoint}/items(${itemId})`, SPHttpClient.configurations.v1, {
      headers: { Accept: 'application/json;odata=nometadata', 'Content-Type': 'application/json', 'IF-MATCH': '*', 'X-HTTP-Method': 'MERGE' },
      body: JSON.stringify(values)
    });
    if (!response.ok) throw new Error('Unable to update the selected municipality record.');
  }

  private async _loadRolePermissions(): Promise<void> {
    const role = await DashboardDataService.getUserRoleContext(this.context, this._roleGroupIds());
    this._canComment = role.isAdmin || role.isProgramManager;
    this.render();
  }

  private async _loadExistingForm(): Promise<void> {
    if (!this._activeFormId) return;
    const role = await DashboardDataService.getUserRoleContext(this.context, this._roleGroupIds());
    const access = await this._getFormAccessDetails(this._activeFormId);
    if (!access || !await this._canAccessExistingForm(access, role)) {
      // Do not load a form just because a user guessed or received its URL.
      this._activeFormId = undefined;
      return;
    }
    const webUrl = this.context.pageContext.web.absoluteUrl;
    const formUrl = `${webUrl}/_api/web/lists/${this._getListEndpoint(this._dashboardListTitle)}/items(${this._activeFormId})?$select=Status,TeamStage,Authority,Author/Title,Author/EMail,SubmitterName/Title,SubmitterEmail&$expand=Author,SubmitterName`;
    const answersUrl = `${webUrl}/_api/web/lists/${this._getListEndpoint(this._answersListTitle)}/items?$select=Id,TeamStage,FormAnswer&$filter=FormIDId eq ${this._activeFormId}&$top=500`;
    const [formResponse, answersResponse] = await Promise.all([
      this.context.spHttpClient.get(formUrl, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } }),
      this.context.spHttpClient.get(answersUrl, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } })
    ]);
    if (!formResponse.ok) return;
    const form = await formResponse.json() as { Status?: 'Draft' | 'Submitted'; TeamStage?: string | string[]; Authority?: string; Author?: { Title?: string; EMail?: string }; SubmitterName?: { Title?: string }; SubmitterEmail?: string };
    const answerItems = answersResponse.ok ? (await answersResponse.json() as { value: Array<{ Id: number; TeamStage?: string; FormAnswer?: string }> }).value : [];
    const answersByStage: Record<string, Record<number, string>> = {}; const commentsByStage: Record<string, Record<number, string>> = {}; const repeatEntriesByStage: Record<string, Record<number, IRepeatSectionEntry[]>> = {};
    for (const item of answerItems) {
      const stage = item.TeamStage || '';
      if (!stage) continue;
      try {
        const rows = JSON.parse(item.FormAnswer || '[]') as Array<{ questionId: number; answerValue?: string; commentValue?: string; repeatEntries?: IRepeatSectionEntry[] }>;
        answersByStage[stage] = {}; commentsByStage[stage] = {}; repeatEntriesByStage[stage] = {};
        rows.forEach(row => {
          answersByStage[stage][row.questionId] = row.answerValue || '';
          if (row.commentValue) commentsByStage[stage][row.questionId] = row.commentValue;
          if (Array.isArray(row.repeatEntries)) repeatEntriesByStage[stage][row.questionId] = this._restoreRepeatEntries({ [row.questionId]: row.repeatEntries })[row.questionId] || [];
        });
        const trigger = this._questions.find(question => question.Stage === stage && question.AnswerType === 'switch_repeat' && question.OpensRepeatSection);
        if (trigger) {
          const savedInstances = await this._loadRepeatSections(item.Id);
          if (Object.keys(savedInstances).length) repeatEntriesByStage[stage] = { ...repeatEntriesByStage[stage], ...savedInstances };
        }
      } catch { /* Ignore malformed historical rows. */ }
    }
    const attachmentsByStage = await this._loadFormAttachments(answerItems);
    await this._loadRepeatAttachments(answerItems, repeatEntriesByStage);
    const leaderEmails = await this._loadFormLeaderEmails();
    const status = form.Status || 'Draft';
    const listResponse = await this.context.spHttpClient.get(`${webUrl}/_api/web/lists/${this._getListEndpoint(this._dashboardListTitle)}?$select=Id`, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
    const listId = listResponse.ok ? (await listResponse.json() as { Id: string }).Id : '';
    const savedAuthority = form.Authority?.trim() || '';
    const savedStages = Array.isArray(form.TeamStage)
      ? form.TeamStage
      : form.TeamStage?.trim() ? [form.TeamStage.trim()] : [];
    this._initialForm = { authority: savedAuthority, teamStages: savedStages, submitterName: form.Author?.Title || form.SubmitterName?.Title || '', submitterEmail: form.Author?.EMail || form.SubmitterEmail || '', leaderEmails, status, answersByStage, commentsByStage, attachmentsByStage, repeatEntriesByStage, isReadOnly: false /* Read-only mode temporarily disabled; every user can edit. Original rule: status === 'Submitted' && (role.isInnovationLead || role.isDataPerson) && !role.isAdmin && !role.isProgramManager */, versionHistoryUrl: status === 'Draft' && listId ? `${webUrl}/_layouts/15/versions.aspx?list=${listId}&ID=${this._activeFormId}` : undefined };
    this.render();
  }

  /** Loads file links from the configured document library for display in edit mode. */
  private async _loadFormAttachments(answerItems: Array<{ Id: number; TeamStage?: string }>): Promise<Record<string, Record<number, ISavedAttachment[]>>> {
    const attachments: Record<string, Record<number, ISavedAttachment[]>> = {};
    if (!this.properties.documentLibraryId || !answerItems.length) return attachments;
    const webUrl = this.context.pageContext.web.absoluteUrl;
    await Promise.all(answerItems.map(async answerItem => {
      const stageName = answerItem.TeamStage || 'General';
      const endpoint = `${webUrl}/_api/web/lists(guid'${this.properties.documentLibraryId}')/items?$select=FileLeafRef,FileRef,Title&$filter=FormIDId eq ${answerItem.Id} and FSObjType eq 0&$top=500`;
      try {
        const response = await this.context.spHttpClient.get(endpoint, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
        if (!response.ok) return;
        const files = (await response.json() as { value: Array<{ FileLeafRef?: string; FileRef?: string; Title?: string }> }).value;
        files.forEach(file => {
          const fileUrl = file.FileRef || '';
          if (/\/Repeat-\d+\//.test(fileUrl)) return;
          const questionMatch = /\/Question-(\d+)\//.exec(fileUrl) || /\/Q(\d+)-/.exec(fileUrl);
          const questionNumber = Number(questionMatch?.[1]);
          if (!questionNumber || !fileUrl) return;
          if (!attachments[stageName]) attachments[stageName] = {};
          if (!attachments[stageName][questionNumber]) attachments[stageName][questionNumber] = [];
          attachments[stageName][questionNumber].push({ name: file.FileLeafRef || fileUrl.split('/').pop() || 'Attachment', url: fileUrl.split('/').map(encodeURIComponent).join('/'), description: file.Title || '' });
        });
      } catch {
        // A missing/renamed document library must not prevent the form from opening.
      }
    }));
    return attachments;
  }

  /** Restores files stored below Repeat-{trigger}/Instance-{number}/Question-{number}. */
  private async _loadRepeatAttachments(answerItems: Array<{ Id: number; TeamStage?: string }>, repeatEntriesByStage: Record<string, Record<number, IRepeatSectionEntry[]>>): Promise<void> {
    if (!this.properties.documentLibraryId) return;
    const webUrl = this.context.pageContext.web.absoluteUrl;
    await Promise.all(answerItems.map(async answerItem => {
      const stageName = answerItem.TeamStage || 'General';
      const entriesByTrigger = repeatEntriesByStage[stageName];
      if (!entriesByTrigger || !Object.keys(entriesByTrigger).length) return;
      const endpoint = `${webUrl}/_api/web/lists(guid'${this.properties.documentLibraryId}')/items?$select=FileLeafRef,FileRef&$filter=FormIDId eq ${answerItem.Id} and FSObjType eq 0&$top=500`;
      try {
        const response = await this.context.spHttpClient.get(endpoint, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
        if (!response.ok) return;
        const files = (await response.json() as { value: Array<{ FileLeafRef?: string; FileRef?: string }> }).value;
        files.forEach(file => {
          const fileUrl = file.FileRef || '';
          const match = /\/Repeat-(\d+)\/Instance-(\d+)\/Question-(\d+)\//.exec(fileUrl);
          if (!match) return;
          const triggerNumber = Number(match[1]); const instanceNumber = Number(match[2]); const questionNumber = Number(match[3]);
          const entry = (entriesByTrigger[triggerNumber] || []).find(item => (item.instanceNumber || 0) === instanceNumber);
          if (!entry || !fileUrl) return;
          if (!entry.attachments) entry.attachments = {};
          if (!entry.attachments[questionNumber]) entry.attachments[questionNumber] = [];
          entry.attachments[questionNumber].push({ name: file.FileLeafRef || fileUrl.split('/').pop() || 'Attachment', url: fileUrl.split('/').map(encodeURIComponent).join('/') });
        });
      } catch {
        // Attachment access must not prevent the form or its repeat answers from opening.
      }
    }));
  }

  /** Supports both the corrected and legacy internal names without blocking form loading. */
  private _getLeaderFieldInternalName(listTitle: string = this._dashboardListTitle): Promise<string | undefined> {
    return this._cached(`leaderField:${listTitle}`, () => this._fetchLeaderFieldInternalName(listTitle));
  }

  /**
   * Uses the Authority text column's actual internal name. SharePoint keeps an
   * old internal name when a column is deleted and recreated, even when the
   * visible column title is still "Authority".
   */
  private _getAuthorityTextFieldInternalName(listTitle: string): Promise<string> {
    return this._cached(`authorityTextField:${listTitle}`, async () => {
      const endpoint = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/${this._getListEndpoint(listTitle)}/fields?$select=Title,InternalName,TypeAsString&$filter=Title eq 'Authority'`;
      try {
        const response = await this.context.spHttpClient.get(endpoint, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
        if (!response.ok) return 'Authority';
        const fields = (await response.json() as { value: Array<{ Title?: string; InternalName?: string; TypeAsString?: string }> }).value;
        const textField = fields.find(field => field.TypeAsString === 'Text' && field.InternalName);
        return textField?.InternalName || 'Authority';
      } catch {
        return 'Authority';
      }
    });
  }

  private async _fetchLeaderFieldInternalName(listTitle: string): Promise<string | undefined> {
    const endpoint = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/${this._getListEndpoint(listTitle)}/fields?$select=InternalName&$filter=InternalName eq 'NameOfLenders' or InternalName eq 'NameOfLanders'`;
    try {
      const response = await this.context.spHttpClient.get(endpoint, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
      if (!response.ok) return undefined;
      const fields = (await response.json() as { value: Array<{ InternalName: string }> }).value;
      return fields.some(field => field.InternalName === 'NameOfLenders') ? 'NameOfLenders' : fields[0]?.InternalName;
    } catch {
      return undefined;
    }
  }

  private async _loadFormLeaderEmails(): Promise<string[]> {
    if (!this._activeFormId) return [];
    const fieldName = await this._getLeaderFieldInternalName(this._dashboardListTitle);
    if (!fieldName) return [];
    const endpoint = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/${this._getListEndpoint(this._dashboardListTitle)}/items(${this._activeFormId})?$select=${fieldName}/EMail&$expand=${fieldName}`;
    try {
      const response = await this.context.spHttpClient.get(endpoint, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
      if (!response.ok) return [];
      const item = await response.json() as { [key: string]: { EMail?: string } | Array<{ EMail?: string }> | undefined };
      const people = item[fieldName];
      const selectedPeople = Array.isArray(people) ? people : people ? [people] : [];
      return selectedPeople.map(person => person.EMail || '').filter(Boolean);
    } catch {
      return [];
    }
  }

  /** Returns answers from the newest submitted forms for the selected municipality and stages.
   * This is deliberately separate from the current form so users must explicitly
   * verify and copy a previous value before it becomes their new answer. */
  private _loadPreviousAnswers = async (authority: string, stages: string[]): Promise<Record<number, string>> => {
    if (!authority || !stages.length) return {};
    const escapedAuthority = authority.replace(/'/g, "''");
    const webUrl = this.context.pageContext.web.absoluteUrl;
    const filterParts = [
      `Authority eq '${escapedAuthority}'`,
      `(Status eq 'Submitted' or Status eq 'טופס מלא')`
    ];
    if (this._activeFormId) {
      filterParts.push(`Id ne ${this._activeFormId}`);
    }
    const formsUrl = `${webUrl}/_api/web/lists/${this._getListEndpoint(this._dashboardListTitle)}/items?$select=Id,TeamStage&$filter=${encodeURIComponent(filterParts.join(' and '))}&$orderby=Modified desc&$top=500`;
    const formsResponse = await this.context.spHttpClient.get(formsUrl, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
    if (!formsResponse.ok) return {};
    const forms = await formsResponse.json() as { value: Array<{ Id: number; TeamStage?: string[] | string }> };
    const normaliseStage = (value: string): string => value.trim().toLocaleLowerCase();
    const wantedStages = new Set(stages.map(normaliseStage));
    const priorFormIds = forms.value.filter(form => {
      const formStages = Array.isArray(form.TeamStage) ? form.TeamStage : String(form.TeamStage || '').split(/;#|\r?\n|,/);
      return formStages.some(stage => wantedStages.has(normaliseStage(stage)));
    }).map(form => form.Id);
    if (!priorFormIds.length) return {};
    const formRank = new Map<number, number>(priorFormIds.map((id, index) => [id, index]));
    const answerFilter = encodeURIComponent(`Authority eq '${escapedAuthority}'`);
    const answersUrl = `${webUrl}/_api/web/lists/${this._getListEndpoint(this._answersListTitle)}/items?$select=FormIDId,TeamStage,FormAnswer&$filter=${answerFilter}&$top=5000`;
    const answersResponse = await this.context.spHttpClient.get(answersUrl, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
    if (!answersResponse.ok) return {};
    const result: Record<number, string> = {};
    const items = (await answersResponse.json() as { value: Array<{ FormIDId?: number; TeamStage?: string; FormAnswer?: string }> }).value
      .filter(item => item.FormIDId !== undefined && formRank.has(item.FormIDId))
      .sort((first, second) => (formRank.get(first.FormIDId as number) || 0) - (formRank.get(second.FormIDId as number) || 0));
    items.forEach(item => {
      if (!wantedStages.has(normaliseStage(item.TeamStage || ''))) return;
      try {
        (JSON.parse(item.FormAnswer || '[]') as Array<{ questionId: number; answerValue?: string }>).forEach(answer => {
          // Forms are ordered newest first, so keep the most recent answer for each question.
          if (typeof answer.questionId === 'number' && answer.answerValue && !result[answer.questionId]) result[answer.questionId] = answer.answerValue;
        });
      } catch { /* Ignore malformed answer rows. */ }
    });
    return result;
  };

  private async _getFormAccessDetails(formId: number): Promise<{ status: string; submitterEmail: string; authority: string; leaderEmails: string[]; leaderIds: number[] } | undefined> {
    const leaderField = await this._getLeaderFieldInternalName(this._dashboardListTitle);
    const leaderSelect = leaderField ? `,${leaderField}/Id,${leaderField}/EMail` : '';
    const leaderExpand = leaderField ? `&$expand=${leaderField}` : '';
    const url = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/${this._getListEndpoint(this._dashboardListTitle)}/items(${formId})?$select=Status,SubmitterEmail,Authority${leaderSelect}${leaderExpand}`;
    const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
    if (response.status === 404) return undefined;
    if (!response.ok) throw new Error('Unable to verify permission for this form.');
    const item = await response.json() as { Status?: string; SubmitterEmail?: string; Authority?: string; [key: string]: unknown };
    const people = leaderField ? item[leaderField] : undefined;
    const leaders = (Array.isArray(people) ? people : people ? [people] : []) as Array<{ Id?: number; EMail?: string }>;
    return { status: item.Status || 'Draft', submitterEmail: item.SubmitterEmail || '', authority: item.Authority || '', leaderEmails: leaders.map(person => (person.EMail || '').toLowerCase()).filter(Boolean), leaderIds: leaders.map(person => Number(person.Id)).filter(id => Number.isInteger(id) && id > 0) };
  }

  /** Client-side defence for deep links. SharePoint list item permissions are
   * still the server-side enforcement point (see docs/employee-access.md). */
  private async _canAccessExistingForm(
    form: { submitterEmail: string; authority: string; leaderEmails: string[] },
    role: Awaited<ReturnType<typeof DashboardDataService.getUserRoleContext>>
  ): Promise<boolean> {
    if (role.isAdmin || role.isProgramManager) return true;
    if (form.submitterEmail.toLocaleLowerCase() === this.context.pageContext.user.email.toLocaleLowerCase()) return true;
    if (form.leaderEmails.indexOf(this.context.pageContext.user.email.toLocaleLowerCase()) >= 0) return true;
    return false;
  }

  private _getCurrentUserId(): Promise<number> {
    return this._cached('currentUserId', () => this._fetchCurrentUserId());
  }

  private async _fetchCurrentUserId(): Promise<number> {
    const url = `${this.context.pageContext.web.absoluteUrl}/_api/web/currentuser?$select=Id`;
    const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
    if (!response.ok) throw new Error('Unable to resolve the current SharePoint user.');
    return (await response.json() as { Id: number }).Id;
  }

  private _resolvePersonId(login: string): Promise<number> {
    const numericId = Number(login);
    if (Number.isInteger(numericId) && numericId > 0) return Promise.resolve(numericId);
    return this._cached(`person:${login.toLocaleLowerCase()}`, () => this._ensurePersonId(login));
  }

  private async _ensurePersonId(login: string): Promise<number> {
    const logonName = login.indexOf('|') >= 0 ? login : `i:0#.f|membership|${login}`;
    const url = `${this.context.pageContext.web.absoluteUrl}/_api/web/ensureuser`;
    const response = await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata', 'Content-Type': 'application/json' }, body: JSON.stringify({ logonName }) });
    if (!response.ok) throw new Error(`Unable to resolve the selected person '${login}'.`);
    return (await response.json() as { Id: number }).Id;
  }

  private async _getAuthorityId(authority: string): Promise<number> {
    const authorityList = await this._getAuthorityListContext();
    if (!authorityList) throw new Error('Set the Authority List URL in the web part properties.');
    const escapedAuthority = authority.replace(/'/g, "''");
    const url = `${authorityList.endpoint}/items?$select=Id&$filter=Title eq '${escapedAuthority}'&$top=1`;
    const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
    const data = response.ok ? await response.json() as { value: Array<{ Id: number }> } : { value: [] };
    if (!data.value.length) throw new Error(`Authority '${authority}' was not found in the Authority List.`);
    return data.value[0].Id;
  }

  /** Uses the answer item already written on this page when known; otherwise reads it. */
  private _getKnownOrSavedAnswerItem(formId: number, stage: string): Promise<{ id: number; rows: Array<{ questionId: number; answerValue?: string; commentValue?: string; repeatEntries?: IRepeatSectionEntry[] }> } | undefined> {
    const known = this._knownAnswerItems.get(`${formId}|${stage}`);
    if (known) return Promise.resolve(known);
    // A form created on this page has no answer items other than those recorded above.
    if (this._formsCreatedHere.has(formId)) return Promise.resolve(undefined);
    return this._getAnswerItem(formId, stage);
  }

  /** Reads a stage's answer item and its saved rows in one request. */
  private async _getAnswerItem(formId: number, stage: string): Promise<{ id: number; rows: Array<{ questionId: number; answerValue?: string; commentValue?: string; repeatEntries?: IRepeatSectionEntry[] }> } | undefined> {
    const filter = `FormIDId eq ${formId} and TeamStage eq '${this._escapeOData(stage)}'`;
    const url = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/${this._getListEndpoint(this._answersListTitle)}/items?$select=Id,FormAnswer&$filter=${encodeURIComponent(filter)}&$top=1`;
    const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
    if (!response.ok) return undefined;
    const item = (await response.json() as { value: Array<{ Id: number; FormAnswer?: string }> }).value[0];
    if (!item) return undefined;
    let rows: Array<{ questionId: number; answerValue?: string; commentValue?: string; repeatEntries?: IRepeatSectionEntry[] }> = [];
    try {
      rows = JSON.parse(item.FormAnswer || '[]');
      rows.forEach(row => {
        if (Array.isArray(row.repeatEntries)) row.repeatEntries = this._restoreRepeatEntries({ [row.questionId]: row.repeatEntries })[row.questionId] || [];
      });
    } catch { rows = []; }
    return { id: item.Id, rows };
  }

  private async _getAnswerItemId(formId: number, stage: string): Promise<number | undefined> {
    const escapedStage = stage.replace(/'/g, "''");
    const filter = `FormIDId eq ${formId} and TeamStage eq '${escapedStage}'`;
    const url = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/${this._getListEndpoint(this._answersListTitle)}/items?$select=Id&$filter=${encodeURIComponent(filter)}&$top=1`;
    const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
    const data = response.ok ? await response.json() as { value: Array<{ Id: number }> } : { value: [] };
    return data.value.length ? data.value[0].Id : undefined;
  }

  /**
   * Converts UI-friendly numeric answer keys to readable JSON. Numeric keys
   * remain in memory because rendering, conditions and attachments depend on
   * them; SharePoint receives question labels and answers instead.
   */
  private _serialiseRepeatEntries(repeatEntries: Record<number, IRepeatSectionEntry[]>): Record<number, Array<{ id: string; instanceNumber: number; answers: Record<string, string> }>> {
    return Object.keys(repeatEntries).reduce<Record<number, Array<{ id: string; instanceNumber: number; answers: Record<string, string> }>>>((all, triggerNumber) => {
      all[Number(triggerNumber)] = (repeatEntries[Number(triggerNumber)] || []).map((entry, index) => {
        const instanceNumber = entry.instanceNumber || index + 1;
        const answers = Object.keys(entry.answers || {}).reduce<Record<string, string>>((values, questionNumber) => {
          const question = this._questions.find(item => item.QuestionNumber === Number(questionNumber));
          values[question?.QuestionLabel || `Question ${questionNumber}`] = entry.answers[Number(questionNumber)] || '';
          return values;
        }, {});
        return { id: `instance-${instanceNumber}`, instanceNumber, answers };
      });
      return all;
    }, {});
  }

  /** Restores both readable current JSON and legacy numeric-key JSON. */
  private _restoreRepeatEntries(rawEntries: Record<number, Array<{ id?: string; instanceNumber?: number; answers?: Record<string, string> }>>): Record<number, IRepeatSectionEntry[]> {
    return Object.keys(rawEntries || {}).reduce<Record<number, IRepeatSectionEntry[]>>((all, triggerNumber) => {
      all[Number(triggerNumber)] = (rawEntries[Number(triggerNumber)] || []).map((entry, index) => {
        const instanceNumber = entry.instanceNumber || index + 1;
        const answers = Object.keys(entry.answers || {}).reduce<Record<number, string>>((values, key) => {
          const legacyNumber = Number(key);
          const questionNumber = Number.isFinite(legacyNumber) && key.trim() !== ''
            ? legacyNumber
            : this._questions.find(question => question.QuestionLabel.trim() === key.trim())?.QuestionNumber;
          if (questionNumber) values[questionNumber] = entry.answers?.[key] || '';
          return values;
        }, {});
        return { id: `instance-${instanceNumber}`, instanceNumber, answers };
      });
      return all;
    }, {});
  }

  /** Stores all inline repeat instances as one JSON value under the stage-answer lookup. */
  private async _saveRepeatSections(triggerAnswerId: number, repeatEntries: Record<number, IRepeatSectionEntry[]>): Promise<void> {
    const listName = this.properties.subFormAnswersListName?.trim();
    if (!listName) throw new Error('Select the SubForm Answers list in the Web Part properties before saving repeated sections.');
    const lookupColumn = 'TriggerAnswerId';
    const answerColumn = 'FormAnswer';
    const listEndpoint = this._getListEndpoint(listName);
    const lookupField = await this._getLookupFieldNames(listEndpoint, lookupColumn);
    const filter = `${lookupField.valueName} eq ${triggerAnswerId}`;
    const lookupUrl = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/${listEndpoint}/items?$select=Id&$filter=${encodeURIComponent(filter)}&$top=1`;
    const lookupResponse = await this.context.spHttpClient.get(lookupUrl, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
    const existing = lookupResponse.ok ? await lookupResponse.json() as { value: Array<{ Id: number }> } : { value: [] };
    const payload: Record<string, string | number> = {
      Title: String(triggerAnswerId),
      [lookupField.valueName]: triggerAnswerId,
      [answerColumn]: JSON.stringify(this._serialiseRepeatEntries(repeatEntries))
    };
    if (existing.value.length) await this._updateItem(listName, existing.value[0].Id, payload);
    else await this._createItem(listName, payload);
  }

  private async _loadRepeatSections(triggerAnswerId: number): Promise<Record<number, IRepeatSectionEntry[]>> {
    const listName = this.properties.subFormAnswersListName?.trim();
    if (!listName) return {};
    const lookupColumn = 'TriggerAnswerId';
    const answerColumn = 'FormAnswer';
    const listEndpoint = this._getListEndpoint(listName);
    const lookupField = await this._getLookupFieldNames(listEndpoint, lookupColumn);
    const filter = `${lookupField.valueName} eq ${triggerAnswerId}`;
    const url = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/${listEndpoint}/items?$select=${answerColumn}&$filter=${encodeURIComponent(filter)}&$top=1`;
    const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
    if (!response.ok) return {};
    const data = await response.json() as { value: Array<Record<string, unknown>> };
    try {
      return this._restoreRepeatEntries(JSON.parse(String(data.value[0]?.[answerColumn] || '{}')) as Record<number, Array<{ id?: string; instanceNumber?: number; answers?: Record<string, string> }>>);
    } catch { return {}; }
  }

  /** Uploads only files selected in repeated blocks, without changing main-form uploads. */
  private async _uploadRepeatFiles(repeatEntries: Record<number, IRepeatSectionEntry[]>, answerItemId: number, stageName: string, authority: string): Promise<void> {
    const repeatFiles: Array<{ triggerNumber: number; instanceNumber: number; questionNumber: number; file: File }> = [];
    Object.keys(repeatEntries).forEach(triggerKey => {
      (repeatEntries[Number(triggerKey)] || []).forEach((entry, entryIndex) => {
        Object.keys(entry.files || {}).forEach(questionKey => {
          (entry.files?.[Number(questionKey)] || []).forEach(file => {
            repeatFiles.push({ triggerNumber: Number(triggerKey), instanceNumber: entry.instanceNumber || entryIndex + 1, questionNumber: Number(questionKey), file });
          });
        });
      });
    });
    if (!repeatFiles.length) return;
    const targetUrl = (this.properties.targetDocumentLibraryUrl || '').trim();
    if (!this.properties.documentLibraryId && !targetUrl) throw new Error('Select a document library for form uploads in the Web Part properties.');
    const libraryRoot = this.properties.documentLibraryId ? await this._getLibraryRootUrl() : '';
    const stageFolderUrl = libraryRoot ? `${libraryRoot}/Form-${this._activeFormId}/${this._folderSegment(stageName || 'General')}` : '';
    const smartFormFieldsPromise = this.properties.documentLibraryId ? this._getSmartFormPdfFields() : undefined;
    if (libraryRoot) {
      await this._ensureFolder(`${libraryRoot}/Form-${this._activeFormId}`);
      await this._ensureFolder(stageFolderUrl);
    }
    const ensureFolderOnce = (folder: string): Promise<void> => this._ensureFolder(folder);
    await Promise.all(repeatFiles.map(async upload => {
      const folder = `${stageFolderUrl}/Repeat-${upload.triggerNumber}/Instance-${upload.instanceNumber}/Question-${upload.questionNumber}`;
      if (stageFolderUrl) {
        await ensureFolderOnce(`${stageFolderUrl}/Repeat-${upload.triggerNumber}`);
        await ensureFolderOnce(`${stageFolderUrl}/Repeat-${upload.triggerNumber}/Instance-${upload.instanceNumber}`);
        await ensureFolderOnce(folder);
      }
      const fileName = this._selectedUploadFileName(upload.file);
      const body = await upload.file.arrayBuffer();
      const uploads: Array<Promise<void>> = [];
      if (folder) uploads.push(this._uploadAttachmentToFormDocumentLibrary(folder, fileName, body, upload.file.type, answerItemId, upload.questionNumber, (upload.file as File & { description?: string }).description, authority, stageName, smartFormFieldsPromise));
      if (targetUrl) uploads.push(this._uploadAttachmentToTargetUrl(targetUrl, fileName, body, upload.file.type, authority, stageName));
      await Promise.all(uploads);
      (upload.file as File & { uploadedUrl?: string }).uploadedUrl = (folder ? `${folder}/${fileName}` : await this._targetAttachmentUrl(targetUrl, fileName)).split('/').map(encodeURIComponent).join('/');
    }));
  }

  /** Resolves the internal SharePoint lookup name and its writable Id property. */
  private _getLookupFieldNames(listEndpoint: string, configuredName: string): Promise<{ filterName: string; valueName: string }> {
    return this._cached(`lookupField:${listEndpoint}:${configuredName}`, () => this._fetchLookupFieldNames(listEndpoint, configuredName));
  }

  private async _fetchLookupFieldNames(listEndpoint: string, configuredName: string): Promise<{ filterName: string; valueName: string }> {
    const url = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/${listEndpoint}/fields?$select=InternalName,Title,TypeAsString&$filter=TypeAsString eq 'Lookup'`;
    const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
    if (response.ok) {
      const data = await response.json() as { value: Array<{ InternalName: string; Title: string }> };
      const field = data.value.find(item => item.InternalName === configuredName || item.Title === configuredName);
      if (field) return { filterName: field.InternalName, valueName: `${field.InternalName}Id` };
    }
    const filterName = configuredName.endsWith('Id') ? configuredName.slice(0, -2) : configuredName;
    return { filterName, valueName: configuredName.endsWith('Id') ? configuredName : `${configuredName}Id` };
  }

  private async _uploadFiles(files: Array<{ questionNumber: number; file: File }>, answerItemId: number, stageName: string, authority: string): Promise<void> {
    const targetUrl = (this.properties.targetDocumentLibraryUrl || '').trim();
    if (!this.properties.documentLibraryId && !targetUrl) throw new Error('Select a document library for form uploads in the Web Part properties.');
    const libraryRoot = this.properties.documentLibraryId ? await this._getLibraryRootUrl() : '';
    const formFolderUrl = libraryRoot ? `${libraryRoot}/Form-${this._activeFormId}` : '';
    const stageFolderUrl = formFolderUrl ? `${formFolderUrl}/${this._folderSegment(stageName || 'General')}` : '';
    const smartFormFieldsPromise = this.properties.documentLibraryId ? this._getSmartFormPdfFields() : undefined;
    if (formFolderUrl) {
      await this._ensureFolder(formFolderUrl);
      await this._ensureFolder(stageFolderUrl);
    }
    // Files are independent of each other, so they upload in parallel.
    await Promise.all(files.map(async upload => {
      const questionFolderUrl = stageFolderUrl ? `${stageFolderUrl}/Question-${upload.questionNumber}` : '';
      if (questionFolderUrl) await this._ensureFolder(questionFolderUrl);
      const storedFileName = this._selectedUploadFileName(upload.file);
      const body = await upload.file.arrayBuffer();
      const uploads: Array<Promise<void>> = [];
      if (questionFolderUrl) uploads.push(this._uploadAttachmentToFormDocumentLibrary(questionFolderUrl, storedFileName, body, upload.file.type, answerItemId, upload.questionNumber, (upload.file as File & { description?: string }).description, authority, stageName, smartFormFieldsPromise));
      if (targetUrl) uploads.push(this._uploadAttachmentToTargetUrl(targetUrl, storedFileName, body, upload.file.type, authority, stageName));
      await Promise.all(uploads);
      (upload.file as File & { uploadedUrl?: string }).uploadedUrl = (questionFolderUrl ? `${questionFolderUrl}/${storedFileName}` : await this._targetAttachmentUrl(targetUrl, storedFileName)).split('/').map(encodeURIComponent).join('/');
    }));
  }

  private _deleteSavedAttachment = async (attachment: ISavedAttachment): Promise<void> => {
    try {
      const webUrl = this.context.pageContext.web.absoluteUrl;
      let serverRelativeUrl = attachment.url;
      if (serverRelativeUrl.indexOf('http') === 0) {
        try {
          serverRelativeUrl = new URL(serverRelativeUrl).pathname;
        } catch {
          // ignore parsing error
        }
      }
      serverRelativeUrl = decodeURIComponent(serverRelativeUrl);
      const recycleUrl = `${webUrl}/_api/web/GetFileByServerRelativeUrl('${this._escapeOData(serverRelativeUrl)}')/recycle`;
      const response = await this.context.spHttpClient.post(recycleUrl, SPHttpClient.configurations.v1, {
        headers: { Accept: 'application/json;odata=nometadata', 'IF-MATCH': '*' }
      });
      if (!response.ok) {
        const deleteUrl = `${webUrl}/_api/web/GetFileByServerRelativeUrl('${this._escapeOData(serverRelativeUrl)}')`;
        await this.context.spHttpClient.post(deleteUrl, SPHttpClient.configurations.v1, {
          headers: { Accept: 'application/json;odata=nometadata', 'IF-MATCH': '*', 'X-HTTP-Method': 'DELETE' }
        });
      }
    } catch {
      // Attachment removal shouldn't crash the form if network fails
    }
  };

  /** Renames an existing attachment in the document library and returns its new link. */
  private _renameSavedAttachment = async (attachment: ISavedAttachment, name: string): Promise<ISavedAttachment> => {
    const trimmedName = name.trim();
    if (!trimmedName || /["*:<>?\\/|]/.test(trimmedName)) throw new Error('שם הקובץ אינו תקין.');
    let oldUrl = attachment.url;
    if (oldUrl.indexOf('http') === 0) oldUrl = new URL(oldUrl).pathname;
    oldUrl = decodeURIComponent(oldUrl);
    const slash = oldUrl.lastIndexOf('/');
    if (slash < 0) throw new Error('לא ניתן לעדכן את שם הקובץ.');
    const originalName = oldUrl.slice(slash + 1);
    const extension = originalName.match(/\.[^.]+$/)?.[0] || '';
    // Rename inputs contain the base name only; preserve the original file
    // extension so SharePoint continues to identify the correct file type.
    const finalName = extension && !trimmedName.toLocaleLowerCase().endsWith(extension.toLocaleLowerCase()) ? `${trimmedName}${extension}` : trimmedName;
    const newUrl = `${oldUrl.slice(0, slash + 1)}${finalName}`;
    if (newUrl === oldUrl) return attachment;
    const webUrl = this.context.pageContext.web.absoluteUrl;
    const endpoint = `${webUrl}/_api/web/GetFileByServerRelativePath(DecodedUrl=@p)/MoveTo(newurl=@n,flags=1)?@p='${encodeURIComponent(this._escapeOData(oldUrl))}'&@n='${encodeURIComponent(this._escapeOData(newUrl))}'`;
    const response = await this.context.spHttpClient.post(endpoint, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata', 'IF-MATCH': '*' } });
    if (!response.ok) throw new Error('לא ניתן לעדכן את שם הקובץ בספריית המסמכים.');
    return { ...attachment, name: finalName, url: newUrl.split('/').map(encodeURIComponent).join('/') };
  };

  /** Saves an attachment in the Smart Form library and applies both its question and PDF-equivalent metadata. */
  private async _uploadAttachmentToFormDocumentLibrary(folderUrl: string, fileName: string, body: ArrayBuffer, contentType: string, answerItemId: number, questionNumber: number, description: string | undefined, authority: string, stageName: string, fieldsPromise?: Promise<Array<{ InternalName: string; Title: string; TypeAsString: string; AllowMultipleValues?: boolean }>>): Promise<void> {
    const response = await this.context.spHttpClient.post(this._fileUploadUrl(folderUrl, fileName), SPHttpClient.configurations.v1, {
      headers: { Accept: 'application/json;odata=nometadata', 'Content-Type': contentType || 'application/octet-stream' }, body
    });
    if (!response.ok) throw new Error(`Unable to upload '${fileName}'.`);
    const fileUrl = `${folderUrl}/${fileName}`;
    await this._updateFileMetadata(fileUrl, answerItemId, questionNumber, description, authority, this._getQuestionChallenge(questionNumber));
    // Keep Stage and Authority handling identical to generated PDFs, while the
    // attachment-specific metadata above remains available to existing flows.
    await this._updateSmartFormPdfMetadata(fileUrl, answerItemId, await (fieldsPromise || this._getSmartFormPdfFields()), stageName, authority);
  }

  /** Returns the absolute server-relative target attachment path. */
  private async _targetAttachmentUrl(targetUrl: string, fileName: string): Promise<string> {
    const { folderUrl } = await this._resolvePdfTarget(targetUrl);
    return `${folderUrl}/${fileName}`;
  }

  /** Saves an attachment directly in the configured target library using the PDF upload and metadata path. */
  private async _uploadAttachmentToTargetUrl(targetUrl: string, fileName: string, body: ArrayBuffer, contentType: string, authorityName: string, stageName: string): Promise<void> {
    const { webUrl, folderUrl } = await this._resolvePdfTarget(targetUrl);
    await this._uploadToTargetDocumentLibrary(webUrl, folderUrl, fileName, body, contentType || 'application/octet-stream', authorityName, stageName, 'attachment');
  }

  /** Stores the readable generated PDF name in every configured document library. */
  private _uploadGeneratedPdf = async (pdfFile: File, stageName?: string, authorityName?: string, submissionDate?: string): Promise<void> => {
    if (!this._activeFormId) throw new Error('The form must be saved before its PDF can be generated.');
    if (!authorityName?.trim() || !stageName?.trim()) throw new Error('Authority and stage must be selected before the submitted PDF can be created.');

    // Always calculate the upload name here as well, so both document-library
    // destinations use the readable name even if the in-memory File name is
    // changed by a browser.
    const fileName = this._readableSubmissionPdfFileName(authorityName, stageName, submissionDate);
    const targetUrl = (this.properties.targetDocumentLibraryUrl || '').trim();
    if (!this.properties.documentLibraryId && !targetUrl) throw new Error('Select a document library for form uploads in the Web Part properties.');
    // Read the file once and upload both copies in parallel.
    const body = await pdfFile.arrayBuffer();
    const uploads: Array<Promise<void>> = [];
    if (targetUrl) uploads.push(this._uploadPdfToTargetUrl(targetUrl, fileName, body, stageName, authorityName));
    if (this.properties.documentLibraryId) uploads.push(this._uploadPdfToFormDocumentLibrary(fileName, body, stageName, authorityName));
    await Promise.all(uploads);
  };

  private async _uploadPdfToFormDocumentLibrary(fileName: string, body: ArrayBuffer, stageName?: string, authorityName?: string): Promise<void> {
    const formId = this._activeFormId as number;
    // Metadata is prepared while the file uploads; only the final update waits for it.
    const metadataPromise = Promise.all([this._getKnownOrSavedAnswerItem(formId, stageName || '').then(item => item?.id), this._getSmartFormPdfFields()]);
    metadataPromise.catch(() => undefined);
    const formFolderUrl = `${await this._getLibraryRootUrl()}/Form-${formId}`;
    await this._ensureFolder(formFolderUrl);
    const response = await this.context.spHttpClient.post(this._fileUploadUrl(formFolderUrl, fileName), SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata', 'Content-Type': 'application/pdf' }, body });
    if (!response.ok) throw new Error('Unable to upload the generated PDF.');
    const [answerItemId, fields] = await metadataPromise;
    if (!answerItemId) throw new Error('PDF uploaded but its FormID metadata could not be determined.');
    await this._updateSmartFormPdfMetadata(`${formFolderUrl}/${fileName}`, answerItemId, fields, stageName, authorityName);
  }

  private _getSmartFormPdfFields(): Promise<Array<{ InternalName: string; Title: string; TypeAsString: string; AllowMultipleValues?: boolean }>> {
    return this._cached(`pdfFields:${this.properties.documentLibraryId}`, async () => {
      const fieldsUrl = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists(guid'${this.properties.documentLibraryId}')/fields?$select=InternalName,Title,TypeAsString,AllowMultipleValues`;
      const fieldsResponse = await this.context.spHttpClient.get(fieldsUrl, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
      if (!fieldsResponse.ok) throw new Error('PDF uploaded but the Smart Form document-library fields could not be accessed.');
      return (await fieldsResponse.json() as { value: Array<{ InternalName: string; Title: string; TypeAsString: string; AllowMultipleValues?: boolean }> }).value;
    });
  }

  private async _updateSmartFormPdfMetadata(fileUrl: string, answerItemId: number, fields: Array<{ InternalName: string; Title: string; TypeAsString: string; AllowMultipleValues?: boolean }>, stageName?: string, authorityName?: string): Promise<void> {
    const field = (...names: string[]): { InternalName: string; TypeAsString: string; AllowMultipleValues?: boolean } | undefined => {
      const normalise = (value: string): string => value.replace(/\s+/g, '').toLowerCase();
      return fields.find(item => names.some(name => normalise(item.InternalName) === normalise(name) || normalise(item.Title) === normalise(name)));
    };
    const formIdField = field('FormID');
    const stageField = field('Stage');
    const municipalityField = field('Municipality');
    if (!formIdField || !stageField || !municipalityField) throw new Error('PDF uploaded but the FormID, Stage, or Municipality metadata column was not found in the Smart Form document library.');
    const formIdIsMulti = !!formIdField.AllowMultipleValues || formIdField.TypeAsString.indexOf('Multi') >= 0;
    const stageIsMulti = !!stageField.AllowMultipleValues || stageField.TypeAsString.indexOf('Multi') >= 0;
    const formIdValue = formIdField.TypeAsString.indexOf('Lookup') >= 0
      ? (formIdIsMulti ? [answerItemId] : answerItemId)
      : answerItemId;
    const stageValue = stageIsMulti
      ? (stageName?.trim() ? [stageName.trim()] : [])
      : (stageName?.trim() || '');
    const body: Record<string, string | number | string[] | number[]> = {
      [formIdField.TypeAsString.indexOf('Lookup') >= 0 ? `${formIdField.InternalName}Id` : formIdField.InternalName]: formIdValue,
      [stageField.InternalName]: stageValue,
      [municipalityField.InternalName]: authorityName?.trim() || ''
    };
    const itemUrl = `${this.context.pageContext.web.absoluteUrl}/_api/web/GetFileByServerRelativePath(DecodedUrl=@p)/ListItemAllFields?@p='${encodeURIComponent(this._escapeOData(fileUrl))}'`;
    const response = await this.context.spHttpClient.post(itemUrl, SPHttpClient.configurations.v1, {
      headers: { Accept: 'application/json;odata=nometadata', 'Content-Type': 'application/json', 'IF-MATCH': '*', 'X-HTTP-Method': 'MERGE' },
      body: JSON.stringify(body)
    });
    if (!response.ok) throw new Error('PDF uploaded but its Smart Form document-library metadata could not be saved.');
  }

  /** Resolves the target library's web URL and server-relative folder once per page load. */
  private _resolvePdfTarget(targetUrl: string): Promise<{ webUrl: string; folderUrl: string }> {
    return this._cached(`pdfTarget:${targetUrl}`, async () => {
      const cleanUrl = targetUrl.replace(/[?#].*$/, '').replace(/\/Forms\/[^/]+$/i, '').replace(/\/+$/, '');
      let targetWebUrl = this.context.pageContext.web.absoluteUrl;
      let serverRelativeLibraryUrl = '';
      if (/^https?:\/\//i.test(cleanUrl)) {
        try {
          // SharePoint expects the page URL as an OData query argument. Sending
          // it in a POST body returns 400 and leaves us on the source web.
          const pageUrl = encodeURIComponent(cleanUrl.replace(/'/g, "''"));
          const res = await this.context.spHttpClient.get(`${this.context.pageContext.web.absoluteUrl}/_api/SP.Web.GetWebUrlFromPageUrl(@v)?@v='${pageUrl}'`, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
          if (res.ok) targetWebUrl = (await res.json() as { value?: string }).value || targetWebUrl;
        } catch {
          // Fall back to the current web.
        }
        const pathIdx = cleanUrl.indexOf('/', cleanUrl.indexOf('://') + 3);
        serverRelativeLibraryUrl = pathIdx >= 0 ? cleanUrl.substring(pathIdx) : '/';
      } else {
        serverRelativeLibraryUrl = cleanUrl.indexOf('/') === 0 ? cleanUrl : `/${cleanUrl}`;
      }
      return { webUrl: targetWebUrl, folderUrl: decodeURIComponent(serverRelativeLibraryUrl).replace(/\/+$/, '') };
    });
  }

  private _uploadPdfToTargetUrl = async (targetUrl: string, fileName: string, body: ArrayBuffer, stageName?: string, authorityName?: string): Promise<void> => {
    const { webUrl, folderUrl } = await this._resolvePdfTarget(targetUrl);
    await this._uploadToTargetDocumentLibrary(webUrl, folderUrl, fileName, body, 'application/pdf', authorityName, stageName, 'PDF');
  };

  /** Shared target-library upload path for generated PDFs and submitted attachments. */
  private async _uploadToTargetDocumentLibrary(webUrl: string, folderUrl: string, fileName: string, body: ArrayBuffer, contentType: string, authorityName?: string, stageName?: string, fileKind: string = 'file'): Promise<void> {
    await this._ensureFolderOnWeb(webUrl, folderUrl);
    // Metadata is prepared while the file uploads; only the final update waits for it.
    const metadataPromise = this._prepareTargetPdfMetadata(webUrl, folderUrl, authorityName, stageName);
    metadataPromise.catch(() => undefined);
    const uploadUrl = `${webUrl}/_api/web/GetFolderByServerRelativePath(DecodedUrl=@f)/Files/AddUsingPath(DecodedUrl=@n,Overwrite=true)?@f='${encodeURIComponent(this._escapeOData(folderUrl))}'&@n='${encodeURIComponent(this._escapeOData(fileName))}'`;
    const response = await this.context.spHttpClient.post(uploadUrl, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata', 'Content-Type': contentType }, body });
    if (!response.ok) throw new Error(`Unable to upload the ${fileKind} to target document library.`);
    const metadata = await metadataPromise;
    if (!Object.keys(metadata).length) return;
    const fileEndpoint = `${webUrl}/_api/web/GetFileByServerRelativePath(DecodedUrl=@p)/ListItemAllFields?@p='${encodeURIComponent(this._escapeOData(`${folderUrl}/${fileName}`))}'`;
    const update = await this.context.spHttpClient.post(fileEndpoint, SPHttpClient.configurations.v1, {
      headers: { Accept: 'application/json;odata=nometadata', 'Content-Type': 'application/json', 'IF-MATCH': '*', 'X-HTTP-Method': 'MERGE' },
      body: JSON.stringify(metadata)
    });
    if (!update.ok) throw new Error(`${fileKind} uploaded but its target document-library metadata could not be saved.`);
  }

  /** Builds the target library's FormID / Authority / Stage values without needing the uploaded file. */
  private async _prepareTargetPdfMetadata(webUrl: string, folderUrl: string, authorityName?: string, stageName?: string): Promise<Record<string, string | number | string[] | number[]>> {
    const fields = await this._cached(`targetPdfFields:${webUrl}:${folderUrl}`, async () => {
      // The library is resolved from its folder URL, so this does not wait for the upload.
      const encodedFolder = encodeURIComponent(this._escapeOData(folderUrl));
      const listResponse = await this.context.spHttpClient.get(`${webUrl}/_api/web/GetList(@l)?@l='${encodedFolder}'&$select=Id`, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
      let listId = listResponse.ok ? (await listResponse.json() as { Id?: string }).Id : undefined;
      if (!listId) {
        // The target URL may be a subfolder; its properties still name the parent library.
        const folderResponse = await this.context.spHttpClient.get(`${webUrl}/_api/web/GetFolderByServerRelativePath(DecodedUrl=@f)/Properties?@f='${encodedFolder}'&$select=vti_x005f_listname`, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
        if (folderResponse.ok) listId = ((await folderResponse.json() as { vti_x005f_listname?: string }).vti_x005f_listname || '').replace(/[{}]/g, '') || undefined;
      }
      if (!listId) throw new Error('PDF uploaded but its document library could not be identified.');
      const fieldsResponse = await this.context.spHttpClient.get(`${webUrl}/_api/web/lists(guid'${listId}')/fields?$select=InternalName,Title,TypeAsString,AllowMultipleValues,LookupList`, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
      if (!fieldsResponse.ok) throw new Error('PDF uploaded but its document-library fields could not be accessed.');
      return (await fieldsResponse.json() as { value: Array<{ InternalName: string; Title: string; TypeAsString: string; AllowMultipleValues?: boolean; LookupList?: string }> }).value;
    });
    const field = (name: string): { InternalName: string; TypeAsString: string; AllowMultipleValues?: boolean; LookupList?: string } | undefined => {
      const normalise = (value: string): string => value.replace(/\s+/g, '').toLowerCase();
      return fields.find(item => normalise(item.InternalName) === normalise(name) || normalise(item.Title) === normalise(name));
    };
    const formIdField = field('FormID');
    const authorityField = field('Authority');
    const stageField = field('Stage');
    if (!formIdField) {
      throw new Error('File uploaded but the FormID metadata column was not found in the target document library.');
    }
    if ((authorityName?.trim() && !authorityField) || (stageName?.trim() && !stageField)) {
      throw new Error('File uploaded but the Authority or Stage metadata column was not found in the target document library.');
    }
    const body: Record<string, string | number | string[] | number[]> = {};
    // Target libraries store the dashboard form ID as the plain-text FormID
    // column value; unlike the Smart Form library, this is not an answer-item
    // lookup.
    body[formIdField.InternalName] = String(this._activeFormId);
    if (authorityField && authorityName?.trim()) {
      if (authorityField.TypeAsString.indexOf('Lookup') >= 0) {
        const lookupListId = authorityField.LookupList?.replace(/[{}]/g, '');
        const title = authorityName.trim();
        const authorityId = await this._cached(`targetLookup:${webUrl}:${lookupListId}:${title.toLocaleLowerCase()}`, () => lookupListId
          ? this._getTargetLookupId(webUrl, lookupListId, title)
          : this._getAuthorityId(title));
        body[`${authorityField.InternalName}Id`] = authorityField.AllowMultipleValues || authorityField.TypeAsString.indexOf('Multi') >= 0 ? [authorityId] : authorityId;
      } else {
        body[authorityField.InternalName] = authorityName.trim();
      }
    }
    if (stageField && stageName?.trim()) {
      body[stageField.InternalName] = stageField.AllowMultipleValues || stageField.TypeAsString.indexOf('Multi') >= 0 ? [stageName.trim()] : stageName.trim();
    }
    return body;
  }

  private async _getTargetLookupId(webUrl: string, listId: string, title: string): Promise<number> {
    const escapedTitle = title.replace(/'/g, "''");
    const url = `${webUrl}/_api/web/lists(guid'${listId}')/items?$select=Id&$filter=Title eq '${escapedTitle}'&$top=1`;
    const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
    if (!response.ok) throw new Error('The target Authority lookup list could not be accessed.');
    const items = (await response.json() as { value: Array<{ Id: number }> }).value;
    if (!items.length) throw new Error(`Authority '${title}' was not found in the target Authority lookup list.`);
    return items[0].Id;
  }

  private _ensureFolderOnWeb = async (webUrl: string, folderServerRelativeUrl: string): Promise<void> => {
    const checkUrl = `${webUrl}/_api/web/GetFolderByServerRelativeUrl('${this._escapeOData(folderServerRelativeUrl)}')`;
    const existing = await this.context.spHttpClient.get(checkUrl, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
    if (existing.ok) return;

    const targetWebPath = new URL(webUrl).pathname.replace(/\/+$/, '') || '/';
    const normalizedFolderPath = folderServerRelativeUrl.replace(/\/+$/, '');
    const pathInsideTargetWeb = targetWebPath === '/'
      ? normalizedFolderPath
      : normalizedFolderPath.toLocaleLowerCase().indexOf(`${targetWebPath.toLocaleLowerCase()}/`) === 0
        ? normalizedFolderPath.slice(targetWebPath.length)
        : undefined;
    if (pathInsideTargetWeb === undefined) throw new Error('The target document-library URL is outside the resolved SharePoint web.');

    // Only create folders below the target web. Trying to create /sites or
    // /sites/<target-site> from a subsite causes the server-relative URL error.
    let currentPath = targetWebPath === '/' ? '' : targetWebPath;
    for (const segment of pathInsideTargetWeb.split('/').filter(Boolean)) {
      currentPath += `/${segment}`;
      const parentCheck = `${webUrl}/_api/web/GetFolderByServerRelativeUrl('${this._escapeOData(currentPath)}')`;
      const folderResponse = await this.context.spHttpClient.get(parentCheck, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
      if (!folderResponse.ok) {
        const createUrl = `${webUrl}/_api/web/folders/add('${this._escapeOData(currentPath)}')`;
        const created = await this.context.spHttpClient.post(createUrl, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
        if (!created.ok) throw new Error(`Unable to create the target PDF folder (HTTP ${created.status}).`);
      }
    }
  }
  /** Ensures a folder once per session. Folders.Add returns the existing folder, so no existence check is needed first. */
  private _ensureFolder(folderUrl: string): Promise<void> {
    const key = folderUrl.toLocaleLowerCase();
    const existing = this._ensuredFolders.get(key);
    if (existing) return existing;
    const created = (async () => {
      const createUrl = `${this.context.pageContext.web.absoluteUrl}/_api/web/folders/add('${this._escapeOData(folderUrl)}')`;
      const response = await this.context.spHttpClient.post(createUrl, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
      if (response.ok) return;
      const checkUrl = `${this.context.pageContext.web.absoluteUrl}/_api/web/GetFolderByServerRelativeUrl('${this._escapeOData(folderUrl)}')`;
      const check = await this.context.spHttpClient.get(checkUrl, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
      if (!check.ok) throw new Error('Unable to create the form document folder.');
    })();
    this._ensuredFolders.set(key, created);
    created.catch(() => { if (this._ensuredFolders.get(key) === created) this._ensuredFolders.delete(key); });
    return created;
  }

  /** Produces a readable SharePoint folder name while removing unsupported characters. */
  private _folderSegment(value: string): string {
    const safeValue = value.trim().replace(/[~"#%&*:<>?\\/\\{|}]/g, '-').replace(/\s+/g, ' ').replace(/[. ]+$/g, '');
    return safeValue || 'General';
  }

  private _readableSubmissionPdfFileName(authorityName: string, stageName: string, submissionDate?: string): string {
    const safePart = (value: string): string => value.trim().replace(/[~"#%&*:<>?\/\\{|}]/g, '-').replace(/\s+/g, ' ').replace(/[. ]+$/g, '');
    const dateValue = submissionDate ? new Date(submissionDate) : new Date();
    const date = [`0${dateValue.getDate()}`.slice(-2), `0${dateValue.getMonth() + 1}`.slice(-2), String(dateValue.getFullYear())].join('-');
    return `${[safePart(authorityName), safePart(stageName), date].filter(Boolean).join(' ')}.pdf`;
  }

  /**
   * Builds a path-based upload URL. Unlike Files/add(url='...'), AddUsingPath
   * supports file names containing characters SharePoint allows but that
   * break a URL, such as # % & and '.
   */
  private _fileUploadUrl(folderUrl: string, fileName: string): string {
    const folder = encodeURIComponent(this._escapeOData(folderUrl));
    const name = encodeURIComponent(this._escapeOData(fileName));
    return `${this.context.pageContext.web.absoluteUrl}/_api/web/GetFolderByServerRelativePath(DecodedUrl=@f)/Files/AddUsingPath(DecodedUrl=@n,Overwrite=true)?@f='${folder}'&@n='${name}'`;
  }

  /** Returns the user-entered FileLeafRef for a newly selected attachment. */
  private _selectedUploadFileName(file: File): string {
    const effectiveName = (file as File & { effectiveName?: string }).effectiveName;
    if (effectiveName === undefined) return file.name;
    const baseName = effectiveName.trim();
    if (!baseName) throw new Error('יש להזין שם קובץ לפני השמירה.');
    const extensionMatch = file.name.match(/\.[^.]+$/);
    const extension = extensionMatch ? extensionMatch[0] : '';
    // The form edits only the filename stem, retaining the selected file's
    // extension so its SharePoint type and download behavior stay correct.
    return extension && !baseName.toLocaleLowerCase().endsWith(extension.toLocaleLowerCase()) ? `${baseName}${extension}` : baseName;
  }

  private _getQuestionChallenge(questionNumber: number): string {
    return this._questions.filter(question => question.QuestionNumber === questionNumber)[0]?.Challenge?.trim() || '';
  }

  private async _updateFileMetadata(fileUrl: string, answerItemId: number, questionNumber: number, description?: string, authority?: string, challenge?: string): Promise<void> {
    const itemUrl = `${this.context.pageContext.web.absoluteUrl}/_api/web/GetFileByServerRelativePath(DecodedUrl=@p)/ListItemAllFields?@p='${encodeURIComponent(this._escapeOData(fileUrl))}'`;
    const fields = await this._cached(`fileMetadataFields:${this.properties.documentLibraryId}`, async () => {
      const fieldsUrl = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists(guid'${this.properties.documentLibraryId}')/fields?$select=InternalName,Title,TypeAsString&$filter=InternalName eq 'FormID' or InternalName eq 'QuestionFormID' or Title eq 'Municipality' or Title eq 'Muncipalty' or Title eq 'Challenge' or Title eq 'Challange'`;
      const fieldsResponse = await this.context.spHttpClient.get(fieldsUrl, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
      if (!fieldsResponse.ok) throw new Error('Unable to read the document library fields.');
      return (await fieldsResponse.json() as { value: Array<{ InternalName: string; Title?: string; TypeAsString: string }> }).value;
    }).catch(() => [] as Array<{ InternalName: string; Title?: string; TypeAsString: string }>);
    const body: { [key: string]: string | number } = { Title: description?.trim() || `Form ${this._activeFormId} - Question ${questionNumber}` };
    const setValue = (internalName: string, value: number): void => {
      const field = fields.filter(item => item.InternalName === internalName)[0];
      if (!field) return;
      body[field.TypeAsString.indexOf('Lookup') >= 0 ? `${internalName}Id` : internalName] = value;
    };
    // The document library FormID lookup targets the configured answers list, so it must
    // reference the answer item for this specific stage.
    setValue('FormID', answerItemId);
    setValue('QuestionFormID', answerItemId);
    const municipalityField = fields.filter(item => (item.Title === 'Municipality' || item.Title === 'Muncipalty') && item.TypeAsString === 'Text')[0];
    if (municipalityField && authority?.trim()) body[municipalityField.InternalName] = authority.trim();
    const challengeField = fields.filter(item => (item.Title === 'Challenge' || item.Title === 'Challange') && item.TypeAsString === 'Text')[0];
    if (challengeField && challenge?.trim()) body[challengeField.InternalName] = challenge.trim();
    const response = await this.context.spHttpClient.post(itemUrl, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata', 'Content-Type': 'application/json', 'IF-MATCH': '*', 'X-HTTP-Method': 'MERGE' }, body: JSON.stringify(body) });
    if (!response.ok) throw new Error('File uploaded but its FormID and QuestionFormID metadata could not be saved.');
  }

  private _escapeOData(value: string): string { return value.replace(/'/g, "''"); }

  /** Returns a cached promise for `key`; failed lookups are evicted so they can be retried. */
  private _cached<T>(key: string, factory: () => Promise<T>): Promise<T> {
    const existing = this._memo.get(key) as Promise<T> | undefined;
    if (existing) return existing;
    const created = factory();
    this._memo.set(key, created);
    created.catch(() => { if (this._memo.get(key) === created) this._memo.delete(key); });
    return created;
  }

  private _getLibraryRootUrl(): Promise<string> {
    const libraryId = this.properties.documentLibraryId;
    return this._cached(`libraryRoot:${libraryId}`, async () => {
      const libraryUrl = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists(guid'${libraryId}')?$select=RootFolder/ServerRelativeUrl&$expand=RootFolder`;
      const libraryResponse = await this.context.spHttpClient.get(libraryUrl, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
      if (!libraryResponse.ok) throw new Error('Unable to access the selected document library.');
      return (await libraryResponse.json() as { RootFolder: { ServerRelativeUrl: string } }).RootFolder.ServerRelativeUrl;
    });
  }

  private _getListEndpoint(listReference: string): string {
    const value = listReference.trim();
    const guid = value.replace(/[{}]/g, '');
    return /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(guid) ? `getById(guid'${guid}')` : `getByTitle('${value.replace(/'/g, "''")}')`;
  }

  private async _createItem(listTitle: string, body: object): Promise<number> {
    const response = await this.context.spHttpClient.post(`${this.context.pageContext.web.absoluteUrl}/_api/web/lists/${this._getListEndpoint(listTitle)}/items`, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata', 'Content-Type': 'application/json' }, body: JSON.stringify(body) });
    if (!response.ok) throw new Error(`Unable to create item in ${listTitle}: ${response.statusText}`);
    return (await response.json() as { Id: number }).Id;
  }

  private async _updateItem(listTitle: string, itemId: number, body: object): Promise<void> {
    const response = await this.context.spHttpClient.post(`${this.context.pageContext.web.absoluteUrl}/_api/web/lists/${this._getListEndpoint(listTitle)}/items(${itemId})`, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata', 'Content-Type': 'application/json', 'IF-MATCH': '*', 'X-HTTP-Method': 'MERGE' }, body: JSON.stringify(body) });
    if (!response.ok) throw new Error(`Unable to update item in ${listTitle}: ${response.statusText}`);
  }


  private _getEnvironmentMessage(): Promise<string> {
    if (!!this.context.sdks.microsoftTeams) {
      return this.context.sdks.microsoftTeams.teamsJs.app.getContext()
        .then(context => {
          let environmentMessage: string = '';
          switch (context.app.host.name) {
            case 'Office':
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentOffice : strings.AppOfficeEnvironment;
              break;
            case 'Outlook':
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentOutlook : strings.AppOutlookEnvironment;
              break;
            case 'Teams':
            case 'TeamsModern':
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentTeams : strings.AppTeamsTabEnvironment;
              break;
            default:
              environmentMessage = strings.UnknownEnvironment;
          }
          return environmentMessage;
        });
    }

    return Promise.resolve(this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentSharePoint : strings.AppSharePointEnvironment);
  }

  protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
    if (!currentTheme) {
      return;
    }

    this._isDarkTheme = !!currentTheme.isInverted;
    const { semanticColors } = currentTheme;

    if (semanticColors) {
      this.domElement.style.setProperty('--bodyText', semanticColors.bodyText || null);
      this.domElement.style.setProperty('--link', semanticColors.link || null);
      this.domElement.style.setProperty('--linkHovered', semanticColors.linkHovered || null);
    }
  }

  protected onDispose(): void {
    document.removeEventListener('keydown', this._onKeyDown);
    document.removeEventListener('keyup', this._onKeyUp);
    this._removePageChromeHidingStyles();
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected onPropertyPaneFieldChanged(propertyPath: string, oldValue: unknown, newValue: unknown): void {
    super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);
    if (propertyPath === 'authorityListUrl' && oldValue !== newValue) {
      this.properties.authorityListUrl = String(newValue || '');
      void this._loadMunicipalities();
    }
    if (propertyPath === 'questionnaireListId' && oldValue !== newValue) {
      this.properties.questionnaireListId = String(newValue || '');
      void this._loadQuestions().then(() => this.render());
    }
    if (propertyPath === 'dashboardListTitle' && oldValue !== newValue) {
      this.properties.dashboardListTitle = String(newValue || '');
      void this._loadTeamStages().then(() => this.render());
    }
  }

  /** Ctrl+Shift toggles SharePoint chrome so the page Edit command is available. */
  private _onKeyDown = (event: KeyboardEvent): void => {
    if (!event.ctrlKey || !event.shiftKey || event.altKey || event.metaKey || this._isModifierShortcutActive) {
      return;
    }
    this._isModifierShortcutActive = true;
    if (this._isPageChromeHidden) {
      this._removePageChromeHidingStyles();
    } else {
      this._applyPageChromeHidingStyles();
    }
  };

  private _onKeyUp = (event: KeyboardEvent): void => {
    if (!event.ctrlKey || !event.shiftKey) {
      this._isModifierShortcutActive = false;
    }
  };

  private _applyPageChromeHidingStyles(): void {
    let style = document.getElementById(PAGE_CHROME_STYLE_ID) as HTMLStyleElement | null;
    if (!style) {
      style = document.createElement('style');
      style.id = PAGE_CHROME_STYLE_ID;
      document.head.appendChild(style);
    }
    style.textContent = PAGE_CHROME_HIDING_STYLES;
    this._isPageChromeHidden = true;
  }

  private _removePageChromeHidingStyles(): void {
    document.getElementById(PAGE_CHROME_STYLE_ID)?.remove();
    this._isPageChromeHidden = false;
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          groups: [
            {
              groupName: '',
              groupFields: [
                PropertyPaneTextField('authorityListUrl', {
                  label: 'Authority List URL',
                  description: 'URL of the Authority list, including a list view URL from another SharePoint site.'
                }),
                PropertyPaneDropdown('questionnaireListId', {
                  label: 'Questionnaire configuration list', options: this._municipalityListOptions,
                  selectedKey: this.properties.questionnaireListId
                }),
                PropertyPaneDropdown('documentLibraryId', {
                  label: 'Document Library to Store Files', options: this._documentLibraryOptions,
                  selectedKey: this.properties.documentLibraryId
                }),
                PropertyPaneTextField('targetDocumentLibraryUrl', {
                  label: 'Target document library URL',
                }),
                PropertyPaneTextField('knowledgeBaseHomeUrl', {
                  label: 'Knowledge base home URL',
                  description: 'Opened in a new tab when users select the Civix logo.'
                }),
                PropertyPaneTextField('questionnaireDashboardUrl', {
                  label: 'Questionnaire dashboard page URL',
                  description: 'Opened in a new tab from the “חזרה לשאלונים שלי” button.'
                }),
                PropertyPaneDropdown('dashboardListTitle', {
                  label: 'Forms / Dashboard list',
                  options: this._municipalityListOptions,
                  selectedKey: this.properties.dashboardListTitle
                }),
                PropertyPaneDropdown('answersListTitle', {
                  label: 'Form Answers list',
                  options: this._municipalityListOptions,
                  selectedKey: this.properties.answersListTitle
                }),
                PropertyPaneDropdown('subFormAnswersListName', {
                  label: 'SubForm Answers list',
                  options: this._municipalityListOptions,
                  selectedKey: this.properties.subFormAnswersListName
                }),
                PropertyPaneTextField('firstPageHeading', {
                  label: 'First page heading',
                  description: 'Displayed above the general details form. Leave empty to use the default heading.'
                }),
                PropertyPaneTextField('firstPageIntroduction', {
                  label: 'First page introduction',
                  description: 'Displayed below the first page heading. Leave empty to use the default introduction.',
                  multiline: true,
                  resizable: true
                }),
                PropertyPaneTextField('adminGroupId', { label: 'Admin / System administrator SharePoint group ID' }),
                PropertyPaneTextField('programManagerGroupId', { label: 'Program manager SharePoint group ID' }),
                PropertyPaneTextField('innovationLeaderGroupId', { label: 'Innovation leader SharePoint group ID' }),
                PropertyPaneTextField('dataPersonGroupId', { label: 'Data person SharePoint group ID' })
              ]
            }
          ]
        }
      ]
    };
  }
}
