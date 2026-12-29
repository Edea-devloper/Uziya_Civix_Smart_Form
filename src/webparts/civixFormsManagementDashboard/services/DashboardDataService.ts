import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { ICivixFormRecord } from '../components/CivixFormsManagementDashboard';
import { DashboardCacheService } from './DashboardCacheService';
import * as XLSX from 'xlsx';

export interface IUserRoleContext {
  isAdmin: boolean;
  isProgramManager: boolean;
  isInnovationLead: boolean;
  isDataPerson: boolean;
  userEmail: string;
  userDisplayName: string;
  userId: number;
}

export interface IRoleGroupIds {
  adminGroupId?: string;
  programManagerGroupId?: string;
  innovationLeaderGroupId?: string;
  dataPersonGroupId?: string;
}

export interface IFormAnswerDetail {
  id: number;
  questionId: number;
  questionLabel?: string;
  stage?: unknown;
  isQuantitative?: boolean;
  answerValue: string;
  answerType: string;
}

export interface IFormCommentDetail {
  id: number;
  questionId: number;
  commentText: string;
  commentBy: string;
  commentDate: string;
}

export interface IFullFormDetail {
  formRecord: ICivixFormRecord;
  answers: IFormAnswerDetail[];
  comments: IFormCommentDetail[];
  pdfUrl?: string;
}

export class DashboardDataService {

  /**
   * Converts values returned by SharePoint into values that can safely be put
   * in an Excel cell.  In particular, rich-text and multi-value fields are
   * never passed to SheetJS as objects or as XML-invalid strings.
   */
  private static sanitizeCellValue(value: unknown): string | number | boolean {
    if (value === null || value === undefined) return '';
    if (typeof value === 'boolean') return value;
    if (typeof value === 'number') return Number.isFinite(value) ? value : String(value);
    if (value instanceof Date) return Number.isNaN(value.getTime()) ? '' : value.toISOString();

    let text: string;
    if (Array.isArray(value)) {
      text = value.map(item => DashboardDataService.sanitizeCellValue(item)).join('; ');
    } else if (typeof value === 'object') {
      const fieldValue = value as { Title?: unknown; Label?: unknown; Value?: unknown; LookupValue?: unknown };
      const displayValue = fieldValue.Title ?? fieldValue.Label ?? fieldValue.Value ?? fieldValue.LookupValue;
      if (displayValue !== undefined && displayValue !== null && displayValue !== value) {
        return DashboardDataService.sanitizeCellValue(displayValue);
      }
      try {
        text = JSON.stringify(value);
      } catch (error) {
        console.warn('Unable to stringify a value for the Excel export:', error);
        text = String(value);
      }
    } else {
      text = String(value);
    }

    // Rich-text SharePoint fields may contain HTML as well as characters that
    // are forbidden in the XML parts of an .xlsx package.
    text = text
      .replace(/<br\s*\/?\s*>/gi, '\n')
      .replace(/<\/(p|div|li|h[1-6])>/gi, '\n')
      .replace(/<[^>]+>/g, '')
      .replace(/&nbsp;/gi, ' ')
      .replace(/&amp;/gi, '&')
      .replace(/&lt;/gi, '<')
      .replace(/&gt;/gi, '>')
      .replace(/&quot;/gi, '"');

    // The code-point filter removes all illegal XML characters, including the
    // C0 control characters, without a control-character regular expression.
    return Array.from(text).filter(character => {
      const codePoint = character.codePointAt(0) as number;
      return codePoint === 0x09 || codePoint === 0x0A || codePoint === 0x0D ||
        (codePoint >= 0x20 && codePoint <= 0xD7FF) ||
        (codePoint >= 0xE000 && codePoint <= 0xFFFD) ||
        (codePoint >= 0x10000 && codePoint <= 0x10FFFF);
    }).join('').slice(0, 32000);
  }

  /** Produces an Excel-valid worksheet name and keeps it unique in a workbook. */
  private static getSafeSheetName(name: string, usedNames: Set<string>): string {
    const baseName = (name || 'Sheet').replace(/[\\\/?*\[\]:]/g, ' ').trim().slice(0, 31) || 'Sheet';
    let candidate = baseName;
    let suffix = 2;
    while (usedNames.has(candidate.toLocaleLowerCase())) {
      const label = ` (${suffix++})`;
      candidate = `${baseName.slice(0, 31 - label.length)}${label}`;
    }
    usedNames.add(candidate.toLocaleLowerCase());
    return candidate;
  }

  /** Only configured Civix role-group members may use Smart Form data. */
  public static hasFormAccess(role: Pick<IUserRoleContext, 'isAdmin' | 'isProgramManager' | 'isInnovationLead' | 'isDataPerson'>): boolean {
    return role.isAdmin || role.isProgramManager || role.isInnovationLead || role.isDataPerson;
  }

  public static isDraftStatus(status: string | undefined | null): boolean {
    if (!status) return true;
    const s = status.toLowerCase().trim();
    return s === 'draft' || s === 'טיוטה' || s.indexOf('draft') !== -1 || s.indexOf('טיוט') !== -1;
  }

  /**
   * Detects whether a configured SharePoint group contains the tenant-wide
   * "Everyone except external users" principal. Its membership is indirect,
   * so it is not returned as a direct membership in currentuser/Groups.
   */
  private static async isOpenToInternalUsers(context: WebPartContext, groupId: string | undefined): Promise<boolean> {
    const normalizedGroupId = groupId?.trim();
    if (!normalizedGroupId || !/^\d+$/.test(normalizedGroupId)) return false;

    try {
      const endpoint = `${context.pageContext.web.absoluteUrl}/_api/web/sitegroups/getbyid(${normalizedGroupId})/users?$select=Title,LoginName`;
      const response = await context.spHttpClient.get(endpoint, SPHttpClient.configurations.v1, {
        headers: { Accept: 'application/json;odata=nometadata', 'Cache-Control': 'no-cache' }
      });
      if (!response.ok) return false;

      const data = await response.json();
      const members: Array<{ Title?: string; LoginName?: string }> = data.value || data.results || [];
      return members.some(member => {
        const title = (member.Title || '').trim().toLocaleLowerCase();
        const loginName = (member.LoginName || '').toLocaleLowerCase();
        return title === 'everyone except external users' || loginName.indexOf('spo-grid-all-users') !== -1;
      });
    } catch (error) {
      console.warn(`Unable to inspect SharePoint group ${normalizedGroupId} for internal-user access:`, error);
      return false;
    }
  }

  /**
   * Fetches current user's SharePoint Groups & Role. Callers that need an
   * immediate permission re-check (such as dashboard initialisation) pass
   * forceRefresh to bypass the session cache.
   */
  public static async getUserRoleContext(context: WebPartContext, roleGroupIds: IRoleGroupIds = {}, forceRefresh: boolean = false): Promise<IUserRoleContext> {
    const cacheKey = `${DashboardCacheService.USER_ROLE_KEY}-${JSON.stringify(roleGroupIds)}`;
    const cached = forceRefresh ? undefined : DashboardCacheService.get<IUserRoleContext>(cacheKey);
    if (cached) return cached;

    const userEmail = context.pageContext.user.email.toLowerCase();
    const userDisplayName = context.pageContext.user.displayName;
    let userId = 0;

    let isAdmin = false;
    let isProgramManager = false;
    let isInnovationLead = false;
    let isDataPerson = false;

    try {
      const endpoint = `${context.pageContext.web.absoluteUrl}/_api/web/currentuser/?$expand=Groups`;
      const response: SPHttpClientResponse = await context.spHttpClient.get(endpoint, SPHttpClient.configurations.v1, {
        headers: { Accept: 'application/json;odata=nometadata', 'Cache-Control': 'no-cache' }
      });

      if (response.ok) {
        const data = await response.json();
        userId = data.Id || 0;
        // Do not grant a role via "Everyone except external users" to a guest.
        // The REST flags vary by tenant, so also recognise B2B #EXT# logins.
        const isExternalUser = data.IsShareByEmailGuestUser === true || data.IsEmailAuthenticationGuestUser === true || /#ext#/i.test(data.LoginName || '');
        const groups: { Id: number }[] = data.Groups?.results || data.Groups || [];
        const groupIds = groups.map(g => String(g.Id));
        const adminGroupId = roleGroupIds.adminGroupId?.trim();
        const pmGroupId = roleGroupIds.programManagerGroupId?.trim();
        const innovationLeaderGroupId = roleGroupIds.innovationLeaderGroupId?.trim();
        const dataPersonGroupId = roleGroupIds.dataPersonGroupId?.trim();
        const [adminOpenToInternalUsers, pmOpenToInternalUsers, innovationLeadOpenToInternalUsers, dataPersonOpenToInternalUsers] = await Promise.all([
          isExternalUser ? Promise.resolve(false) : DashboardDataService.isOpenToInternalUsers(context, adminGroupId),
          isExternalUser ? Promise.resolve(false) : DashboardDataService.isOpenToInternalUsers(context, pmGroupId),
          isExternalUser ? Promise.resolve(false) : DashboardDataService.isOpenToInternalUsers(context, innovationLeaderGroupId),
          isExternalUser ? Promise.resolve(false) : DashboardDataService.isOpenToInternalUsers(context, dataPersonGroupId)
        ]);
        const isInAdminGroup = !!(adminGroupId && (groupIds.indexOf(adminGroupId) !== -1 || adminOpenToInternalUsers));
        const isInProgramManagerGroup = !!(pmGroupId && (groupIds.indexOf(pmGroupId) !== -1 || pmOpenToInternalUsers));
        isAdmin = adminGroupId ? isInAdminGroup : (isInProgramManagerGroup ? false : context.pageContext.legacyPageContext?.isSiteAdmin === true);
        isProgramManager = isInProgramManagerGroup;
        isInnovationLead = !!(innovationLeaderGroupId && (groupIds.indexOf(innovationLeaderGroupId) !== -1 || innovationLeadOpenToInternalUsers));
        isDataPerson = !!(dataPersonGroupId && (groupIds.indexOf(dataPersonGroupId) !== -1 || dataPersonOpenToInternalUsers));
      }
    } catch (e) {
      console.warn('Error fetching user groups:', e);
      console.warn('Unable to resolve SharePoint group membership; access is denied until it can be resolved.', e);
    }

    const roleContext: IUserRoleContext = {
      isAdmin,
      isProgramManager,
      isInnovationLead,
      isDataPerson,
      userEmail,
      userDisplayName,
      userId
    };

    DashboardCacheService.set(cacheKey, roleContext);
    return roleContext;
  }

  /**
   * Fail-safe REST fetch overcoming list view threshold and 400 Bad Request schema mismatches
   */
  public static async getDashboardForms(context: WebPartContext, forceRefresh: boolean = false, roleGroupIds: IRoleGroupIds = {}, formListId?: string, municipalitiesListTitle?: string): Promise<ICivixFormRecord[]> {
    const roleContext = await DashboardDataService.getUserRoleContext(context, roleGroupIds, forceRefresh);
    const webUrl = context.pageContext.web.absoluteUrl;
    if (!formListId) return [];

    // Build initial query URL with select, expand, and top=2000
    const formsListEndpoint = DashboardDataService.getListEndpoint(formListId);
    const listTitle = formListId;
    // An authenticated employee is not required to be in a role group.  Query
    // only their records at the source, rather than downloading every form and
    // hiding other employees' records in the browser.
    const isPrivileged = roleContext.isAdmin || roleContext.isProgramManager;
    const escapedEmail = roleContext.userEmail.replace(/'/g, "''");
    const ownFormsFilter = !isPrivileged ? `&$filter=(SubmitterEmail eq '${escapedEmail}' or NameOfLanders/EMail eq '${escapedEmail}')` : '';
    const primaryUrl = `${webUrl}/_api/web/lists/${formsListEndpoint}/items?$select=Id,Title,Status,TeamStage,Modified,SubmitterName/Title,SubmitterName/EMail,SubmitterEmail,Authority,CompletionDate,NameOfLanders/Title,NameOfLanders/EMail&$expand=SubmitterName,NameOfLanders${ownFormsFilter}&$top=2000`;
    const fallbackUrl = `${webUrl}/_api/web/lists/${formsListEndpoint}/items?$select=Id,Title,Status,TeamStage,Modified,SubmitterEmail,Authority,CompletionDate${ownFormsFilter}&$top=2000`;

    const allItems: any[] = [];
    let useFallback = false;

    try {
      let url = primaryUrl;
      let hasNext = true;

      while (hasNext) {
        const res: SPHttpClientResponse = await context.spHttpClient.get(url, SPHttpClient.configurations.v1);

        if (!res.ok) {
          console.warn(`Expanded OData query returned HTTP ${res.status}. Falling back to simple items fetch for '${listTitle}'...`);
          useFallback = true;
          break;
        }

        const json = await res.json();
        const results = json.value || json.d?.results || [];
        allItems.push(...results);

        const nextLink = json['@odata.nextLink'] || json.d?.__next;
        if (nextLink) {
          url = nextLink;
        } else {
          hasNext = false;
        }
      }
    } catch (err) {
      console.warn(`Primary fetch error for list '${listTitle}':`, err);
      useFallback = true;
    }

    // Execute fallback query if primary query failed with 400 Bad Request
    if (useFallback) {
      allItems.length = 0; // reset
      let url = fallbackUrl;
      let hasNext = true;

      while (hasNext) {
        try {
          const res: SPHttpClientResponse = await context.spHttpClient.get(url, SPHttpClient.configurations.v1);
          if (!res.ok) {
            console.error(`Fallback fetch for list '${listTitle}' failed with status HTTP ${res.status}`);
            break;
          }
          const json = await res.json();
          const results = json.value || json.d?.results || [];
          allItems.push(...results);

          const nextLink = json['@odata.nextLink'] || json.d?.__next;
          if (nextLink) {
            url = nextLink;
          } else {
            hasNext = false;
          }
        } catch (fallbackErr) {
          console.error(`Error during fallback fetch for list '${listTitle}':`, fallbackErr);
          hasNext = false;
        }
      }
    }

    console.log(`[DashboardDataService] Successfully fetched ${allItems.length} raw items from list '${listTitle}'`);

    let mappedRecords: ICivixFormRecord[] = allItems.map((item: any) => {
      const parsedId = Number(item.Id);
      const fullName = item.SubmitterName?.Title || 'Unknown User';
      const email = item.SubmitterEmail || item.SubmitterName?.EMail || '';
      const authority = typeof item.Authority === 'string' && item.Authority.trim() ? item.Authority.trim() : '-';
      const stageValues = Array.isArray(item.TeamStage)
        ? item.TeamStage.filter((value: unknown): value is string => typeof value === 'string' && Boolean(value.trim()))
        : [String(item.TeamStage || 'General Details')];
      const stage = stageValues.join(', ');
      const status = item.Status || 'Draft';
      const companions = Array.isArray(item.NameOfLanders) ? item.NameOfLanders : item.NameOfLanders ? [item.NameOfLanders] : [];
      const updatedAt = item.CompletionDate || item.Modified || new Date().toISOString();

      return {
        id: parsedId,
        fullName: String(fullName),
        email: String(email),
        authority: String(authority),
        stage: String(stage),
        stageValues,
        status: String(status),
        updatedAt: typeof updatedAt === 'string' ? updatedAt.slice(0, 10) : new Date(updatedAt).toISOString().slice(0, 10),
        submissionDate: typeof item.CompletionDate === 'string' ? item.CompletionDate : undefined,
        companionEmails: companions.map((person: { EMail?: string }) => (person.EMail || '').toLocaleLowerCase()).filter(Boolean)
      };
    });

    if (roleContext.isProgramManager && !roleContext.isAdmin) {
      // A Program Manager can view every submitted form, but only drafts they
      // own. Admins are the sole role with visibility of every user's drafts.
      const currentUserEmail = roleContext.userEmail.trim().toLocaleLowerCase();
      return mappedRecords.filter(record =>
        !DashboardDataService.isDraftStatus(record.status) ||
        record.email.trim().toLocaleLowerCase() === currentUserEmail || (record.companionEmails || []).indexOf(currentUserEmail) >= 0
      );
    }
    return mappedRecords;
  }

  /** Resolves every municipality where the current user is the Reminder Recipient. */
  private static async getUserMunicipalities(context: WebPartContext, userEmail: string, userDisplayName?: string, municipalitiesListTitle?: string): Promise<Set<string>> {
    if (!municipalitiesListTitle) return new Set<string>();
    const listId = municipalitiesListTitle;
    const webUrl = context.pageContext.web.absoluteUrl;
    try {
      const listEndpoint = DashboardDataService.getListEndpoint(listId);
      const fieldsUrl = `${webUrl}/_api/web/lists/${listEndpoint}/fields?$select=Title,InternalName`;
      const fieldsResponse = await context.spHttpClient.get(fieldsUrl, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
      if (!fieldsResponse.ok) return new Set<string>();
      const fields = (await fieldsResponse.json() as { value: Array<{ Title?: string; InternalName?: string }> }).value;
      const reminderRecipientField = DashboardDataService.findReminderRecipientField(fields);
      if (!reminderRecipientField) return new Set<string>();

      const itemsUrl = `${webUrl}/_api/web/lists/${listEndpoint}/items?$select=Title,${reminderRecipientField}/EMail&$expand=${reminderRecipientField}&$top=5000`;
      const itemsResponse = await context.spHttpClient.get(itemsUrl, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
      if (!itemsResponse.ok) return new Set<string>();
      const items = (await itemsResponse.json() as { value: Array<{ Title?: string;[key: string]: unknown }> }).value;
      return new Set(items.filter(item => {
        const targetEmail = (userEmail || '').toLowerCase().trim();
        const targetName = (userDisplayName || context.pageContext.user.displayName || '').toLowerCase().trim();
        const recipients = DashboardDataService.getRecipientDetails(item[reminderRecipientField]);
        return recipients.some(r =>
          (targetEmail && r.email && (r.email === targetEmail || r.email.indexOf(targetEmail) !== -1 || targetEmail.indexOf(r.email) !== -1)) ||
          (targetName && r.title && (r.title === targetName || r.title.indexOf(targetName) !== -1 || targetName.indexOf(r.title) !== -1))
        );
      }).map(item => (item.Title || '').trim().toLocaleLowerCase()).filter(Boolean));
    } catch (error) {
      console.warn('Unable to resolve municipalities for Reminder Recipient access:', error);
      return new Set<string>();
    }
  }

  /** Resolves Reminder Recipient municipality access when a web part stores the list GUID. */
  public static async getReminderRecipientMunicipalities(context: WebPartContext, userEmail: string, municipalityListId: string, userDisplayName?: string): Promise<Set<string>> {
    if (!municipalityListId) return new Set<string>();
    const webUrl = context.pageContext.web.absoluteUrl;
    try {
      const listEndpoint = `${webUrl}/_api/web/lists(guid'${municipalityListId}')`;
      const fieldsResponse = await context.spHttpClient.get(`${listEndpoint}/fields?$select=Title,InternalName`, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
      if (!fieldsResponse.ok) return new Set<string>();
      const fields = (await fieldsResponse.json() as { value: Array<{ Title?: string; InternalName?: string }> }).value;
      const reminderRecipientField = DashboardDataService.findReminderRecipientField(fields);
      if (!reminderRecipientField) return new Set<string>();
      const itemsResponse = await context.spHttpClient.get(`${listEndpoint}/items?$select=Title,${reminderRecipientField}/EMail&$expand=${reminderRecipientField}&$top=5000`, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
      if (!itemsResponse.ok) return new Set<string>();
      const items = (await itemsResponse.json() as { value: Array<{ Title?: string;[key: string]: unknown }> }).value;
      return new Set(items.filter(item => {
        const emails = DashboardDataService.getRecipientEmails(item[reminderRecipientField]);
        const targetEmail = (userEmail || '').toLowerCase().trim();
        const targetName = (userDisplayName || context.pageContext.user.displayName || '').toLowerCase().trim();
        const recipients = DashboardDataService.getRecipientDetails(item[reminderRecipientField]);
        return recipients.some(r =>
          (targetEmail && r.email && (r.email === targetEmail || r.email.indexOf(targetEmail) !== -1 || targetEmail.indexOf(r.email) !== -1)) ||
          (targetName && r.title && (r.title === targetName || r.title.indexOf(targetName) !== -1 || targetName.indexOf(r.title) !== -1))
        );
      }).map(item => (item.Title || '').trim().toLocaleLowerCase()).filter(Boolean));
    } catch (error) {
      console.warn('Unable to resolve Reminder Recipient municipalities:', error);
      return new Set<string>();
    }
  }

  private static findReminderRecipientField(fields: Array<{ Title?: string; InternalName?: string }>): string | undefined {
    const normalise = (value: string | undefined): string => (value || '').toLocaleLowerCase().replace(/[^a-z]/g, '');
    return fields.find(field => normalise(field.Title) === 'reminderrecipient')?.InternalName ||
      fields.find(field => normalise(field.Title).includes('reminderrecipient'))?.InternalName ||
      fields.find(field => normalise(field.InternalName).includes('reminderrecipient'))?.InternalName;
  }

  private static getListEndpoint(listReference: string): string {
    const value = listReference.trim();
    const guid = value.replace(/[{}]/g, '');
    return /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(guid)
      ? `getById(guid'${guid}')`
      : `getByTitle('${value.replace(/'/g, "''")}')`;
  }

  /** Resolves either a list title/ID or a pasted SharePoint list URL. */
  private static getListItemsUrl(context: WebPartContext, listReference: string): string {
    const value = listReference.trim();
    if (/^https?:\/\//i.test(value)) {
      try {
        const parsed = new URL(value);
        const listMatch = parsed.pathname.match(/^(.*?\/Lists\/[^/]+)/i);
        if (listMatch) {
          const listPath = listMatch[1];
          const listsIndex = listPath.toLocaleLowerCase().indexOf('/lists/');
          const webPath = listsIndex >= 0 ? listPath.slice(0, listsIndex) : '';
          const webUrl = `${parsed.protocol}//${parsed.host}${webPath}`;
          return `${webUrl}/_api/web/GetList('${listPath.replace(/'/g, "''")}')/items`;
        }
      } catch {
        // Use the regular resolver below when the configured value is invalid.
      }
    }
    return `${context.pageContext.web.absoluteUrl}/_api/web/lists/${DashboardDataService.getListEndpoint(value)}/items`;
  }

  private static getRecipientDetails(value: unknown): Array<{ email: string; title: string }> {
    const people = Array.isArray(value)
      ? value
      : Array.isArray((value as { results?: unknown[] } | undefined)?.results)
        ? (value as { results: unknown[] }).results
        : value ? [value] : [];
    return people.map(person => {
      if (typeof person === 'string') return { email: person.toLowerCase().trim(), title: person.toLowerCase().trim() };
      const record = person as { EMail?: string; Email?: string; Title?: string; Name?: string; UserPrincipalName?: string };
      let email = record.EMail || record.Email || record.UserPrincipalName || '';
      if (!email && record.Name && record.Name.indexOf('|') !== -1) {
        email = record.Name.split('|').pop() || '';
      }
      return {
        email: (email || '').toLowerCase().trim(),
        title: (record.Title || '').toLowerCase().trim()
      };
    });
  }

  private static getRecipientEmails(value: unknown): string[] {
    const people = Array.isArray(value)
      ? value
      : Array.isArray((value as { results?: unknown[] } | undefined)?.results)
        ? (value as { results: unknown[] }).results
        : value ? [value] : [];
    return people.map(person => {
      const record = person as { EMail?: string; Email?: string };
      return record.EMail || record.Email || '';
    }).filter(Boolean);
  }

  /**
   * Fetches active local authorities from Smart_Municipalities lookup list
   */

  /**
   * Fetches dynamic TeamStage choices from configured SharePoint source list field definition
   */
  public static async getStageChoices(context: WebPartContext, formListId?: string, forceRefresh: boolean = false): Promise<string[]> {
    if (!formListId) return [];
    const cached = forceRefresh ? null : DashboardCacheService.get<string[]>(DashboardCacheService.STAGES_KEY);
    if (cached) return cached;

    const webUrl = context.pageContext.web.absoluteUrl;
    const listEndpoint = DashboardDataService.getListEndpoint(formListId);
    const url = `${webUrl}/_api/web/lists/${listEndpoint}/fields?$select=InternalName,Choices,TypeAsString&$filter=InternalName eq 'TeamStage'`;

    try {
      const res: SPHttpClientResponse = await context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      if (res.ok) {
        const json = await res.json();
        const fields = json.value || json.d?.results || [];
        if (fields.length > 0 && fields[0].Choices) {
          const choices = fields[0].Choices.results || fields[0].Choices || [];
          const cleanChoices: string[] = choices.filter((c: any) => typeof c === 'string' && Boolean(c.trim()));
          if (cleanChoices.length > 0) {
            DashboardCacheService.set(DashboardCacheService.STAGES_KEY, cleanChoices);
            return cleanChoices;
          }
        }
      }
    } catch (e) {
      console.warn('Unable to load TeamStage choices from field definition:', e);
    }
    return [];
  }

  public static async getMunicipalities(
    context: WebPartContext,
    municipalitiesListTitle?: string
  ): Promise<string[]> {
    if (!municipalitiesListTitle) return [];
    const listId = municipalitiesListTitle;

    const cacheKey = `${DashboardCacheService.MUNICIPALITIES_KEY}-${listId}`;
    const cached = DashboardCacheService.get<string[]>(cacheKey);
    if (cached) return cached;

    const url = `${DashboardDataService.getListItemsUrl(context, listId)}?$select=Title&$filter=Title ne null&$orderby=Title&$top=5000`;

    try {
      const res: SPHttpClientResponse = await context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      if (res.ok) {
        const json = await res.json();
        const items = json.value || json.d?.results || [];
        const names: string[] = items
          .map((i: any) => i.Title || i.MunicipalityName || i.Name)
          .filter((n: string) => n && typeof n === 'string' && n.trim().length > 0);

        const uniqueSorted = Array.from(new Set(names)).sort((a, b) => a.localeCompare(b, 'he'));
        if (uniqueSorted.length > 0) {
          DashboardCacheService.set(cacheKey, uniqueSorted);
          return uniqueSorted;
        }
      }
    } catch (e) {
      console.warn('Error fetching municipalities list:', e);
    }

    // Authorities must always come from the configured SharePoint list.
    return [];
  }

  public static async deleteForm(context: WebPartContext, formId: number, roleGroupIds: IRoleGroupIds, formListId?: string, answersListTitle?: string): Promise<void> {
    const role = await DashboardDataService.getUserRoleContext(context, roleGroupIds);
    if (!role.isAdmin) throw new Error('Only an Admin / System administrator can delete forms.');
    if (!formListId || !answersListTitle) throw new Error('Select the Main forms list and Answers list in the Dashboard web part properties.');
    const webUrl = context.pageContext.web.absoluteUrl;
    const answerUrl = `${webUrl}/_api/web/lists/${DashboardDataService.getListEndpoint(answersListTitle)}/items?$select=Id&$filter=FormIDId eq ${formId}&$top=500`;
    const answerResponse = await context.spHttpClient.get(answerUrl, SPHttpClient.configurations.v1);
    const answerItems = answerResponse.ok ? ((await answerResponse.json()).value || []) : [];
    for (const answer of answerItems) await DashboardDataService.recycleItem(context, answersListTitle, answer.Id, true);
    await DashboardDataService.recycleItem(context, formListId, formId, true);
  }

  private static async recycleItem(context: WebPartContext, listTitleOrId: string, itemId: number, _isId: boolean = false): Promise<void> {
    const listEndpoint = DashboardDataService.getListEndpoint(listTitleOrId);
    const url = `${context.pageContext.web.absoluteUrl}/_api/web/lists/${listEndpoint}/items(${itemId})/recycle()`;
    const response = await context.spHttpClient.post(url, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
    if (!response.ok) throw new Error(`Unable to move item ${itemId} to the recycle bin.`);
  }

  /** Finds the current Smart Form PDF in its Form-{id} folder first. */
  private static async getTargetLibraryPdfUrl(context: WebPartContext, targetDocumentLibraryUrl: string, formRecord: ICivixFormRecord): Promise<string | undefined> {
    let libraryUrl = targetDocumentLibraryUrl.trim().replace(/[?#].*$/, '').replace(/\/Forms\/[^/]+$/i, '').replace(/\/+$/, '');
    if (!libraryUrl) return undefined;

    let targetWebUrl = context.pageContext.web.absoluteUrl;
    let serverRelativeLibraryUrl = libraryUrl;
    if (/^https?:\/\//i.test(libraryUrl)) {
      try {
        const pageUrl = encodeURIComponent(libraryUrl.replace(/'/g, "''"));
        const resolveWebUrl = `${context.pageContext.web.absoluteUrl}/_api/SP.Web.GetWebUrlFromPageUrl(@v)?@v='${pageUrl}'`;
        const resolveResponse = await context.spHttpClient.get(resolveWebUrl, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
        if (resolveResponse.ok) {
          const resolved = await resolveResponse.json() as { value?: string };
          targetWebUrl = resolved.value || targetWebUrl;
        }
      } catch {
        // The target URL can still be queried when it belongs to the current web.
      }
      const parsedUrl = new URL(libraryUrl);
      serverRelativeLibraryUrl = parsedUrl.pathname;
    } else if (!libraryUrl.startsWith('/')) {
      // The Dashboard property accepts a document-library name. Resolve its
      // actual root folder so library titles with spaces work correctly.
      const libraryByNameUrl = `${targetWebUrl}/_api/web/lists/getbytitle('${libraryUrl.replace(/'/g, "''")}')?$select=RootFolder/ServerRelativeUrl&$expand=RootFolder`;
      const libraryResponse = await context.spHttpClient.get(libraryByNameUrl, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
      if (!libraryResponse.ok) throw new Error(`Unable to find the document library named "${libraryUrl}" (HTTP ${libraryResponse.status}).`);
      const library = await libraryResponse.json() as { RootFolder?: { ServerRelativeUrl?: string }; d?: { RootFolder?: { ServerRelativeUrl?: string } } };
      serverRelativeLibraryUrl = library.RootFolder?.ServerRelativeUrl || library.d?.RootFolder?.ServerRelativeUrl || '';
      if (!serverRelativeLibraryUrl) throw new Error(`The document library named "${libraryUrl}" has no root folder.`);
    }
    serverRelativeLibraryUrl = decodeURIComponent(serverRelativeLibraryUrl).replace(/\/+$/, '');
    if (!serverRelativeLibraryUrl.startsWith('/')) serverRelativeLibraryUrl = `/${serverRelativeLibraryUrl}`;

    const getFiles = async (folderUrl: string, allowMissingFolder: boolean = false): Promise<Array<{ Name?: string; ServerRelativeUrl?: string }>> => {
      const endpoint = `${targetWebUrl}/_api/web/GetFolderByServerRelativeUrl('${folderUrl.replace(/'/g, "''")}')/Files?$select=Name,ServerRelativeUrl&$top=5000`;
      const response = await context.spHttpClient.get(endpoint, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
      if (!response.ok) {
        if (allowMissingFolder && response.status === 404) return [];
        throw new Error(`Unable to access the target document library (HTTP ${response.status}).`);
      }
      const data = await response.json() as { value?: Array<{ Name?: string; ServerRelativeUrl?: string }>; d?: { results?: Array<{ Name?: string; ServerRelativeUrl?: string }> } };
      return data.value || data.d?.results || [];
    };
    const currentPdfName = `SmartForm-${formRecord.id}.pdf`;
    const safePart = (value: string): string => value.trim().replace(/[~"#%&*:<>?\\/\\\\{|}]/g, '-').replace(/\s+/g, ' ').replace(/[. ]+$/g, '');
    const submissionDate = formRecord.submissionDate ? new Date(formRecord.submissionDate) : new Date(`${formRecord.updatedAt}T12:00:00`);
    const date = [`0${submissionDate.getDate()}`.slice(-2), `0${submissionDate.getMonth() + 1}`.slice(-2), String(submissionDate.getFullYear())].join('-');
    const readablePdfName = `${[safePart(formRecord.authority), safePart(formRecord.stage), date].filter(Boolean).join(' ')}.pdf`;

    // Smart Form stores its document-library copy at
    // <library root>/Form-<form id>/<Authority> <Stage> <dd-MM-yyyy>.pdf.
    const formFolderFiles = await getFiles(`${serverRelativeLibraryUrl}/Form-${formRecord.id}`, true);
    const formFolderPdf = formFolderFiles.find(file => file.Name === readablePdfName || file.Name === currentPdfName)?.ServerRelativeUrl;
    if (formFolderPdf) return formFolderPdf;

    // A document-library item query includes files in every nested folder.
    // This also covers folders whose name does not match the dashboard record
    // ID, while still opening only the exact submitted PDF for this row.
    const listUrl = `${targetWebUrl}/_api/web/GetList(@l)/items?@l='${encodeURIComponent(serverRelativeLibraryUrl.replace(/'/g, "''"))}'&$select=FileLeafRef,FileRef,FSObjType&$filter=FSObjType eq 0 and FileLeafRef eq '${currentPdfName.replace(/'/g, "''")}'&$top=1`;
    const listResponse = await context.spHttpClient.get(listUrl, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
    if (listResponse.ok) {
      const listData = await listResponse.json() as { value?: Array<{ FileRef?: string }>; d?: { results?: Array<{ FileRef?: string }> } };
      const libraryPdf = (listData.value || listData.d?.results || [])[0]?.FileRef;
      if (libraryPdf) return libraryPdf;
    }

    // Support PDFs uploaded to the library root by older configurations.
    const files = await getFiles(serverRelativeLibraryUrl);
    const currentPdf = files.find(file => file.Name === currentPdfName)?.ServerRelativeUrl;
    if (currentPdf) return currentPdf;

    // Keep PDFs created before the readable-name change available.
    const legacyDate = [`0${submissionDate.getDate()}`.slice(-2), `0${submissionDate.getMonth() + 1}`.slice(-2), String(submissionDate.getFullYear())].join('.');
    const legacyReadablePdfName = `${[safePart(formRecord.authority), safePart(formRecord.stage), legacyDate].filter(Boolean).join(' ')}.pdf`;
    return files.find(file => file.Name === readablePdfName || file.Name === legacyReadablePdfName)?.ServerRelativeUrl;
  }

  /** Returns the submitted PDF stored in the configured document library. */
  public static getFormPdfUrl(context: WebPartContext, formRecord: ICivixFormRecord, targetDocumentLibraryUrl?: string): Promise<string | undefined> {
    const libraryUrl = targetDocumentLibraryUrl?.trim();
    return libraryUrl ? DashboardDataService.getTargetLibraryPdfUrl(context, libraryUrl, formRecord) : Promise.resolve(undefined);
  }

  /** Uses the configured list when available; otherwise finds the list that contains questionnaire fields. */
  private static async resolveQuestionnaireListId(context: WebPartContext, questionnaireListId?: string): Promise<string> {
    if (questionnaireListId?.trim()) return questionnaireListId.trim();
    const listsUrl = `${context.pageContext.web.absoluteUrl}/_api/web/lists?$select=Id,Title,Hidden,BaseTemplate&$filter=Hidden eq false and BaseTemplate eq 100&$top=500`;
    const listsResponse: SPHttpClientResponse = await context.spHttpClient.get(listsUrl, SPHttpClient.configurations.v1);
    if (!listsResponse.ok) throw new Error('Unable to find the questionnaire configuration list.');
    const lists = ((await listsResponse.json()).value || []) as Array<{ Id: string; Title?: string }>;
    const candidates = lists.slice().sort((left, right) => Number(/question|questionnaire/i.test(right.Title || '')) - Number(/question|questionnaire/i.test(left.Title || '')));
    for (const list of candidates) {
      const fieldsUrl = `${context.pageContext.web.absoluteUrl}/_api/web/lists(guid'${list.Id}')/fields?$select=InternalName&$filter=InternalName eq 'QuestionNumber' or InternalName eq 'QuestionLabel' or InternalName eq 'AnswerType'&$top=10`;
      try {
        const fieldsResponse: SPHttpClientResponse = await context.spHttpClient.get(fieldsUrl, SPHttpClient.configurations.v1);
        if (!fieldsResponse.ok) continue;
        const fields = ((await fieldsResponse.json()).value || []) as Array<{ InternalName?: string }>;
        const names = fields.map(field => field.InternalName);
        if (names.indexOf('QuestionNumber') !== -1 && names.indexOf('QuestionLabel') !== -1 && names.indexOf('AnswerType') !== -1) return list.Id;
      } catch { /* Try the next list. */ }
    }
    throw new Error('No questionnaire configuration list was found. Select it in the Dashboard web part properties.');
  }

  /** Gets every displayable questionnaire question for the stages selected on a form. */
  public static async getConfiguredFormQuestions(context: WebPartContext, formRecord: ICivixFormRecord, questionnaireListId?: string): Promise<IFormAnswerDetail[]> {
    const listId = await DashboardDataService.resolveQuestionnaireListId(context, questionnaireListId);
    const url = `${context.pageContext.web.absoluteUrl}/_api/web/lists(guid'${listId}')/items?$select=QuestionNumber,QuestionLabel,Stage,AnswerType,IsQuantitative,HelpText,SortOrder&$orderby=SortOrder&$top=5000`;
    const response: SPHttpClientResponse = await context.spHttpClient.get(url, SPHttpClient.configurations.v1);
    if (!response.ok) throw new Error(`Unable to load questionnaire questions (HTTP ${response.status}).`);
    const payload = await response.json();
    const stages = formRecord.stageValues && formRecord.stageValues.length ? formRecord.stageValues : [formRecord.stage];
    const matchesStage = (questionStage: unknown, selectedStage: string): boolean => {
      const normalise = (value: string): string => value.trim().toLocaleLowerCase();
      const selected = normalise(selectedStage);
      const rawValues: unknown[] = Array.isArray(questionStage) ? questionStage : [questionStage];
      const values: string[] = rawValues.reduce<string[]>((all, value) => {
        if (typeof value === 'string') return all.concat(value);
        if (value && typeof value === 'object' && Array.isArray((value as { results?: unknown[] }).results)) return all.concat((value as { results: unknown[] }).results.filter((item): item is string => typeof item === 'string'));
        return all;
      }, []);
      return values.some(value => normalise(value) === selected || value.split(/;#|\r?\n|,/).some(part => normalise(part) === selected));
    };
    return (payload.value || payload.d?.results || [])
      .filter((question: { QuestionNumber?: number; QuestionLabel?: string; Stage?: unknown; AnswerType?: string; HelpText?: string }) => question.QuestionNumber !== 2 && question.QuestionNumber !== 3 && ['people', 'authority', 'stage'].indexOf(question.AnswerType || '') === -1 && !(question.AnswerType === 'static' && question.QuestionLabel?.trim().toLowerCase() === 'section' && !question.HelpText?.trim()))
      .filter((question: { Stage?: unknown }) => stages.some(stage => matchesStage(question.Stage, stage)))
      .map((question: { QuestionNumber: number; QuestionLabel?: string; Stage?: unknown; IsQuantitative?: boolean; AnswerType?: string }, index: number) => ({ id: -index - 1, questionId: question.QuestionNumber, questionLabel: question.QuestionLabel || `Question ${question.QuestionNumber}`, stage: question.Stage, isQuantitative: !!question.IsQuantitative, answerValue: '', answerType: question.AnswerType || '' }));
  }


  public static async getFormDetails(
    context: WebPartContext,
    formRecord: ICivixFormRecord,
    answersListTitle?: string,
    commentsListTitle?: string,
    targetDocumentLibraryUrl?: string
  ): Promise<IFullFormDetail> {
    const webUrl = context.pageContext.web.absoluteUrl;
    const formId = formRecord.id;

    // Answers are the only data required to render a form.  Comments and a
    // document library are optional dashboard integrations, and their
    // configuration differs between tenants.  Do not let either prevent the
    // PDF export from reading the submitted answers.
    if (!answersListTitle?.trim()) throw new Error('Select the Answers list in the Dashboard web part properties.');
    const aList = answersListTitle.trim();
    const cList = commentsListTitle?.trim();
    const targetLibraryUrl = targetDocumentLibraryUrl?.trim();

    let answers: IFormAnswerDetail[] = [];
    let comments: IFormCommentDetail[] = [];
    let pdfUrl: string | undefined = undefined;

    // Fetch Answers
    try {
      const answersUrl = `${webUrl}/_api/web/lists/${DashboardDataService.getListEndpoint(aList)}/items?$select=Id,FormAnswer&$filter=FormIDId eq ${formId}&$top=200`;
      const resAnswers: SPHttpClientResponse = await context.spHttpClient.get(answersUrl, SPHttpClient.configurations.v1);
      if (resAnswers.ok) {
        const json = await resAnswers.json();
        const items = json.value || json.d?.results || [];
        answers = items.reduce((result: IFormAnswerDetail[], item: any) => {
          try {
            const savedAnswers: Array<{ questionId: number; questionLabel?: string; isQuantitative?: boolean; answerValue?: string; commentValue?: string; repeatEntries?: Array<{ id: string; answers: Record<string, string> }> }> = JSON.parse(item.FormAnswer || '[]');
            const questionLabels = new Map<number, string>(savedAnswers.map(answer => [answer.questionId, answer.questionLabel || `Question ${answer.questionId}`]));
            savedAnswers.forEach((answer, index) => {
              result.push({
                id: item.Id * 100000 + index * 100,
                questionId: answer.questionId,
                questionLabel: answer.questionLabel || `Question ${answer.questionId}`,
                isQuantitative: !!answer.isQuantitative,
                answerValue: answer.answerValue || '',
                answerType: 'Saved form answer'
              });
              if (answer.commentValue?.trim()) comments.push({
                id: item.Id * 100000 + index * 100 + 99,
                questionId: answer.questionId,
                commentText: answer.commentValue,
                commentBy: 'Form comment',
                commentDate: ''
              });
              (answer.repeatEntries || []).forEach((entry, entryIndex) => {
                Object.keys(entry.answers || {}).forEach((questionKey, answerIndex) => {
                  const legacyQuestionNumber = Number(questionKey);
                  const isLegacyNumber = Number.isFinite(legacyQuestionNumber) && questionKey.trim() !== '';
                  const questionId = isLegacyNumber ? legacyQuestionNumber : -(item.Id * 100000 + index * 100 + entryIndex * 10 + answerIndex + 1);
                  result.push({
                    id: item.Id * 100000 + index * 100 + entryIndex * 10 + answerIndex + 1,
                    questionId,
                    questionLabel: isLegacyNumber ? questionLabels.get(legacyQuestionNumber) || `Question ${questionKey}` : questionKey,
                    answerValue: entry.answers[questionKey] || '',
                    answerType: `Repeat entry ${entryIndex + 1}`
                  });
                });
              });
            });
          } catch {
            console.warn(`Invalid FormAnswer JSON in Smart_FormAnswers item ${item.Id}.`);
          }
          return result;
        }, []);
      }
    } catch (e) {
      console.warn('Error fetching form answers:', e);
    }

    // Fetch Comments
    if (cList) try {
      const commentsUrl = `${webUrl}/_api/web/lists/${DashboardDataService.getListEndpoint(cList)}/items?$top=500`;
      const resComments: SPHttpClientResponse = await context.spHttpClient.get(commentsUrl, SPHttpClient.configurations.v1);
      if (resComments.ok) {
        const json = await resComments.json();
        const items = json.value || json.d?.results || [];
        comments = comments.concat(items
          .filter((c: any) => {
            const fNum = Number(c.FormID ?? c.FormNumber ?? c.Title);
            return fNum === formId;
          })
          .map((c: any) => ({
            id: c.Id,
            questionId: Number(c.QuestionID || c.QuestionId || c.Id),
            commentText: String(c.CommentText || c.Comment || ''),
            commentBy: String(c.CommentBy?.Title || c.CommentBy || 'מנהל תוכנית'),
            commentDate: String(c.CommentDate || c.Created || '')
          })));
      }
    } catch (e) {
      console.warn('Error fetching form comments:', e);
    }

    // PDFs generated by Smart Form are saved to its configured target library.
    if (targetLibraryUrl) try {
      pdfUrl = await DashboardDataService.getTargetLibraryPdfUrl(context, targetLibraryUrl, formRecord);
    } catch (e) {
      console.warn('Error fetching PDF document link from target library:', e);
    }

    return {
      formRecord,
      answers,
      comments,
      pdfUrl
    };
  }

  /**
   * Generates formatted multi-column Excel spreadsheet (.xlsx) including quantitative columns
   */
  /** Exports every configured question for every dashboard form, leaving unanswered values blank. */
  public static async exportAllFormQuestionsExcel(context: WebPartContext, records: ICivixFormRecord[], answersListTitle?: string, questionnaireListId?: string, smartFormUrl?: string): Promise<void> {
    if (!answersListTitle) throw new Error('Select the Answers list in the Dashboard web part properties.');
    const formsById = new Map<number, ICivixFormRecord>(records.map(record => [record.id, record]));
    const answerItems: Array<{ Id: number; FormIDId?: number; FormAnswer?: string }> = [];
    let url = `${context.pageContext.web.absoluteUrl}/_api/web/lists/${DashboardDataService.getListEndpoint(answersListTitle)}/items?$select=Id,FormIDId,FormAnswer&$top=2000`;
    while (url) {
      const response: SPHttpClientResponse = await context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      if (!response.ok) throw new Error(`Unable to load form answers (HTTP ${response.status}).`);
      const payload = await response.json();
      answerItems.push(...(payload.value || payload.d?.results || []));
      url = payload['@odata.nextLink'] || payload.d?.__next || '';
    }
    interface IQuestionConfig { QuestionNumber: number; QuestionLabel?: string; Stage?: string | string[]; AnswerType?: string; SortOrder?: number; }
    const listId = await DashboardDataService.resolveQuestionnaireListId(context, questionnaireListId);
    const questionsUrl = `${context.pageContext.web.absoluteUrl}/_api/web/lists(guid'${listId}')/items?$select=QuestionNumber,QuestionLabel,Stage,AnswerType,SortOrder&$orderby=SortOrder&$top=5000`;
    const questionsResponse: SPHttpClientResponse = await context.spHttpClient.get(questionsUrl, SPHttpClient.configurations.v1);
    if (!questionsResponse.ok) throw new Error(`Unable to load questionnaire questions (HTTP ${questionsResponse.status}).`);
    const questions = ((await questionsResponse.json()).value || []) as IQuestionConfig[];
    const toPlainText = (value: string | undefined): string => {
      let str = String(value || '').trim();
      if (!str) return '';
      if (str === 'on') return 'כן';
      if (str === 'off') return 'לא';
      if (str.indexOf('on|') === 0) {
        const parts = str.split('|').slice(1).map(p => p.trim()).filter(Boolean);
        if (parts.length === 0) return 'כן';
        if (parts.length === 1) return `כן — ${parts[0]}`;
        return `כן: ${parts.join(', ')}`;
      }
      if (str.indexOf('off|') === 0) return 'לא';
      if (str.indexOf('|') !== -1 && str.indexOf('<') === -1) {
        const parts = str.split('|').map(p => p.trim()).filter(Boolean);
        if (parts.length > 1) return parts.join(', ');
      }
      return str
        .replace(/<br\s*\/?\s*>/gi, '\n')
        .replace(/<\/(p|div|li|h[1-6])>/gi, '\n')
        .replace(/<[^>]+>/g, '')
        .replace(/&nbsp;/gi, ' ')
        .replace(/&amp;/gi, '&')
        .replace(/&lt;/gi, '<')
        .replace(/&gt;/gi, '>')
        .replace(/&quot;/gi, '"')
        .trim();
    };
    const matchesStage = (questionStage: string | string[] | undefined, stage: string): boolean => {
      const normalise = (value: string): string => value.trim().toLocaleLowerCase();
      const selected = normalise(stage);
      const rawValues: unknown[] = Array.isArray(questionStage) ? questionStage : [questionStage];
      const values: string[] = rawValues.reduce<string[]>((all, value) => {
        if (typeof value === 'string') return all.concat(value);
        if (value && typeof value === 'object' && Array.isArray((value as { results?: unknown[] }).results)) return all.concat((value as { results: unknown[] }).results.filter((item): item is string => typeof item === 'string'));
        return all;
      }, []);
      return values.some(value => normalise(value) === selected || value.split(/;#|\r?\n|,/).some(part => normalise(part) === selected));
    };
    const formColumns = (form: ICivixFormRecord): Record<string, string | number> => ({ 'Submission ID': form.id, 'Respondent Name': form.fullName, 'Respondent Email': form.email, Municipality: form.authority, 'Team Stage': form.stage, Status: form.status, 'Last Update Date': form.updatedAt });
    const questionStage = (stage: IQuestionConfig['Stage']): string => {
      if (Array.isArray(stage)) return stage.join(', ');
      if (typeof stage === 'string') return stage;
      if (stage && typeof stage === 'object' && Array.isArray((stage as { results?: unknown[] }).results)) return (stage as { results: unknown[] }).results.filter((value): value is string => typeof value === 'string').join(', ');
      return '';
    };
    const savedByForm = new Map<number, Map<number, { answerValue?: string; commentValue?: string; repeatEntries?: Array<{ answers?: Record<number, string> }> }>>();
    answerItems.forEach(item => {
      const formId = Number(item.FormIDId);
      if (!formsById.has(formId)) return;
      try {
        const savedAnswers: Array<{ questionId: number; questionLabel?: string; answerValue?: string; commentValue?: string; repeatEntries?: Array<{ answers?: Record<number, string> }> }> = JSON.parse(item.FormAnswer || '[]');
        const saved = savedByForm.get(formId) || new Map();
        savedAnswers.forEach(answer => saved.set(answer.questionId, answer));
        savedByForm.set(formId, saved);
      } catch { console.warn(`Invalid FormAnswer JSON in Smart_FormAnswers item ${item.Id}.`); }
    });
    const isExportableQuestion = (question: IQuestionConfig): boolean => question.QuestionNumber !== 2 && question.QuestionNumber !== 3
      && ['people', 'authority', 'stage'].indexOf(question.AnswerType || '') === -1
      && !(question.AnswerType === 'static' && question.QuestionLabel?.trim().toLowerCase() === 'section');
    const questionsForForm = (form: ICivixFormRecord): IQuestionConfig[] => {
      const stages = form.stageValues && form.stageValues.length ? form.stageValues : [form.stage];
      return questions.filter(isExportableQuestion).filter(question => stages.some(stage => matchesStage(question.Stage, stage)));
    };
    // Each configured question is a column. Adding the configured stage keeps
    // identical labels from different stages understandable in the worksheet.
    const questionColumns: Array<{ question: IQuestionConfig; header: string }> = [];
    const usedQuestionHeaders = new Set<string>();
    questions.filter(isExportableQuestion).forEach(question => {
      const stage = questionStage(question.Stage);
      const baseHeader = `${question.QuestionLabel || `Question ${question.QuestionNumber}`}${stage ? ` - ${stage}` : ''}`;
      // A duplicate label/stage must still have an independent destination cell.
      const header = usedQuestionHeaders.has(baseHeader) ? `${baseHeader} (Question ${question.QuestionNumber})` : baseHeader;
      usedQuestionHeaders.add(header);
      questionColumns.push({ question, header });
    });
    const generalHeaders = ['Submission ID', 'Respondent Name', 'Respondent Email', 'Municipality', 'Team Stage', 'Status', 'Last Update Date'];
    // Keep the Smart Form link at the far right, after every dynamic question
    // column, so the established form and answer columns stay put.
    const headers = generalHeaders.concat(questionColumns.map(column => column.header), ['URL']);
    const getSmartFormUrl = (formId: number): string => {
      const baseUrl = (smartFormUrl || '').trim();
      if (!baseUrl) return '';
      return `${baseUrl}${baseUrl.indexOf('?') === -1 ? '?' : '&'}formId=${formId}`;
    };
    const rows: Array<Record<string, string | number>> = [];
    records.forEach(form => {
      const row: Record<string, string | number> = { ...formColumns(form) };
      const applicableQuestionNumbers = new Set<number>(questionsForForm(form).map(question => question.QuestionNumber));
      const saved = savedByForm.get(form.id) || new Map();
      questionColumns.forEach(({ question, header }) => {
        if (!applicableQuestionNumbers.has(question.QuestionNumber)) {
          row[header] = '';
          return;
        }
        const answer = saved.get(question.QuestionNumber);
        const values: string[] = [];
        const answerText = toPlainText(answer?.answerValue);
        const commentText = toPlainText(answer?.commentValue);
        if (answerText) values.push(answerText);
        if (commentText) values.push(`Comment: ${commentText}`);
        row[header] = values.join('\n');
      });
      // Repeat entries are stored under their parent question. Merge every
      // repeated answer into the column for the question it answers.
      saved.forEach(answer => (answer.repeatEntries || []).forEach((entry: { answers?: Record<number, string> }, entryIndex: number) => Object.keys(entry.answers || {}).forEach(questionNumber => {
        const number = Number(questionNumber);
        const column = questionColumns.filter(candidate => candidate.question.QuestionNumber === number)[0];
        // The previous row-based export included repeat answers whenever their
        // parent question applied, even when the child question has no stage
        // configured of its own. Keep that behaviour in the pivoted layout.
        if (!column) return;
        const repeatAnswerText = toPlainText(entry.answers?.[number]);
        if (!repeatAnswerText) return;
        const existing = String(row[column.header] || '');
        const repeatValue = `Repeat entry ${entryIndex + 1}: ${repeatAnswerText}`;
        row[column.header] = existing ? `${existing}\n${repeatValue}` : repeatValue;
      })));
      row.URL = getSmartFormUrl(form.id);
      rows.push(row);
    });

    try {
      // Convert every value at the export boundary. This protects the workbook
      // even if SharePoint returns an unexpected lookup, choice, or rich-text value.
      const excelRows = rows.map(row => headers.map(header => DashboardDataService.sanitizeCellValue(row[header])));
      const workbook = XLSX.utils.book_new();
      // Open the workbook in right-to-left sheet view for the Hebrew dashboard.
      workbook.Workbook = { Views: [{ RTL: true }] };
      const usedSheetNames = new Set<string>();
      // Excel allows at most 1,048,576 rows per worksheet, including the header.
      const maxRowsPerWorksheet = 1048575;
      const rowBatches: Array<Array<Array<string | number | boolean>>> = [];
      for (let start = 0; start < excelRows.length || (start === 0 && excelRows.length === 0); start += maxRowsPerWorksheet) {
        rowBatches.push(excelRows.slice(start, start + maxRowsPerWorksheet));
      }
      rowBatches.forEach((rowBatch, index) => {
        const worksheetRows: Array<Array<string | number | boolean>> = [headers.map(header => DashboardDataService.sanitizeCellValue(header))].concat(rowBatch);
        const worksheet = XLSX.utils.aoa_to_sheet(worksheetRows);
        const requestedName = index === 0 ? 'All Form Questions' : `All Form Questions ${index + 1}`;
        XLSX.utils.book_append_sheet(workbook, worksheet, DashboardDataService.getSafeSheetName(requestedName, usedSheetNames));
      });

      // SheetJS returns an ArrayBuffer for type: 'array'. Do not write a binary
      // string into a Blob: that creates a ZIP file Excel cannot open reliably.
      const workbookData = XLSX.write(workbook, { bookType: 'xlsx', type: 'array' }) as ArrayBuffer;
      const verifiedWorkbook = XLSX.read(workbookData, { type: 'array' });
      const verifiedRowCount = verifiedWorkbook.SheetNames.reduce((count, sheetName) => {
        return count + Math.max(0, XLSX.utils.sheet_to_json(verifiedWorkbook.Sheets[sheetName], { header: 1, blankrows: true }).length - 1);
      }, 0);
      if (verifiedRowCount !== excelRows.length) {
        throw new Error(`Workbook validation failed: expected ${excelRows.length} rows but read ${verifiedRowCount}.`);
      }

      const blob = new Blob([workbookData], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const downloadUrl = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = downloadUrl;
      link.download = `civix-all-form-questions-${new Date().toISOString().slice(0, 10)}.xlsx`;
      document.body.appendChild(link);
      link.click();
      link.remove();
      window.setTimeout(() => URL.revokeObjectURL(downloadUrl), 0);
    } catch (error) {
      console.error('Unable to generate the all-form-questions Excel workbook:', error);
      throw new Error('The Excel export could not be created. Please try again or contact support.');
    }
  }
  public static exportQuantitativeExcel(records: ICivixFormRecord[], filenamePrefix: string = 'civix-dashboard'): void {
    const dataRows = records.map(r => ({
      'Submission ID': r.id,
      'Respondent Name': r.fullName,
      'Respondent Email': r.email,
      'Municipality': r.authority,
      'Team Stage': r.stage,
      'Status': r.status,
      'Last Update Date': r.updatedAt
    }));

    const worksheet = XLSX.utils.json_to_sheet(dataRows);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, 'Dashboard Forms');

    const fileName = `${filenamePrefix}-${new Date().toISOString().slice(0, 10)}.xlsx`;
    XLSX.writeFile(workbook, fileName);
  }
}
