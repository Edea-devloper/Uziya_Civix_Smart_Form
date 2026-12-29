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

import * as strings from 'CivixFormsManagementDashboardWebPartStrings';
import CivixFormsManagementDashboard from './components/CivixFormsManagementDashboard';
import { ICivixFormsManagementDashboardProps } from './components/ICivixFormsManagementDashboardProps';
import {
  DEFAULT_PAGE_HEADING,
  DEFAULT_PAGE_SIZE,
  DEFAULT_TOPBAR_TAGLINE
} from './constants/CivixDefaults';

const PAGE_CHROME_STYLE_ID: string = 'civix-dashboard-page-chrome-style';
const PAGE_CHROME_HIDING_STYLES: string = `
  #SuiteNavWrapper, #spSiteHeader, #spCommandBar, .commandBarWrapper,
  #spLeftNav, #spSiteFooter, #sp-appBar, #CommentsWrapper,
  div[data-automation-id="pageHeader"], div[data-automationid="SimpleFooter"] {
    display: none !important;
  }
  div[data-automation-id="CanvasZone-SectionContainer"] { max-width: none !important; }
  div[data-automation-id="CanvasControl"], div[data-automation-id="CanvasSection"],
  div[data-automation-id="CanvasZone"] { padding: 0 !important; margin: 0 !important; }
`;

export interface ICivixFormsManagementDashboardWebPartProps {
  description: string;
  smartFormUrl: string;
  adminGroupId: string;
  programManagerGroupId: string;
  innovationLeaderGroupId: string;
  dataPersonGroupId: string;
  /** Legacy setting retained so existing dashboard instances keep working. */
  formListId?: string;
  mainListTitle?: string;
  authorityListUrl?: string;
  municipalitiesListTitle?: string;
  answersListTitle?: string;
  questionnaireListId?: string;
  commentsListTitle?: string;
  targetDocumentLibraryUrl?: string;
  pageSize?: string;
  logoUrl?: string;
  knowledgeBaseHomeUrl?: string;
  topbarTagline?: string;
  pageHeading?: string;
}

export default class CivixFormsManagementDashboardWebPart extends BaseClientSideWebPart<ICivixFormsManagementDashboardWebPartProps> {

  private _isDarkTheme: boolean = false;
  private _environmentMessage: string = '';
  private _formListOptions: IPropertyPaneDropdownOption[] = [];
  private _detectedSmartFormUrl: string = '';
  private _isPageChromeHidden: boolean = true;
  private _isModifierShortcutActive: boolean = false;

  protected get supportsFullWidth(): boolean {
    return true;
  }

  public render(): void {
    const element: React.ReactElement<ICivixFormsManagementDashboardProps> = React.createElement(
      CivixFormsManagementDashboard,
      {
        description: this.properties.description,
        isDarkTheme: this._isDarkTheme,
        environmentMessage: this._environmentMessage,
        userDisplayName: this.context.pageContext.user.displayName,
        context: this.context,
        smartFormUrl: this.properties.smartFormUrl || this._detectedSmartFormUrl,
        // Main forms list is the dashboard's single source-list setting. Fall
        // back to the legacy value only for already-configured instances.
        mainListTitle: this.properties.mainListTitle || this.properties.formListId,
        municipalitiesListTitle: this.properties.authorityListUrl || this.properties.municipalitiesListTitle,
        answersListTitle: this.properties.answersListTitle,
        questionnaireListId: this.properties.questionnaireListId,
        commentsListTitle: this.properties.commentsListTitle,
        targetDocumentLibraryUrl: this.properties.targetDocumentLibraryUrl,
        pageSize: this.properties.pageSize,
        logoUrl: this.properties.logoUrl,
        knowledgeBaseHomeUrl: this.properties.knowledgeBaseHomeUrl,
        topbarTagline: this.properties.topbarTagline,
        pageHeading: this.properties.pageHeading,
        roleGroupIds: { adminGroupId: this.properties.adminGroupId, programManagerGroupId: this.properties.programManagerGroupId, innovationLeaderGroupId: this.properties.innovationLeaderGroupId, dataPersonGroupId: this.properties.dataPersonGroupId }
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected onInit(): Promise<void> {
    this._applyPageChromeHidingStyles();
    document.addEventListener('keydown', this._onKeyDown);
    document.addEventListener('keyup', this._onKeyUp);
    return this._getEnvironmentMessage().then(async message => {
      this._environmentMessage = message;
      await this._loadFormListOptions();
      await this._detectSmartFormPage();
    });
  }

  private async _detectSmartFormPage(): Promise<void> {
    if (this.properties.smartFormUrl?.trim()) return;
    const url = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getByTitle('Site Pages')/items?$select=Title,FileRef&$top=500`;
    try {
      const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
      const pages = response.ok ? (await response.json() as { value: Array<{ Title?: string; FileRef?: string }> }).value : [];
      const page = pages.filter(item => item.FileRef).filter(item => `${item.Title || ''} ${item.FileRef || ''}`.toLowerCase().replace(/[^a-z]/g, '').indexOf('smartform') !== -1)[0];
      this._detectedSmartFormUrl = page?.FileRef || '';
    } catch { this._detectedSmartFormUrl = ''; }
  }

  private async _loadFormListOptions(): Promise<void> {
    const url = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists?$select=Id,Title,BaseTemplate,Hidden&$filter=Hidden eq false and BaseTemplate eq 100&$orderby=Title`;
    try {
      const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
      const data = response.ok ? await response.json() as { value: Array<{ Id: string; Title: string }> } : { value: [] };
      this._formListOptions = data.value.map(list => ({ key: list.Id, text: list.Title }));
    } catch { this._formListOptions = []; }
  }

  private _getDropdownOptions(selectedKey: string | undefined, _includeDocumentLibraries: boolean): IPropertyPaneDropdownOption[] {
    const options = this._formListOptions.slice();
    if (selectedKey && !options.some(option => option.key === selectedKey)) {
      options.unshift({ key: selectedKey, text: selectedKey });
    }
    return options;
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

  /** Ctrl+Shift toggles SharePoint chrome so page editing controls are available. */
  private _onKeyDown = (event: KeyboardEvent): void => {
    if (!event.ctrlKey || !event.shiftKey || event.altKey || event.metaKey || this._isModifierShortcutActive) return;
    this._isModifierShortcutActive = true;
    if (this._isPageChromeHidden) this._removePageChromeHidingStyles();
    else this._applyPageChromeHidingStyles();
  };

  private _onKeyUp = (event: KeyboardEvent): void => {
    if (!event.ctrlKey || !event.shiftKey) this._isModifierShortcutActive = false;
  };

  private _applyPageChromeHidingStyles(): void {
    let style = document.getElementById(PAGE_CHROME_STYLE_ID) as HTMLStyleElement | null;
    if (!style) { style = document.createElement('style'); style.id = PAGE_CHROME_STYLE_ID; document.head.appendChild(style); }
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
          header: {
            description: 'Civix Forms Management Dashboard settings'
          },
          groups: [
            {
              groupName: 'SharePoint lists and libraries',
              groupFields: [
                PropertyPaneDropdown('mainListTitle', {
                  label: 'Main forms list',
                  options: this._getDropdownOptions(this.properties.mainListTitle, false),
                  selectedKey: this.properties.mainListTitle
                }),
                PropertyPaneTextField('authorityListUrl', {
                  label: 'Authority list URL',
                  value: this.properties.authorityListUrl,
                  description: 'Paste the SharePoint Authority List URL. Its Title column values are loaded into the Authority dropdown.'
                }),
                PropertyPaneDropdown('answersListTitle', {
                  label: 'Answers list',
                  options: this._getDropdownOptions(this.properties.answersListTitle, false),
                  selectedKey: this.properties.answersListTitle
                }),
                PropertyPaneDropdown('questionnaireListId', {
                  label: 'Questionnaire configuration list',
                  options: this._getDropdownOptions(this.properties.questionnaireListId, false),
                  selectedKey: this.properties.questionnaireListId
                }),
                PropertyPaneTextField('targetDocumentLibraryUrl', {
                  label: 'Document library name',
                  description: 'Enter the library name, for example Smart_KnowledgeDocuments. PDFs are opened from Form-{form ID}/SmartForm-{form ID}.pdf.'
                })
              ]
            },
            {
              groupName: 'Pagination and display',
              groupFields: [
                PropertyPaneTextField('pageSize', {
                  label: 'Items per page',
                  value: String(this.properties.pageSize || DEFAULT_PAGE_SIZE),
                  description: 'Default: 8 items per page',
                  onGetErrorMessage: (val: string) => {
                    const num = Number(val);
                    if (isNaN(num) || num <= 0) {
                      return 'Enter a positive number greater than 0 (for example: 8).';
                    }
                    return '';
                  }
                })
              ]
            },
            {
              groupName: 'Branding and headings',
              groupFields: [
                PropertyPaneTextField('logoUrl', {
                  label: 'Logo image URL',
                  description: 'Default: Civix PNG logo from local assets'
                }),
                PropertyPaneTextField('knowledgeBaseHomeUrl', {
                  label: 'Knowledge base home URL',
                  description: 'Opened in a new tab when users select the Civix logo.'
                }),
                PropertyPaneTextField('topbarTagline', {
                  label: 'Topbar tagline',
                  value: this.properties.topbarTagline || DEFAULT_TOPBAR_TAGLINE,
                  placeholder: DEFAULT_TOPBAR_TAGLINE
                }),
                PropertyPaneTextField('pageHeading', {
                  label: 'Page heading',
                  value: this.properties.pageHeading || DEFAULT_PAGE_HEADING,
                  placeholder: DEFAULT_PAGE_HEADING
                })
              ]
            },
            {
              groupName: 'Integration and navigation',
              groupFields: [
                PropertyPaneTextField('smartFormUrl', {
                  label: 'Smart Form Page URL (e.g. /sites/civix/SitePages/SmartForm.aspx)'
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
