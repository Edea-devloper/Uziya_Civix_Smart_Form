import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface ICivixFormsManagementDashboardProps {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  userDisplayName: string;
  context: WebPartContext;
  smartFormUrl?: string;
  mainListTitle?: string;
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
  roleGroupIds: import('../services/DashboardDataService').IRoleGroupIds;
}
