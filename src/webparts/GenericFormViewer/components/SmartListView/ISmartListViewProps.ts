import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface ISmartListViewProps {
  listName: string;
  filter?: string;
  context: WebPartContext;
}
