import { IFormResponse } from '../Types/IGenericForm';

export interface IGenericFormViewerProps {
  formJson: string; // JSON export from Generic Forms
  readOnly: boolean;
  showSubmit: boolean;
  context: any;
  displayMode: number;
  sourceList?: string;
  itemId?: number;
  onSubmit?: (data: IFormResponse) => void;
}
