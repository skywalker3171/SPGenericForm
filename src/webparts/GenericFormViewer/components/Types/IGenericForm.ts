export interface IGenericFormDefinition {
  id: string;
  title: string;
  description?: string;
  pages: IFormPage[];
  settings?: any;
}

export interface IFormPage {
  id: string;
  title: string;
  sections: IFormSection[];
  panel?: IFormPanel;  // Kept for backward compatibility
  tabs?: IFormTab[];   // New property for tabbed interface
}

export interface IFormPanel {
  id: string;
  title?: string;
  sections: IFormSection[];
}

export interface IFormTab {
  id: string;
  title: string;  // Required for tab labels
  sections: IFormSection[];
}

export interface IFormSection {
  id: string;
  title?: string;
  columns: number;
  fields: IFormField[];
}

export interface IFormField {
  id: string;
  type: string; // text, multiline, choice, date, number, boolean, person, etc.
  label: string;
  required: boolean;
  placeholder?: string;
  defaultValue?: any;
  choices?: string[];
  multiSelect?: boolean;
  internalName?: string;
  apiName?: string; // SharePoint internal column name for data mapping
  description?: string;
  validation?: any;
}

export interface IFormResponse {
  [fieldId: string]: any;
}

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

export interface IGenericFormViewerState {
  formDefinition: IGenericFormDefinition | null;
  formData: IFormResponse;
  currentPage: number;
  loading: boolean;
  error: string | null;
  loadError?: string;
  isLoading: boolean;
  submitted: boolean;
  validationErrors: { [fieldId: string]: string };
}
