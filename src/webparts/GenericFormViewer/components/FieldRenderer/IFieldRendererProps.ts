import { IFormField } from '../Types/IGenericForm';

export interface IFieldRendererProps {
  field: IFormField;
  value: any;
  onChange: (fieldId: string, value: any) => void;
  readOnly: boolean;
  error?: string;
  context: any;
}
