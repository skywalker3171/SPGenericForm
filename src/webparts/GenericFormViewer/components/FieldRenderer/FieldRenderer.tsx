import * as React from 'react';
  import { IFieldRendererProps } from './IFieldRendererProps';
  import { TextField } from '@fluentui/react/lib/TextField';
  import { Dropdown, IDropdownOption } from '@fluentui/react/lib/Dropdown';
  import { Checkbox } from '@fluentui/react/lib/Checkbox';
  import { DatePicker } from '@fluentui/react/lib/DatePicker';
  import { PeoplePicker, PrincipalType } from "@pnp/spfx-controls-react/lib/PeoplePicker";
  import { RichText } from "@pnp/spfx-controls-react/lib/RichText";
  import { Toggle } from '@fluentui/react/lib/Toggle';
  import { Stack } from '@fluentui/react/lib/Stack';
  
  export const FieldRenderer: React.FC<IFieldRendererProps> = (props) => {
  const { field, value, onChange, readOnly, error, context } = props;

  const handleChange = (newValue: any) => {
    onChange(field.id, newValue);
  };

  switch (field.type) {
    case 'text':
    case 'email':
    case 'url':
      return (
        <TextField
          label={field.label}
          required={field.required}
          value={value || ''}
          onChange={(_, newValue) => handleChange(newValue)}
          placeholder={field.placeholder}
          description={field.description}
          disabled={readOnly}
          errorMessage={error}
          type={field.type === 'email' ? 'email' : 'text'}
        />
      );

    case 'multiline':
      return (
        <TextField
          label={field.label}
          required={field.required}
          value={value || ''}
          onChange={(_, newValue) => handleChange(newValue)}
          placeholder={field.placeholder}
          description={field.description}
          disabled={readOnly}
          multiline
          rows={4}
          errorMessage={error}
        />
      );

    case 'number':
      return (
        <TextField
          label={field.label}
          required={field.required}
          value={value || ''}
          onChange={(_, newValue) => handleChange(newValue)}
          //onChange={(_, newValue) => handleChange(field.label, newValue)}
          placeholder={field.placeholder}
          description={field.description}
          disabled={readOnly}
          type="number"
          errorMessage={error}
        />
      );

    case 'choice':
      const options: IDropdownOption[] = (field.choices || []).map(choice => ({
        key: choice,
        text: choice
      }));
      return (
        <Dropdown
          label={field.label}
          required={field.required}
          selectedKey={value}
          onChange={(_, option) => handleChange(option?.key)}
          options={options}
          placeholder={field.placeholder || "Select an option"}
          disabled={readOnly}
          errorMessage={error}
        />
      );

    case 'multichoice':
      return (
        <Stack tokens={{ childrenGap: 8 }}>
          <label>{field.label}{field.required && ' *'}</label>
          {field.description && <span style={{ fontSize: '12px', color: '#605e5c' }}>{field.description}</span>}
          {(field.choices || []).map(choice => (
            <Checkbox
              key={choice}
              label={choice}
              checked={(value || []).includes(choice)}
              onChange={(_, checked) => {
                const currentValues = value || [];
                const newValues = checked
                  ? [...currentValues, choice]
                  : currentValues.filter((v: string) => v !== choice);
                handleChange(newValues);
              }}
              disabled={readOnly}
            />
          ))}
          {error && <span style={{ color: '#a4262c', fontSize: '12px' }}>{error}</span>}
        </Stack>
      );

    case 'boolean':
      return (
        <Toggle
          label={field.label}
          checked={value || false}
          onChange={(_, checked) => handleChange(checked)}
          disabled={readOnly}
          onText="Yes"
          offText="No"
        />
      );

    case 'date':
      return (
        <DatePicker
          label={field.label}
          isRequired={field.required}
          value={value ? new Date(value) : undefined}
          onSelectDate={(date) => handleChange(date?.toISOString())}
          placeholder={field.placeholder || "Select a date"}
          disabled={readOnly}
        />
      );

    case 'person':
      return (
        <div>
          <label>{field.label}{field.required && ' *'}</label>
          {field.description && <div style={{ fontSize: '12px', color: '#605e5c', marginBottom: '8px' }}>{field.description}</div>}
          <PeoplePicker
            context={context}
            personSelectionLimit={field.multiSelect ? 10 : 1}
            showtooltip={true}
            required={field.required}
            disabled={readOnly}
            onChange={(items) => handleChange(items)}
            defaultSelectedUsers={value}
            principalTypes={[PrincipalType.User]}
            resolveDelay={300}
          />
          {error && <span style={{ color: '#a4262c', fontSize: '12px' }}>{error}</span>}
        </div>
      );

    case 'richtext':
      return (
        <Stack tokens={{ childrenGap: 8 }}>
          <label>{field.label}{field.required && ' *'}</label>
          {field.description && <div style={{ fontSize: '12px', color: '#605e5c' }}>{field.description}</div>}
          
          <RichText
            value={value || ''}
            onChange={(newValue: string) => {
              handleChange(newValue);
              return newValue;
            }}
            isEditMode={!readOnly}
            placeholder="Enter rich text content..."
          />
          
          {error && <span style={{ color: '#a4262c', fontSize: '12px' }}>{error}</span>}
        </Stack>
      );

    default:
      return (
        <TextField
          label={field.label}
          required={field.required}
          value={value || ''}
          onChange={(_, newValue) => handleChange(newValue)}
          disabled={readOnly}
          errorMessage={error}
        />
      );
  }
};
