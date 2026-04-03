import * as React from 'react';
import { IFormField, IFormPanel, IFormTab } from '../Types/IGenericForm';
import { IGenericFormViewerProps } from './IGenericFormViewerProps';
import { FormParserService } from '../../../../services/FormParserService';
import { FieldRenderer } from '../FieldRenderer/FieldRenderer';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { PrimaryButton, DefaultButton } from '@fluentui/react/lib/Button';
import { Stack } from '@fluentui/react/lib/Stack';
import { Text } from '@fluentui/react/lib/Text';
import { Separator } from '@fluentui/react/lib/Separator';
import { Spinner, SpinnerSize } from '@fluentui/react/lib/Spinner';
import { Pivot, PivotItem } from '@fluentui/react/lib/Pivot';
import styles from './GenericFormViewer.module.scss';
import { useFormState } from './hooks/useFormState';
import { useFieldHandlers } from './hooks/useFieldHandlers';
import { initializeFormData, mergeFormDataWithSharePointData } from '../Utils/FormUtils';
import SmartListView from '../SmartListView/SmartListView';

export default function GenericFormViewer(props: IGenericFormViewerProps): JSX.Element {

const [state, updateState] = useFormState();
const { handleFieldChange, validateCurrentPage } = useFieldHandlers(state, updateState);

React.useEffect(() => {
  loadForm();
}, [props.formJson, props.itemId, props.sourceList]);

const loadForm = async (): Promise<void> => {
  try {
    if (!props.formJson) {
      updateState({ loading: false, error: "No form definition provided" });
      return;
    }

    updateState({ isLoading: true, loadError: undefined });

    const formDefinition = FormParserService.parseFormDefinition(props.formJson);
    
    // Initialize form data with default values
    let formData = initializeFormData(formDefinition);

    // If itemId and sourceList are provided, fetch and merge SharePoint data
    if (props.itemId && props.sourceList) {
      try {
        console.log(`Loading item ${props.itemId} from list '${props.sourceList}'`);
        
        const itemData = await FormParserService.fetchItemById(
          props.sourceList,
          props.itemId
        );

        console.log('Fetched item ', itemData);

        // Merge SharePoint data with form data
        formData = mergeFormDataWithSharePointData(formDefinition, formData, itemData);
        console.log('Final merged form ', formData);

      } catch (loadError) {
        console.error('Error loading item ', loadError);
        updateState({
          formDefinition,
          formData,
          loading: false,
          isLoading: false,
          loadError: `Failed to load item  ${loadError.message}`,
          error: null
        });
        return;
      }
    }

    updateState({
      formDefinition,
      formData,
      loading: false,
      isLoading: false,
      loadError: undefined,
      error: null
    });
  } catch (error) {
    updateState({
      loading: false,
      isLoading: false,
      error: error.message
    });
  }
};

const handleNext = (): void => {
  if (validateCurrentPage()) {
    updateState({
      currentPage: state.currentPage + 1
    });
  }
};

const handlePrevious = (): void => {
  updateState({
    currentPage: Math.max(0, state.currentPage - 1)
  });
};

const handleSubmit = async (): Promise<void> => {
  if (!validateCurrentPage()) {
    return;
  }

  try {
    updateState({ loading: true });
    
    console.log('Form data at submit time:', state.formData);

    if (props.onSubmit) {
      await props.onSubmit(state.formData);
    }

    updateState({
      submitted: true,
      loading: false
    });

    // Reset form after showing success message
    setTimeout(() => {
      updateState({
        submitted: false,
        currentPage: 0,
        validationErrors: {}
      });
      
      // Reload form data after SharePoint update
      setTimeout(() => {
        console.log('Reloading form data after SharePoint update...');
        loadForm();
      }, 1000);
    }, 2500);
  } catch (error) {
    updateState({
      loading: false,
      error: "Failed to submit form: " + error.message
    });
  }
};

const renderField = (field: IFormField): JSX.Element => {
  return (
    <div key={field.id} className={styles.fieldContainer}>
      <FieldRenderer
        field={field}
        value={state.formData[field.id]}
        onChange={handleFieldChange}
        readOnly={props.readOnly}
        error={state.validationErrors[field.id]}
        context={props.context}
      />
    </div>
  );
};

const renderSection = (section: any): JSX.Element => {
  const columnStyle: React.CSSProperties = {
    display: 'grid',
    gridTemplateColumns: `repeat(${section.columns || 1}, 1fr)`,
    gap: '15px'
  };

  return (
    <div key={section.id} className={styles.section}>
      {section.title && (
        <Text variant="large" block className={styles.sectionTitle}>
          {section.title}
        </Text>
      )}
      <div style={columnStyle}>
        {section.fields.map((field: IFormField) => renderField(field))}
      </div>
    </div>
  );
};

const renderPanel = (panel: IFormPanel): JSX.Element => {
  return (
    <div className={styles.panel}>
      {panel.title && (
        <Text variant="large" block className={styles.panelTitle}>
          {panel.title}
        </Text>
      )}
      {panel.sections.map(section => renderSection(section))}
    </div>
  );
};

const renderTabs = (tabs: IFormTab[]): JSX.Element => {
  const { context } = props;

  return (
    <div className={styles.panel}>
      <Pivot>
        {tabs.map((tab) => (
          <PivotItem
            key={tab.id}
            headerText={tab.title}
          >
            <div>
              {tab.sections.map((section) => renderSection(section))}

              {tab.title == "Versements" && context ? (
                <>
                  <SmartListView listName='ASP' context={context} />
                </>
              ) : ( <div />)}
            </div>
          </PivotItem>
        ))}
      </Pivot>
    </div>
  );
};

const renderPage = (): JSX.Element => {
  const { formDefinition, currentPage } = state;
  //const { context } = props;
  if (!formDefinition) return <></>;

  const page = formDefinition.pages[currentPage];
  const isLastPage = currentPage === formDefinition.pages.length - 1;

  return (
    <div className={styles.page}>
      { formDefinition.pages.length > 1 ? (
          <div className={styles.pageContent}>
            <Text variant="xLarge" block className={styles.pageTitle}>
              {page.title}
            </Text>

            {page.sections.map((section) => renderSection(section))}
          </div>) : (
          <>
            {page.sections.map((section) => renderSection(section))}
          </>
        )
      }

      {/* <Separator />
      {context ? (
        <>
        <div>Should display...</div>
        <SmartListView listName='ASP' context={context} />
        </>
      ) : (
        <div>Loading context...</div>
      )}
      <Separator /> */}

      {page.tabs && renderTabs(page.tabs)}
      {!page.tabs && page.panel && renderPanel(page.panel)}

      <Separator />
      <Stack horizontal tokens={{ childrenGap: 10 }} horizontalAlign="space-between">
        <Stack.Item>
          {currentPage > 0 && (
            <DefaultButton
              text="Previous"
              onClick={handlePrevious}
              disabled={props.readOnly}
            />
          )}
        </Stack.Item>
        
        <Stack.Item>
          {!isLastPage ? (
            <PrimaryButton
              text="Next"
              onClick={handleNext}
              disabled={props.readOnly}
            />
          ) : (
            props.showSubmit && (
              <PrimaryButton
                text="Submit"
                onClick={handleSubmit}
                disabled={props.readOnly}
              />
            )
          )}
        </Stack.Item>
      </Stack>
    </div>
  );
};

const { loading, error, loadError, isLoading, formDefinition, submitted } = state;

if (loading || isLoading) {
  return (
    <div className={styles.genericFormViewer}>
      <Spinner size={SpinnerSize.large} label={isLoading ? "Loading item data..." : "Loading form..."} />
    </div>
  );
}

if (error) {
  return (
    <div className={styles.genericFormViewer}>
      <MessageBar messageBarType={MessageBarType.error}>
        {error}
      </MessageBar>
    </div>
  );
}

if (loadError) {
  return (
    <div className={styles.genericFormViewer}>
      <MessageBar messageBarType={MessageBarType.error}>
        {loadError}
      </MessageBar>
    </div>
  );
}

if (submitted) {
  return (
    <div className={styles.genericFormViewer}>
      <MessageBar messageBarType={MessageBarType.success}>
        Form submitted successfully!
      </MessageBar>
    </div>
  );
}

if (!formDefinition) {
  return (
    <div className={styles.genericFormViewer}>
      <MessageBar messageBarType={MessageBarType.warning}>
        Please configure the form JSON in the web part properties.
      </MessageBar>
    </div>
  );
}

return (
  <div className={styles.genericFormViewer}>   
    <Stack tokens={{ childrenGap: 20 }}>
    {formDefinition.pages.length > 1 && (
      <Stack.Item>
        <Text variant="xxLarge" block className={styles.formTitle}>
          {formDefinition.title}
        </Text>
        {formDefinition.description && (
          <Text variant="medium" block className={styles.formDescription}>
            {formDefinition.description}
          </Text>
        )}
      </Stack.Item>
      )}

      {formDefinition.pages.length > 1 && (
        <Stack.Item>
          <Text variant="medium">
            Page {state.currentPage + 1} of {formDefinition.pages.length}
          </Text>
        </Stack.Item>
      )}

      <Stack.Item>
        {renderPage()}
      </Stack.Item>
    </Stack>
  </div>
);
}
