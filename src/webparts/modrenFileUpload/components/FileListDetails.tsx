import *  as React from 'react';
import { useState, useMemo } from 'react';

import { DetailsList, IColumn, Dropdown, IDropdownOption, DropdownMenuItemType, ComboBox, PrimaryButton, DefaultButton, Toggle, DatePicker, TextField, SelectionMode, Selection, IconButton, Panel, PanelType, DirectionalHint, IDetailsRowProps, DetailsRow, IComboBoxOption, IComboBox } from '@fluentui/react';
import {
  TagPicker,
  ITag,
} from '@fluentui/react/lib/Pickers';
import type { IFileListDetails } from './IFileListDetails';

const FileListDetails: React.FC<IFileListDetails> = ({ uploadItems, propertyItems, folderSiteItems, sp, loadListItems, onSelectionChange, onRenameClick, fullSiteUrl }) => {
  const [isPanelOpen, setIsPanelOpen] = useState(false);
  const [selectedItem, setSelectedItem] = useState<any>(null);
  const [projectName, setProjectName] = useState('');
  const [projectStatus, setProjectStatus] = useState<string | undefined>(undefined);
  const [projectDate, setProjectDate] = useState<Date | undefined>(undefined);

  const [isSiteSelectionEnabled, setIsSiteSelectionEnabled] = useState(false);
  const [selectedSite, setSelectedSite] = useState<string | undefined>(undefined);
  const [selectedFolders, setSelectedFolders] = useState<ITag[]>([]);
  const [documentTypes, setDocumentTypes] = useState<{ [key: number]: string }>({});//empty object


  const selection = useMemo(
    () =>
      new Selection({
        onSelectionChanged: () => {
          const selectedItems = selection.getSelection() as any[];
          const ids = selectedItems.map(i => i.Id);
          onSelectionChange(ids); //  notify parent
        }
      }),
    []
  );

  const onStatusChange = (
    _e: React.FormEvent<IComboBox>,
    option?: IComboBoxOption,
    _index?: number,
    value?: string
  ) => {

    // When user types or clears using backspace
    if (!option) {
      setProjectStatus(value?.trim() || undefined);
      return;
    }

    // When user selects from dropdown
    setProjectStatus(option.key as string);
  };

  const isSaveEnabled = !!projectName?.trim() || !!projectStatus?.trim() || !!projectDate || selectedFolders?.length > 0;


  const siteOptions: IDropdownOption[] = Array.from(
    new Set(folderSiteItems.map((item: any) => item.field_1))
  ).map((site: string) => ({
    key: site,
    text: site
  }));

  const folderTags: ITag[] = selectedSite
    ? folderSiteItems
      .filter((item: any) => item.field_1 === selectedSite)
      .map((item: any) => ({
        key: item.Title,   // unique id
        name: item.Title.replace('Property-', '')   // display text
      }))
    : [];

  const onFilterFolders = (filterText: string, selectedItems?: ITag[]): ITag[] => {
    const filtered = folderTags.filter(tag =>
      tag.name.toLowerCase().includes(filterText.toLowerCase())
    );

    return filtered.filter(
      tag => !selectedFolders.some(selected => selected.key === tag.key)
    );
  };
  const updateDocumentTypeAndCategory = async (
    itemId: number,
    selectedType: string,
    selectedCategory: string
  ): Promise<void> => {
    try {

 
      const matchedItem = propertyItems.find(
        (p: any) => p.field_2 === selectedType   // field_2 = Document Type Label
      );

      const documentTypeGuid = matchedItem?.field_3; // field_3 = Term GUID

      if (!documentTypeGuid) {
        console.warn("DocumentType GUID not found for:", selectedType);
        return;
      }

      await sp.web.lists
        .getByTitle('ModrenFileUploadLibrary')
        .items
        .getById(itemId)
        .update({
          documenttypes: selectedType,
          documentcategory: selectedCategory,
          documenttypeguid: `${selectedType}|${documentTypeGuid}`
        });

      setDocumentTypes(prev => ({
        ...prev,
        [itemId]: selectedType
      }));

      //  await loadListItems();

    } catch (error) {
      console.error('Error saving Document Type & Category', error);
    }
  };

  //save metadata function

  const onSaveMetadata = async (): Promise<void> => {
    if (!selectedItem) return;

    try {
      const folderNameValue = selectedFolders.map(f => f.name).join(',');
      const updatePayload: any = {
        Name1: projectName || null,
        ProjectStatus: projectStatus || null,
        DueDate: projectDate || null,
        SiteSelectionEnabled: isSiteSelectionEnabled
      };

      if (isSiteSelectionEnabled) {
        updatePayload.Sitename = selectedSite || null;
        updatePayload.foldername = folderNameValue || null;
        updatePayload.subsiteurl = fullSiteUrl + '/' + selectedSite || null;

      }

      await sp.web.lists
        .getByTitle('ModrenFileUploadLibrary')
        .items
        .getById(selectedItem.Id)
        .update(updatePayload);

      await loadListItems();

      setIsPanelOpen(false);
      resetPanelState();

    } catch (error) {
      console.error('Error saving metadata:', error);
    }
  };



  //reset pannel state
  const resetPanelState = () => {
    setSelectedItem(null);
    setProjectName('');
    setProjectStatus(undefined);
    setProjectDate(undefined);
    setIsSiteSelectionEnabled(false);
    setSelectedSite(undefined);
    setSelectedFolders([]);
  };


  //DetailsList columns
  const columns: IColumn[] = [
    { key: 'col1', name: 'Title', fieldName: 'filename', minWidth: 80, maxWidth: 200, isResizable: true },
    {
      key: 'col2', name: 'FolderName', minWidth: 80, maxWidth: 100, isResizable: true,
      onRender: (item: any) => {
        if (item.foldername !== 'duplicatefile') {
          return item.foldername;
        }

        return (
          <>

            {item.foldername}
            <IconButton
              iconProps={{ iconName: 'Edit' }}
              onClick={() => onRenameClick(item)}
            />
          </>
        );
      }
    },
    {
      key: 'col3',
      name: 'DocumentTypes',
      minWidth: 80,
      maxWidth: 200,
      isResizable: true,
      onRender: (item) => {
        if (!propertyItems || propertyItems.length === 0) {
          return "Loading...";
        }

        // Build grouped options
        const groupedOptions: IDropdownOption[] = [];

        let currentCategory = "";
        propertyItems.forEach((p: any) => {
          const category = p.field_1;
          // Document Category
          const typeLabel = p.field_2;    // Document Type label
          // const termGuid = p.DocumetTypeGuid;      // Term GUID
          if (category !== currentCategory) {
            // Add a header when category changes
            groupedOptions.push({
              key: category,
              text: category,
              itemType: DropdownMenuItemType.Header
            });
            currentCategory = category;
          }

          // Add child types
          groupedOptions.push({
            key: typeLabel,     // ✅ SAME as backend value
            text: typeLabel,
            data: {
              category: category   // ✅ object
            }
          });

        });

        return (
          <Dropdown
            placeholder="Select Document Type"
            options={groupedOptions}
            selectedKey={documentTypes[item.Id] ?? item.documenttypes} //  show saved value
            disabled={item.foldername === 'duplicatefile'}   // THIS LINE
            styles={{
              root: { width: 200 }
            }}
            calloutProps={{
              calloutMaxHeight: 200, //dropdownoption max height
              calloutWidth: 200 //dropdownoption width
            }}
            onChange={(_, option) => {
              if (!option || option.itemType === DropdownMenuItemType.Header) return;
              const selectedType = option.text as string;               // ✅ string
              const selectedCategory = option.data.category as string;
                console.log("Selected Type:", selectedType);
  console.log("Selected Category:", selectedCategory);
              updateDocumentTypeAndCategory(item.Id, selectedType, selectedCategory);
            }}
          />
        );
      }
    },
    {
      key: 'col4',
      name: 'MetaData',
      minWidth: 20,
      onRender: (item) => {

        const hasMetadata =
          !!item.Name1 ||
          !!item.ProjectStatus ||
          !!item.DueDate;

        return (
          <IconButton
            iconProps={{
              iconName: hasMetadata ? 'Edit' : 'Tag'
            }}
            title={hasMetadata ? 'Edit Metadata' : 'Add Metadata'}
            ariaLabel={hasMetadata ? 'Edit Metadata' : 'Add Metadata'}
            onClick={() => {
              setSelectedItem(item);
              console.log('click', item);

              setProjectName(item.Name1 || '');
              setProjectStatus(item.ProjectStatus || undefined);
              setProjectDate(item.DueDate && !isNaN(Date.parse(item.DueDate))
                ? new Date(item.DueDate)
                : undefined);
              setIsPanelOpen(true);
            }}
          />
        );
      }
    }
  ];
  //custom row style
  const onRenderRow = (props?: IDetailsRowProps) => {
    if (!props) return null;

    return (
      <DetailsRow
        {...props}
        styles={{
          root: {
            fontWeight: 600,   //  Bold row text
            color: '#323130',
          }

        }}
      />
    );
  };

  //pannel footer content
  const onRenderFooterContent = () => (
    <div
      style={{
        display: 'flex',
        justifyContent: 'flex-end',
        gap: 8,
        paddingTop: 12,
        borderTop: '1px solid #edebe9'
      }}
    >


      <PrimaryButton
        text="Save"
        disabled={!isSaveEnabled}

        onClick={() => onSaveMetadata()} // ✅ function executed
      />

      <DefaultButton
        text="Cancel"
        onClick={() => {
          setIsPanelOpen(false);
          resetPanelState();   // ✅ same reset

        }}
      />
    </div>


  );

  return (
    <>
      <DetailsList
        items={uploadItems}
        columns={columns}
        selection={selection}
        selectionMode={SelectionMode.multiple}//single,none,mutiple 
        onRenderRow={onRenderRow}
        styles={{

          headerWrapper: {

            selectors: {
              '.ms-DetailsHeader': {
                paddingTop: 0,
              }
            }
          }

        }}

      />

      <Panel
        isOpen={isPanelOpen}
        onDismiss={() => {
          setIsPanelOpen(false)
          resetPanelState();
        }}
        isLightDismiss={true}
        headerText="Add Metadata"
        type={PanelType.custom}
        customWidth="400px"
        onRenderFooterContent={onRenderFooterContent}
        isFooterAtBottom={true}
      >

        {selectedItem && (
          <>
            <p><b>File:</b> {selectedItem.FileLeafRef}</p>

            <TextField
              label="Project Name"
              placeholder="Enter project name"
              value={projectName}
              onChange={(_, value) => setProjectName(value || '')}
            />
            <ComboBox
              key={projectStatus ?? 'empty'}
              label="Status"
              placeholder="Select or type status"
              allowFreeform
              autoComplete="on"
              selectedKey={projectStatus}
              options={[
                { key: 'approved', text: 'Approved' },
                { key: 'rejected', text: 'Rejected' },
                { key: 'pending', text: 'Pending' }
              ]}
              onChange={onStatusChange}

            />
            <DatePicker
              label="Project Date"
              firstWeekOfYear={1}
              showMonthPickerAsOverlay={true}
              placeholder="Select a date..."
              value={projectDate}
              allowTextInput={true}   //  allows user typing
              onSelectDate={(date) => {
                setProjectDate(date ?? undefined);
              }}
            />
            <Toggle
              label="Enable Site Selection"
              checked={isSiteSelectionEnabled}
              onChange={(_, checked) => {
                const enabled = !!checked;
                setIsSiteSelectionEnabled(enabled);
                if (!enabled) {
                  setSelectedSite(undefined);
                  setSelectedFolders([]);
                }
              }} onText="Enabled"
              offText="Disabled"
              inlineLabel
              styles={{ root: { marginBottom: 10 } }}
            />
            {isSiteSelectionEnabled && (
              <Dropdown
                label="Site"
                placeholder="Select site"
                options={siteOptions}
                styles={{ dropdown: { width: '100%' } }}
                calloutProps={{
                  directionalHint: DirectionalHint.bottomLeftEdge,
                  directionalHintFixed: true,
                  calloutMaxHeight: 300,
                  doNotLayer: false
                }}
                onChange={(_, option) => {
                  setSelectedSite(option?.key as string);
                  setSelectedFolders([]); // reset folder
                }}
              />
            )}
            {selectedSite && (

              <TagPicker
                onResolveSuggestions={onFilterFolders}
                getTextFromItem={(item) => item.name}
                pickerSuggestionsProps={{
                  suggestionsHeaderText: 'Available folders',
                  noResultsFoundText: 'No folders found',
                }}
                selectedItems={selectedFolders}
                onChange={(items) => setSelectedFolders(items || [])}
                inputProps={{
                  placeholder: 'SelectPropertycode',
                }}
                pickerCalloutProps={{
                  styles: {
                    root: {
                      width: 350,        // ✅ increase dropdown width
                      maxWidth: 350
                    }
                  }
                }}
                styles={{
                  root: { marginTop: 12 },
                  itemsWrapper: {
                    maxHeight: 60,
                    overflowY: 'auto'
                  }
                }}
              />
            )}
          </>
        )}
      </Panel>
    </>

  );
};

export default FileListDetails;
