import * as React from 'react';
import { useState, useEffect, useRef } from 'react';
import { spfi } from "@pnp/sp";
import { SPFx } from "@pnp/sp/presets/all";
import "@pnp/sp/files";
import "@pnp/sp/folders";
import type { IModrenFileUploadProps } from './IModrenFileUploadProps';
import FileListDetails from './FileListDetails';
import { Stack, PrimaryButton, ProgressIndicator, Dialog, TextField, DialogFooter, DefaultButton } from '@fluentui/react';
import OpenAI from "openai";

//functional component  ModrenFileUpload
const ModrenFileUpload: React.FC<IModrenFileUploadProps> = (props) => {

  //Injects SPFx context,authentication automatically current site,current user
  const sp = spfi().using(SPFx(props.webcontext));

  // SP List Stored items states
  const [uploadItems, setUploadItems] = useState<any[]>([]); //uploaded files and their details
  const [propertyItems, setPropertyItems] = useState<any[]>([]);//document category and types
  const [folderSiteItems, setFolderSiteItems] = useState<any[]>([]);//folder code and site url 
  //upload progressBar state and label
  const [uploadProgress, setUploadProgress] = useState<number | undefined>();
  const [progressLabel, setProgressLabel] = useState<string>("");
  //selected items state
  const [selectedItemIds, setSelectedItemIds] = useState<number[]>([]);
  //drag and drop state
  const [isDragging, setIsDragging] = useState(false);
  //rename dialog state
  const [showRenameDialog, setShowRenameDialog] = useState(false);
  const [renameItem, setRenameItem] = useState<any | null>(null);
  const [newFileName, setNewFileName] = useState<string>('');

  //full site url
  const fullSiteUrl = props.webcontext.pageContext.site.absoluteUrl

  const fileInputRef = useRef<HTMLInputElement>(null);

  interface ISiteInfo {
    folderCode: string;
    siteName: string | null;
  }

  //replacement of componentDidMount Runs automatically ONCE
  useEffect(() => {
    loadListItems();
    loadPropertyList();
    loadFolderSiteItems();

  }, []); // Empty dependency array ensures this runs only once on mount

  const handleRenameClick = (item: any) => {
    const fileNameWithoutExtension = item.filename.replace(/\.[^/.]+$/, "");
    setRenameItem(item);
    setNewFileName(fileNameWithoutExtension); // name without extension
    setShowRenameDialog(true);

  };


  const handleRenameSave = async () => {
    if (!renameItem || !newFileName.trim()) return;

    //  Build final file name (keep extension)
    const oldName = renameItem.filename;
    const extIndex = oldName.lastIndexOf('.');
    const extension = extIndex > -1 ? oldName.substring(extIndex) : '';
    const finalFileName = `${newFileName.trim()}${extension}`;
    const folderCode = oldName.includes('-') ? oldName.split('-')[0] : '';
    const libraryUrl =
      `${props.webcontext.pageContext.web.serverRelativeUrl}/ModrenFileUploadLibrary`;
    const filePath = `${libraryUrl}/${finalFileName}`;
    const alreadyUploaded = await isFileExistsInLibrary(filePath);
    if (alreadyUploaded) {
      alert(`File "${finalFileName}" is already uploaded.`);
      return;
    }
    //  Check if file with final name already exists in target library
    let siteInfo: ISiteInfo = {
      folderCode: '',
      siteName: null,
    };
    if (folderCode.length > 0) {
      siteInfo = await getSiteByFolderCode(folderCode);
    }
    let fileExists = false;
    if (siteInfo.siteName) {
      const spSubsite = spfi(siteInfo.siteName).using(SPFx(props.webcontext));
      //  Build folder path
      const webInfo = await spSubsite.web.select("ServerRelativeUrl")();
      const folderPath = `${webInfo.ServerRelativeUrl}/Documents/${siteInfo.folderCode}`;
      const filePath = `${folderPath}/${finalFileName}`;
      fileExists = await isFileExistsInLibrary(filePath);
    }
    if (fileExists) {
      alert(`File "${finalFileName}" already exists in the target library.`);
      return;
    }
    await sp.web.lists.getByTitle("ModrenFileUploadLibrary")
      .items.getById(renameItem.Id)
      .update({
        filename: finalFileName,
        foldername: folderCode
      });

    alert("Filename updated successfully.");

    setShowRenameDialog(false);
    setRenameItem(null);
    setNewFileName('');

    // Refresh list items
    await loadListItems();

  }

  const handleDragEnter = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(true);
  };

  const handleDragOver = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(true);
  };

  const handleDragLeave = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(false);
  };

  const handleDrop = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(false);

    if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
      handleFileChange({
        target: { files: e.dataTransfer.files }
      } as any);

      e.dataTransfer.clearData();
    }
  };

  const loadPropertyList = async () => {
    try {
      const Listitems = await sp.web.lists.getByTitle("TermStoreDocumetTypeList")
        .items.select("field_1", "field_2", "field_3").top(5000)();//field_1:Document Category,field_2:Document Types
      setPropertyItems(Listitems);
    } catch (err) {
      console.error("Error fetching property list items:", err);
    }

  };

  const loadListItems = async () => {

    try {
      const Listdata = await sp.web.lists
        .getByTitle("ModrenFileUploadLibrary")
        .items
        .select("Id", "FileLeafRef", "filename", "foldername", "documenttypes", "Name1", "ProjectStatus", "DueDate", "SiteSelectionEnabled", "Sitename", "documentcategory", "status", "documenttypeguid", "aidocumentcategory", "aidocumenttype").filter("status eq 'Pending'").top(5000)();

      setUploadItems(Listdata);
    } catch (err) {
      console.error("Error fetching list items:", err);
    }

  };
  const loadFolderSiteItems = async () => {
    const items = await sp.web.lists
      .getByTitle('foldernameandsiteurl')
      .items
      .select('Title', 'field_1').top(5000)();
    console.log(items.length);
    setFolderSiteItems(items);
  };

  const getSiteByFolderCode = async (folderCode: string) => {
    const Propertycode = `Property-${folderCode}`;

    const res = await sp.web.lists
      .getByTitle('foldernameandsiteurl')
      .items
      .filter(`Title eq '${Propertycode}'`)
      .select('Title', 'field_1')//field_1 contains SiteName 
      .top(1)();

    if (res.length === 0) {
      return { folderCode: "", siteName: null };
    }
    const sitename = res[0].field_1;
    const foldername = res[0].Title;
    return {
      folderCode: foldername,
      siteName: sitename
    };
  };

  const buildCatalogFromPropertyItems = (
    items: any[]
  ): Record<string, string[]> => {
    const catalog: Record<string, string[]> = {};

    items.forEach(p => {
      if (!p.field_1 || !p.field_2) return;

      if (!catalog[p.field_1]) {
        catalog[p.field_1] = [];
      }

      if (!catalog[p.field_1].includes(p.field_2)) {
        catalog[p.field_1].push(p.field_2);
      }
    });

    return catalog;
  };


  const classifyWithAI = async (
    fileText: string,
    catalogText: string
  ): Promise<{ category: string; document_type: string }> => {

    const client = new OpenAI({
      apiKey: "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",
      baseURL: "https://openrouter.ai/api/v1",
      dangerouslyAllowBrowser: true
    });

    const response = await client.responses.create({
      model: "gpt-4.1-mini",
      max_output_tokens: 150,
      input: `
You must select exactly ONE category and ONE document type.

Predefined catalog:
${catalogText}

File content:
"""${fileText}"""

Return ONLY JSON:
{
  "category": "<exact>",
  "document_type": "<exact>"
}
`
    });

    const raw = response.output_text?.trim();
    if (!raw) throw new Error("Empty AI response");

    return JSON.parse(
      raw.replace(/^```json/i, '').replace(/```$/, '').trim()
    );
  };

  const getRandomizedFileName = (fileName: string): string => {
    const extIndex = fileName.lastIndexOf('.');
    const baseName = extIndex > -1 ? fileName.substring(0, extIndex) : fileName;
    const extension = extIndex > -1 ? fileName.substring(extIndex) : '';

    const random = Math.floor(1000 + Math.random() * 9000); // 4-digit random
    return `${baseName}_${random}${extension}`;
  };
  const isFileExistsInLibrary = async (
    fileServerRelativeUrl: string
  ): Promise<boolean> => {

    console.log(`Checking existence for file: ${fileServerRelativeUrl}`);
    let exists = false;

    try {
      const result = await sp.web
        .getFileByServerRelativePath(fileServerRelativeUrl)
        .select("Exists")();

      exists = result.Exists;
    } catch {
      // intentionally empty
    }

    return exists;
  };


  const catalog = buildCatalogFromPropertyItems(propertyItems);

  const catalogText = Object.entries(catalog)
    .map(([cat, types]) =>
      `Category: ${cat}\n${types.map(t => `- ${t}`).join("\n")}`
    )
    .join("\n\n");


  const handleFileChange = async (event: React.ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(event.target.files as FileList);
    if (files.length === 0) return;
    const libraryUrl =
      `${props.webcontext.pageContext.web.serverRelativeUrl}/ModrenFileUploadLibrary`;


    for (let i = 0; i < files.length; i++) {
      const file = files[i];


      const originalFileName = file.name;
      let uploadFileName = file.name;
      const filePath = `${libraryUrl}/${originalFileName}`;
      let alreadyExists = false;

      alreadyExists = await isFileExistsInLibrary(filePath);

      if (alreadyExists) {
        uploadFileName = getRandomizedFileName(file.name);

        // setUploadProgress(undefined);
        // setProgressLabel("");
        // continue;
      }

      const folderCode = originalFileName.includes('-') ? originalFileName.split('-')[0] : '';

      let siteInfo: ISiteInfo = {
        folderCode: '',
        siteName: null,
      };
      if (folderCode.length > 0) {
        siteInfo = await getSiteByFolderCode(folderCode);
      }
      console.log('siteInfo', siteInfo);
      let updatedFolderName = '';
      let fileExists = false;
      if (siteInfo.siteName) {
        const spSubsite = spfi(siteInfo.siteName).using(SPFx(props.webcontext));
        // 3. Build folder path
        const webInfo = await spSubsite.web.select("ServerRelativeUrl")();
        const folderPath = `${webInfo.ServerRelativeUrl}/Documents/${siteInfo.folderCode}`;
        const filePath = `${folderPath}/${originalFileName}`;
        fileExists = await isFileExistsInLibrary(filePath);
        updatedFolderName = siteInfo.folderCode;
      }
      setUploadProgress(0);
      setProgressLabel(
        `Uploading ${i + 1} of ${files.length}: ${file.name} … 0%`
      );
      await sp.web
        .getFolderByServerRelativePath(libraryUrl)
        .files.addChunked(
          uploadFileName,
          file,
          {
            chunkSize: 10485760, // 10 MB
            Overwrite: false,
            progress: (data: { offset: number }) => {
              const percent = data.offset / file.size; //  0–1
              const percentDisplay = Math.round(percent * 90);

              setUploadProgress(percent);
              setProgressLabel(
                `Uploading ${i + 1} of ${files.length}: ${file.name} … ${percentDisplay}%`
              );
            }
          }
        );

      const fileUrl = `${libraryUrl}/${uploadFileName}`;
      const uploadedFile = sp.web.getFileByServerRelativePath(fileUrl);
      const item = await uploadedFile.getItem();

      if (fileExists || alreadyExists) {
        updatedFolderName = "duplicatefile";
      }
      const subsitesurl = `${fullSiteUrl}${'/'}${siteInfo.siteName}`

      const fileText = await file.text();
      const MAX_CHARS = 1000;

      const trimmedText = fileText.substring(0, MAX_CHARS);

      console.log('trimmedText', trimmedText.length);

      // Call AIs
      const aiResult = await classifyWithAI(trimmedText, catalogText);

      // 4Validate against propertyItems
      const matched = propertyItems.find(
        p =>
          p.field_1 === aiResult.category &&
          p.field_2 === aiResult.document_type
      );

      if (!matched) {
        throw new Error("AI returned invalid document type");
      }

      await item.update({
        filename: originalFileName,
        foldername: updatedFolderName,
        Sitename: siteInfo.siteName,
        subsiteurl: subsitesurl,
        aidocumenttype: aiResult.document_type,
        aidocumentcategory: aiResult.category
      });

      // Refresh library items AFTER upload completes

      await loadListItems();

    }


    setUploadProgress(undefined); // hide bar
    setProgressLabel(""); 

    if (fileInputRef.current) {
      fileInputRef.current.value = "";
    }
  };

  const handleDelete = async (): Promise<void> => {
    if (selectedItemIds.length === 0) return;
    const confirmDelete = window.confirm(
      `Are you sure you want to delete ${selectedItemIds.length} file?`
    );

    if (!confirmDelete) return;

    try {
      for (const id of selectedItemIds) {
        console.log(`Deleting item with ID: ${id}`);
        await sp.web.lists
          .getByTitle("ModrenFileUploadLibrary")
          .items
          .getById(id)
          .delete();
      }

      // Refresh list after delete
      await loadListItems();

      // Clear selection state
      setSelectedItemIds([]);

    } catch (error) {
      console.error("Error deleting items:", error);
    }
  };

  const handleSubmit = async (): Promise<void> => {
    if (selectedItemIds.length === 0) return;

    //  Get selected items data from current state
    const selectedItems = uploadItems.filter(item =>
      selectedItemIds.includes(item.Id)
    );

    //  VALIDATION
    const invalidItems = selectedItems.filter(item =>
      !item.filename ||
      !item.foldername ||
      !item.documenttypes
    );

    if (invalidItems.length > 0) {
      alert(
        "Submission blocked Please ensure Folder Name, Document Type are filled for all selected files."
      );
      return;
    }

    try {
      let isAnySubmitted = false;
      // UPDATE STATUS
      for (const item of selectedItems) {
        await sp.web.lists
          .getByTitle("ModrenFileUploadLibrary")
          .items
          .getById(item.Id)
          .update({
            status: "Submitted"
          });
        isAnySubmitted = true; //  success

      }
      if (isAnySubmitted) {
        await sp.web.lists
          .getByTitle("EuropeFileTrackingList")
          .items
          .add({
            Title: props.userDisplayName,
            workflowID: selectedItems.map(item => item.Id).join(", "),
          });

      }
      //  Refresh list
      await loadListItems();

      // Clear selection
      setSelectedItemIds([]);

      alert("Files submitted successfully.");

    } catch (error) {
      console.error("Submit failed:", error);
    }
  };


  return (
    <div style={{
      position: 'relative',
      border: '1px dashed #0078d4',
      padding: 10,
      backgroundColor: '#f9f9f9',
      borderRadius: 6
    }}
      onDragEnter={handleDragEnter}
      onDragOver={handleDragOver}
      onDragLeave={handleDragLeave}
      onDrop={handleDrop}
    >
      <input
        type="file"
        multiple
        ref={fileInputRef}
        onChange={handleFileChange}
        style={{ display: "none" }}
      />
      {showRenameDialog && renameItem && (
        <Dialog
          hidden={!showRenameDialog}
          dialogContentProps={{
            title: 'Rename File',
            subText: `Current file name: ${renameItem.filename}`
          }}
          onDismiss={() => setShowRenameDialog(false)}
        >
          <TextField
            label="New file name"
            value={newFileName}
            onChange={(_, value) => setNewFileName(value || '')}
          />

          <DialogFooter>
            <PrimaryButton
              text="Save"
              onClick={handleRenameSave}
            // onClick={() => {

            //   setShowRenameDialog(false);
            // }}
            />
            <DefaultButton
              text="Cancel"
              onClick={() => setShowRenameDialog(false)}
            />
          </DialogFooter>
        </Dialog>
      )}
      <Stack
        horizontal
        horizontalAlign="space-between"
        verticalAlign="center"
        styles={{ root: { marginBottom: 10 } }}
      >

        <PrimaryButton
          text="Upload File"
          iconProps={{ iconName: "Upload" }}
          onClick={() => fileInputRef.current?.click()}
        />

        <Stack horizontal tokens={{ childrenGap: 10 }}>
          <PrimaryButton text="Submit" disabled={selectedItemIds.length === 0} onClick={handleSubmit} />
          <PrimaryButton text="Delete" disabled={selectedItemIds.length === 0} onClick={handleDelete} />
        </Stack>

      </Stack>
      {uploadProgress !== undefined && (
        <ProgressIndicator
          label={progressLabel}
          percentComplete={uploadProgress}

          styles={{
            progressBar: {
              background: 'linear-gradient(90deg, #2edd34ff, #1583ddff, #b48b0fff)',
              transition: 'width 0.3s ease-in-out'
            },
            progressTrack: {
              backgroundColor: '#f0f0f0'
            }
          }}
        />
      )}
      <FileListDetails
        propertyItems={propertyItems}
        uploadItems={uploadItems}
        folderSiteItems={folderSiteItems}
        sp={sp}
        fullSiteUrl={fullSiteUrl}
        loadListItems={loadListItems}
        onSelectionChange={(ids: number[]) => {
          setSelectedItemIds(ids);
        }}
        onRenameClick={handleRenameClick}
      />
      {isDragging && (
        <div
          style={{
            position: 'absolute',
            inset: 0,
            background: 'rgba(0,120,212,0.1)',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            fontSize: 18,
            fontWeight: 600,
            zIndex: 10,          //  ensure overlay is on top
            pointerEvents: 'none' //  allow drop through
          }}
        >
          Drop files here
        </div>
      )}
    </div>
  );

}
export default ModrenFileUpload;  
