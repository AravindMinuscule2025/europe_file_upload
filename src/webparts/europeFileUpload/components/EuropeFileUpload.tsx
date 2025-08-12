import * as React from 'react';
import styles from './EuropeFileUpload.module.scss';
import { useState, useEffect, useRef } from 'react';
import type { IEuropeFileUploadProps } from './IEuropeFileUploadProps';
import { spfi, SPFI } from "@pnp/sp";
import { SPFx } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/folders";
import "@pnp/sp/files";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/fields";
import { PDFDocument } from 'pdf-lib';
import * as JSZip from 'jszip';
// import * as pdfjsLib from "pdfjs-dist";

import {
  DetailsList, IColumn, SelectionMode, DetailsListLayoutMode, IDetailsRowProps, DetailsRow, Icon, Dialog, DialogType,
  PrimaryButton,
  Selection,
  ProgressIndicator,
  Dropdown, IDropdownOption,
  MessageBar, MessageBarType, Spinner, SpinnerSize
} from "@fluentui/react"

const EuropeFileUpload: React.FC<IEuropeFileUploadProps> = ({ webcontext }) => {

  const fileInputRef = useRef<HTMLInputElement>(null);

  const [items, setItems] = useState<any[]>([]);
  const [isActionEnabled, setISActionEnabled] = useState(false)
  const [progressVisible, setProgressVisible] = useState(false);
  const [progressLabel, setProgressLabel] = useState('');
  const [progressPercent, setProgressPercent] = useState(0);
  const [statusChoices, setStatusChoices] = useState<IDropdownOption[]>([]);
  const [message, setMessage] = useState<string | null>(null);
  const [messageType, setMessageType] = useState<'success' | 'error' | null>(null);
  const [isSubmitting, setIsSubmitting] = useState(false);
  const [isDragging, setIsDragging] = useState(false);
  const [isDialogOpen, setIsDialogOpen] = useState(false);
  const [selectedFileDetails, setSelectedFileDetails] = useState<{
    filename?: string; foldername?: string; CreatedBy: string; filesize: string; fileUrl?: string;
    timeCreated?: string; fileType?: string;
  } | null>(null);

  const sp: SPFI = spfi().using(SPFx(webcontext));
  useEffect(() => {

    fetchListItems();
    fetchStatusChoices(); // add this line

  }, []);
  const fetchListItems = async () => {
    let listItems = await sp.web.lists.getByTitle('EuropeFileUploadLibrary').items.select("ID", "filename", "foldername", "site", "status", "Status0", "isDisabled", "File/Length", "Created", "Author/Title", "File/ServerRelativeUrl").filter("status eq 'Pending' ").expand("File", "Author").top(1000)()
    const formattedItems = listItems.map(item => ({
      ...item,
      filesize: `${(item.File?.Length / (1024 * 1024)).toFixed(2)} MB`,
      fileUrl: item.File?.ServerRelativeUrl,
      timeCreated: new Date(item.Created).toLocaleString(),
      CreatedBy: item.Author?.Title,
      fileType: item.filename?.split('.').pop()?.toLowerCase()
    }));

    setItems(formattedItems);
  };

  const fetchStatusChoices = async () => {
    const field = await sp.web.lists.getByTitle('EuropeFileUploadLibrary').fields.getByInternalNameOrTitle('Status0')();
    const choices = field?.Choices?.map((choice: string) => ({
      key: choice,
      text: choice
    })) || [];
    setStatusChoices(choices);
  };

  const handleFileDetails = (item: any) => {
    setSelectedFileDetails(item);
    setIsDialogOpen(true);
  };

  const closeDialog = () => {
    setIsDialogOpen(false);
    setSelectedFileDetails(null);
  };
  const handleStatusChange = async (index: number, selectedKey: string | number | undefined) => {
    if (selectedKey !== undefined) {
      const updatedItems = [...items];
      const updatedItem = updatedItems[index];

      updatedItem.Status0 = selectedKey
      setItems(updatedItems);

      try {
        const itemId = updatedItems[index].Id;
        await sp.web.lists.getByTitle('EuropeFileUploadLibrary').items.getById(itemId).update({
          Status0: selectedKey
        });

      } catch (error) {
        console.error(` Error updating status for item:`, error);
      }
    }
  };
  const columns: IColumn[] = [
    {
      key: 'filename', name: 'File Name', fieldName: 'filename', minWidth: 200, isResizable: true, onRender: (item) => (
        <span style={{ fontWeight: 'bold' }}>{item.filename}</span>
      )
    },
    {
      key: 'foldername', name: 'Folder Name', fieldName: 'foldername', minWidth: 150, isResizable: true, onRender: (item) => (
        <span style={{ fontWeight: 'bold' }}>{item.foldername}</span>
      )
    },
    {
      key: 'DocumentType', name: 'DocumentType', fieldName: 'Status0', minWidth: 150,
      isResizable: true,
      onRender: (item, index: number) => (
        <Dropdown
          options={statusChoices}
          selectedKey={item.Status0}
          onChange={(e, option) => {
            handleStatusChange(index, option?.key)
          }
          }
          disabled={item.isDisabled}
        />
      )
    },
    {
      key: 'Details', name: 'Details', minWidth: 150, isResizable: true, onRender: (item) => (
        <Icon
          iconName="Info"
          title={item.isDisabled ? "File is corrupted" : "View details"}

          onClick={!item.isDisabled ? () => handleFileDetails(item) : undefined}
          styles={{
            root: {
              fontSize: 18,
              color: '#0078D4',
              cursor: 'pointer',
              marginLeft: 8
            }
          }}
        />
      )
    }
  ];
  const onRenderRow = (props: IDetailsRowProps | undefined) => {
    if (!props) return null;
    const isDisabled = props.item.isDisabled;
    return (
      <div style={{
       
        opacity: isDisabled ? 0.5 : 1,
      }}
      >
        <DetailsRow {...props} />
        
      </div>
    );
  };

  const selection = useRef(
    new Selection({
      onSelectionChanged: () => {          //Callback when selection changes

        const count = selection.current.getSelectedCount(); //Gets how many rows are selected

        setISActionEnabled(count > 0);
      }
    })
  )


  const handleDragEnter = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(true);
  };

  const handleDragLeave = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(false);
  };

  const handleDragOver = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    e.stopPropagation();
  };

  const handleDrop = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    e.stopPropagation();


    const droppedFiles = Array.from(e.dataTransfer.files || []);
    if (droppedFiles.length > 0) {
      const fileEvent = {
        target: {
          files: droppedFiles as unknown as FileList
        }
      } as React.ChangeEvent<HTMLInputElement>;

      handleFileChange(fileEvent);
    }
  };
  const handleUploadClick = () => {
    fileInputRef.current?.click();
  }
  const getUniqueFileName = async (originalName: string, folderPath: string): Promise<{ name: string; wasRenamed: boolean }> => {
    const sp: SPFI = spfi().using(SPFx(webcontext));

    let name: string;
    let extension: string;
    let wasRenamedflag = false;

    if (originalName.includes(".")) {
      const dotIndex = originalName.lastIndexOf(".");
      name = originalName.substring(0, dotIndex);
      extension = originalName.substring(dotIndex);
    } else {
      name = originalName;
      extension = "";
    }


    let newName = originalName;

    function generateRandom() {
      var chars = 'abcdefghijklmnopqrstuvwxyz0123456789'; //36 characters .
      var result = '';
      for (let i = 0; i < 4; i++) {
        var randomIndex = Math.floor(Math.random() * chars.length);
        result += chars.charAt(randomIndex);
      }
      return result;

    }
    let fileExists = true;
    while (fileExists) {
      try {
        await sp.web.getFolderByServerRelativePath(folderPath).files.getByUrl(newName)();
        const randomnum = generateRandom();
        newName = `${name}-${randomnum}${extension}`;
        wasRenamedflag = true;
        console.log("File exists, trying next name...");

      } catch (error) {
        if (error?.status === 404) {
          console.log("File not found, use this name.");
          fileExists = false;
        } else {
          console.error("Unexpected error:", error);
          throw error;
        }

      }

    }

    return { name: newName, wasRenamed: wasRenamedflag };

  };
  const checkFolderAndFileExistence = async (folderName: string, fileName: string): Promise<{ folderExists: boolean, fileExists: boolean }> => {
    try {
      // 1. Get subsite URL from list
      const sp: SPFI = spfi().using(SPFx(webcontext));
      const listItems = await sp.web.lists
        .getByTitle("foldernameandsiteurl")
        .items
        .filter(`Title eq '${folderName}'`)
        .select("field_1")
        .top(1)();

      if (listItems.length === 0) {
        console.warn(`No matching site URL found for folder "${folderName}"`);
        return { folderExists: false, fileExists: false };
      }

      const subSiteUrl = listItems[0].field_1;

      // 2. Connect to subsite context
      const spSubsite = spfi(subSiteUrl).using(SPFx(webcontext));
      // 3. Build folder path
      const webInfo = await spSubsite.web.select("ServerRelativeUrl")();
      const folderPath = `${webInfo.ServerRelativeUrl}/Documents/${folderName}`;

      // 4. Check folder existence
      let folderExists = false;
      try {
        const folder = await spSubsite.web.getFolderByServerRelativePath(folderPath).select("Exists")();
        folderExists = folder.Exists;

      } catch {
        folderExists = false;
      }

      // 5. Check file existence only if folder exists
      let fileExists = false;
      if (folderExists) {
        const filePath = `${folderPath}/${fileName}`;
        try {
          const file = await spSubsite.web.getFileByServerRelativePath(filePath).select("Exists")();
          fileExists = file.Exists;
        } catch {
          fileExists = false;
        }
      }

      return { folderExists, fileExists };
    } catch (error) {
      console.error("Error in checkFolderAndFileExistence:", error);
      return { folderExists: false, fileExists: false };
    }
  };





  const validateUploadedFile = async (file: File): Promise<{ status: "valid" | "reject" | "corrupted", pageCount?: number }> => {

    // 1️ Allowed extensions
    const allowedExtensions = [
      // Documents
      ".pdf", ".doc", ".docx", ".xls", ".xlsx", ".csv", ".txt", ".rtf",
      // Presentations
      ".ppt", ".pptx",
      // Images
      "jpg", "jpeg", "png", "gif", "bmp", "tiff", "webp", "svg"
    ];

    const lowerName = file.name.toLowerCase();
    const validExtension = allowedExtensions.some(ext => lowerName.endsWith(ext));

    if (!validExtension) {
      return { status: "reject" };
    }

    // 2️ Minimum size (1 MB example)
    const minSizeBytes = 1024;
    if (file.size < minSizeBytes) {
      return { status: "reject" };
    }
    if (lowerName.endsWith(".pdf")) {
      try {
        const buffer = await file.arrayBuffer();
        const pdfDoc = await PDFDocument.load(buffer, { ignoreEncryption: true });
        const pageCount = pdfDoc.getPages().length;
        console.log(` PDF Pages: ${pageCount}`);
        return pageCount > 0
          ? { status: "valid", pageCount }
          : { status: "corrupted", pageCount: 0 };
      } catch (err) {
        console.error(" Invalid PDF:", err);
        return { status: "corrupted" };
      }
    }
    // DOCX validation
    if (lowerName.endsWith(".docx")) {
      try {
        const buffer = await file.arrayBuffer();
        const zip = await JSZip.loadAsync(buffer);
        if (!zip.files["word/document.xml"]) {
          console.error("DOCX missing document.xml");
          return { status: "corrupted" };
        }
      } catch {
        return { status: "corrupted" };
      }
    }

    // PPTX validation
    if (lowerName.endsWith(".pptx")) {
      try {
        const buffer = await file.arrayBuffer();
        const zip = await JSZip.loadAsync(buffer);
        if (!zip.files["ppt/presentation.xml"]) {
          console.error("PPTX missing presentation.xml");
          return { status: "corrupted" };
        }
      } catch {
        return { status: "corrupted" };
      }
    }

    // XLSX validation
    if (lowerName.endsWith(".xlsx")) {
      try {
        const buffer = await file.arrayBuffer();
        const zip = await JSZip.loadAsync(buffer);
        if (!zip.files["xl/workbook.xml"]) {
          console.error("XLSX missing workbook.xml");
          return { status: "corrupted" };
        }
      } catch {
        return { status: "corrupted" };
      }
    }



    if (lowerName.endsWith(".csv")) {
      try {
        const text = await file.text();
        if (!text || text.trim().length === 0) return { status: "corrupted" };

        const rows = text.trim().split(/\r?\n/);
        if (rows.length < 2) return { status: "corrupted" };

        const headerCols = rows[0].split(",").map(col => col.trim());
        if (headerCols.length < 1) return { status: "corrupted" };

        for (let i = 1; i < rows.length; i++) {
          if (rows[i].split(",").length !== headerCols.length) return { status: "corrupted" };
        }

        if (/[\x00-\x08\x0E-\x1F]/.test(text))
          return { status: "corrupted" };

        return { status: "valid" };
      } catch {
        return { status: "corrupted" };
      }
    }
    if (lowerName.endsWith(".txt")) {
      try {
        const text = await file.text();

        if (!text || text.trim().length === 0) {
          return { status: "corrupted" };
        }

        // Reject binary data or invalid control characters
        if (/[\x00-\x08\x0E-\x1F]/.test(text)) {
          return { status: "corrupted" };
        }

        // Optional: reject if >5% non-printable chars
        const nonPrintableRatio = (text.match(/[^\x09\x0A\x0D\x20-\x7E]/g) || []).length / text.length;
        if (nonPrintableRatio > 0.05) {
          return { status: "corrupted" };
        }

        return { status: "valid" };
      } catch {
        return { status: "corrupted" };
      }
    }

    // Image validation
    if (lowerName.match(/\.(jpg|jpeg|png|gif|bmp|tiff|webp|svg)$/)) {
      try {
        const objectURL = URL.createObjectURL(file);

        return await new Promise((resolve) => {
          const img = new Image();
          img.onload = () => {
            URL.revokeObjectURL(objectURL);
            // Width/height check ensures the image decoded properly
            if (img.width > 0 && img.height > 0) {
              resolve({ status: "valid" });
            } else {
              resolve({ status: "corrupted" });
            }
          };
          img.onerror = () => {
            URL.revokeObjectURL(objectURL);
            resolve({ status: "corrupted" });
          };
          img.src = objectURL;
        });
      } catch {
        return { status: "corrupted" };
      }
    }
    return { status: "valid" };
  };

  const extractAllFilesFromZip = async (zipFile: File): Promise<File[]> => {

    const buffer = await zipFile.arrayBuffer();
    const zip = await JSZip.loadAsync(buffer);

    const extractedFiles: File[] = [];

    for (const [path, entry] of Object.entries(zip.files)) {
      if (entry.dir) continue; // Skip folders

      const blob = await entry.async("blob");
      const fileName = path.split("/").pop() || path; // Get file name only
      extractedFiles.push(new File([blob], fileName, { type: blob.type }));
    }

    return extractedFiles;
  };
  const handleFileChange = async (event: React.ChangeEvent<HTMLInputElement>) => {
    const fileList = event.target.files;
    if (!fileList || fileList.length === 0) return;
    const folderPath = `${webcontext.pageContext.web.serverRelativeUrl}/${"EuropeFileUploadLibrary"}`
    setProgressVisible(true);
    setProgressLabel('')
    const files = Array.from(fileList);

    let allFiles: File[] = [];

    for (const file of files) {
      if (file.name.toLowerCase().endsWith(".zip")) {
        // Extract and push inside files
        const insideFiles = await extractAllFilesFromZip(file);
        allFiles.push(...insideFiles);
      } else {
        allFiles.push(file);
      }
    }
    for (let i = 0; i < allFiles.length; i++) {

      const file = allFiles[i];

      const fileName = file.name;
      const folderCode = fileName.split('-')[0];
      const folderName = `Property-${folderCode}`;

      const matchvalue = await checkFolderAndFileExistence(folderName, fileName)
      // if (!matchvalue.folderExists) {
      //   alert(`Folder "${folderName}" not found in any site. Skipping file: ${file.name}`);
      //   return;
      // }
      const { name: uniqueName, wasRenamed } = await getUniqueFileName(fileName, folderPath);


      await sp.web.getFolderByServerRelativePath(folderPath).files.addChunked(uniqueName, file, {
        chunkSize: 10485760, // 10 MB
        Overwrite: true,
        progress: (data) => {
          const offset = data.offset;
          const totalSize = file.size;
          const percent = offset / totalSize;
          const percentDisplay = Math.round(percent * 100);
          setProgressVisible(true);
          setProgressLabel(`Uploading ${i + 1} of ${files.length}: ${file.name} ...${percentDisplay}%`);
          setProgressPercent(percent);
        }
      });


      const validation = await validateUploadedFile(file);

      if (validation.status === "reject") {
        alert(` File "${file.name}" rejected due to invalid type .`);
        continue;
      }


      let updatedFolderName = folderName
      let finalFilename = uniqueName;

      if (matchvalue.fileExists || wasRenamed) {
        updatedFolderName = "duplicatefile";
        finalFilename = file.name;
      }


      if (!matchvalue.folderExists) {
        updatedFolderName = "";
        finalFilename = file.name;
      }
      if (validation.status === "corrupted") {
        updatedFolderName = "corruptedfile";
      }
      const fileUrl = `${folderPath}/${uniqueName}`;
      const uploadedFile = sp.web.getFileByServerRelativePath(fileUrl);
      const item = await uploadedFile.getItem();
      await item.update({
        filename: finalFilename,

        foldername: updatedFolderName,
        isDisabled: validation.status === "corrupted"
      });
      await fetchListItems();


    }

    setProgressLabel('Upload!');
    setProgressPercent(1);
    setProgressVisible(false);

    if (fileInputRef.current) {
      fileInputRef.current.value = "";
    }
  };

  const handleSubmit = async () => {
    const selectedItem = selection.current.getSelection() as any[];
    const validItems = selectedItem.filter(
      (item: any) =>
        !item.isDisabled &&
        item.filename?.trim() &&
        item.foldername?.trim() &&
        item.Status0?.trim()
    );


    if (validItems.length === 0) {
      setMessage("Some selected items are incomplete.");
      setMessageType("error");
      setTimeout(() => {
        setMessage(null);
        setMessageType(null);
      }, 5000);
      return
    }


    setIsSubmitting(true);
    try {
      for (const item of validItems) {
        await sp.web.lists.getByTitle("EuropeFileUploadLibrary").items.getById(item.Id).update({
          status: "Submitted",

        });

      }
      setMessage("Items submitted successfully!");
      setMessageType("success");
      setTimeout(() => {
        setMessage(null);
        setMessageType(null);
      }, 5000);


    } catch (error) {
      console.error(error);
      setMessage("Error occurred during submission.");
      setMessageType("error");

      setTimeout(() => {
        setMessage(null);
        setMessageType(null);
      }, 5000);
    }
    await fetchListItems();
    selection.current.setAllSelected(false);
    setIsSubmitting(false);
  };

  const handleDelete = async () => {
    const selectedItems = selection.current.getSelection() as any[];

    if (selectedItems.length === 0) {
      setMessage("Please select items to delete.");
      setMessageType("error");
      setTimeout(() => {
        setMessage(null);
        setMessageType(null);
      }, 3000);
      return;
    }
    for (const item of selectedItems) {

      await sp.web.lists.getByTitle("EuropeFileUploadLibrary").items.getById(item.Id).delete();
    }
    await fetchListItems();
    selection.current.setAllSelected(false);
  }
  return (
    <div className={styles.europeFileUpload}
      onDragEnter={handleDragEnter}
      onDragLeave={handleDragLeave}
      onDragOver={handleDragOver}
      onDrop={handleDrop}
      style={{
        border: "1px dashed #3271a1ff",
        borderRadius: "6px",
        padding: "10px",
        backgroundColor: isDragging ? "#f3f9fd" : "#fafafa",
        cursor: "pointer"
      }}
    >


      <div className={styles.headerButtons}>
        <PrimaryButton
          className={styles.customButtonStyles}
          text="Upload File"
          iconProps={{ iconName: 'CloudUpload' }}
          onClick={handleUploadClick}
        />

        <input
          type='file'
          ref={fileInputRef}
          multiple
          onChange={handleFileChange}
          style={{ display: 'none' }}>
        </input>
        <div className={styles.rightButtons}>
          <PrimaryButton
            onClick={handleSubmit}
            disabled={!isActionEnabled || isSubmitting}
          >
            {isSubmitting ? (
              <Spinner size={SpinnerSize.small} />
            ) : (
              'Submit'
            )}
          </PrimaryButton>


          <PrimaryButton text="Delete" onClick={handleDelete} disabled={!isActionEnabled} />
        </div>

      </div>
      <div>
        {progressVisible && (
          <ProgressIndicator
            label={progressLabel}
            percentComplete={progressPercent}
            styles={{
              progressBar: {
                background: 'linear-gradient(90deg, #2edd34ff, #1583ddff, #b48b0fff)',
                transition: 'width 0.3s ease-in-out'
              },
              progressTrack: {
                backgroundColor: '#f0f0f0',
              }
            }}
          />
        )}
        {message && (
          <MessageBar
            messageBarType={messageType === 'success' ? MessageBarType.success : MessageBarType.error}
            isMultiline={false}
            onDismiss={() => {
              setMessage(null);
              setMessageType(null);
            }}
          >
            {message}
          </MessageBar>
        )}
      </div>
      <Dialog
        hidden={!isDialogOpen}
        onDismiss={closeDialog}
        dialogContentProps={{
          type: DialogType.normal,
          title: "File Details",

        }}
        modalProps={{
          isBlocking: false,
          styles: {
            main: {
              position: 'absolute',
              right: '10px',
              top: '100px',
              width: '800px',
              height: '850px',
              boxShadow: '0 4px 8px rgba(0,0,0,0.2)',
              borderRadius: '10px',

            }
          }
        }}

      >
        {selectedFileDetails?.fileType?.toLowerCase() === 'pdf' ? (
          <iframe
            src={selectedFileDetails.fileUrl}
            width="100%"
            height="600px"
            title="PDF Preview"
          />
        ) : ['png', 'jpg', 'jpeg'].includes(selectedFileDetails?.fileType?.toLowerCase() || '') ? (
          <iframe
            src={selectedFileDetails?.fileUrl}
            width="100%"
            height="600px"
            title="Image Preview"
          />
        ) : (
          <>
            <p>This file type is not directly previewable.</p>
            <a
              href={`${selectedFileDetails?.fileUrl}?web=1`}
              target="_blank"
              rel="noreferrer"
            >
              Open in Office Online
            </a>
          </>
        )}

        <p><strong>Name:</strong> {selectedFileDetails?.filename}</p>
        <p><strong>Folder Name:</strong> {selectedFileDetails?.foldername}</p>
        <p><strong>Created By:</strong> {selectedFileDetails?.CreatedBy}</p>
        <p><strong>Time Created:</strong> {selectedFileDetails?.timeCreated}</p>
        <p><strong>size:</strong> {selectedFileDetails?.filesize}</p>
        <p><strong>File Type:</strong> {selectedFileDetails?.fileType}</p>
      </Dialog>

      <DetailsList
        items={items}

        columns={columns}
        onRenderRow={onRenderRow}
        setKey="set"

        selectionMode={SelectionMode.multiple}//single,none,mutiple 
        selection={selection.current}

        compact={true}
        layoutMode={DetailsListLayoutMode.justified}

      />
    </div>
  );

};

export default EuropeFileUpload