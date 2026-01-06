# eViewer Convert & Export Sample

The **eViewer Convert & Export Sample** demonstrates how users can convert and export documents directly from **eViewer7**. This sample allows users to export single or multiple documents, select specific pages, apply annotations or watermarks, and generate output in formats such as **PDF** and **TIFF**. All operations run entirely on the client side—no server setup is required.

Using this sample, users can choose between **Standard Export** options or an advanced, multi-document **Advanced Export** workflow to generate a customized export file that meets their requirements.

---

## Set up eViewer7

Follow the steps below to run the eViewer Convert & Export Sample:

- Clone this repository and host it via an HTTP server.

- Download the viewer static files from
  [eViewer7 npm repo](https://www.npmjs.com/package/@mstechusa/eviewer7)
  to the viewer folder. All viewer files should be in the root **viewer** folder.
  
- Open the `eViewerPage.html` file in your browser to launch the viewer.

---

## Using Convert & Export in eViewer

Follow the steps below to explore and use these features effectively:

- Launch the eViewer application and load any supported document  
  *(PDF, Word, Excel, PowerPoint, or Images)*.
- In the top toolbar, locate the options for exporting and downloading the open document.
- Click the **Export Document** button to open the export options dialog.
- Select the desired export format, such as **PDF** or **TIFF**.
- Configure additional export options as needed.
- Click **Export** to download the final document in the selected format.

The exported files preserve formatting, quality, and page structure, including:

- Selected pages
- Merged documents
- Included annotations, watermarks, and comments (if enabled)
- Chosen output format (PDF / TIFF)
- Password protection (if enabled)

![](https://eviewer.net/wp-content/uploads/2025/12/Convert-Export.png)

---

## Export via APIs

This sample includes API-driven buttons that demonstrate how export operations can be triggered programmatically. Developers can use these APIs to integrate automated export workflows into custom applications.

### Common API Used

- [**docExportWithOptions**](https://eviewer.net/developer-guide/#Export_Document_With_Options)

For detailed information on API methods, parameters, and integration examples, refer to the official developer documentation:  
https://eviewer.net/developer-guide/

---

## API Implementation Code

Below is an example of JavaScript functions used for Convert & Export operations:

```javascript
function exportPdf() {
  let exportData = {
    exportType: "EXPORT",
    pageFilters: "currentDocument",
    exportAs: "pdf",
    includeAnnotations: true,
    includeWatermark: true,
    includeComments: false,
  };
  eViewerObj.editingService
    .docExportWithOptions(exportData)
    .then((fileData) => {
      exportFileData("pdf", fileData, "export");
    });
}

function exportTiff() {
  let exportData = {
    exportType: "EXPORT",
    pageFilters: "currentDocument",
    exportAs: "tiff",
    includeAnnotations: true,
    includeWatermark: true,
    includeComments: false,
  };
  eViewerObj.editingService
    .docExportWithOptions(exportData)
    .then((fileData) => {
      exportFileData("tiff", fileData, "export");
    });
}

exportFileData = (mimeType, view, docName) => {
  let file = null;
  if (navigator.msSaveBlob) {
    const downloadType =
      mimeType === "image/tiff" || mimeType === "tiff" ? "tiff" : "pdf";
    file = new Blob([view], { type: downloadType });
    navigator.msSaveOrOpenBlob(file, docName + "." + downloadType);
  } else {
    const downloadType =
      mimeType === "image/tiff" || mimeType === "tiff"
        ? "image/tiff"
        : "application/pdf";
    file = new Blob([view], { type: downloadType });

const data = window.URL.createObjectURL(file);
const link = document.createElement("a");
document.body.appendChild(link);
link.href = data;
link.download = docName;
link.click();

setTimeout(() => {
  document.body.removeChild(link);
  window.URL.revokeObjectURL(data);
}, 200);
  }
};

function downloadFile() {
  let documentID = "";
  this.eViewerObj.documentService.getActiveDocument().then((response) => {
    documentID = response.viewerDocID;
  });
  eViewerObj.editingService.nativeDocumentDownloading(documentID, "Demo");
}
```
## Try the Demo

Experience a free live demo at
[**Live Demo**](https://mst2019b2.eastus.cloudapp.azure.com:8443/eviewer7-export-document)

---

## License

The license key is provided by **MST**.

For more information or licensing inquiries, please contact us at  
**info@ms-technology.com**


