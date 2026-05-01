/* eslint-disable @typescript-eslint/no-explicit-any */
/* eslint-disable @typescript-eslint/explicit-function-return-type */

import * as React from "react";
import { useState, useEffect } from "react";
import {
  Drawer,
  Form,
  Input,
  Button,
  // notification,
  Spin,
  Upload,
} from "antd";
import { UploadOutlined } from "@ant-design/icons";

import { sp } from "@pnp/sp/presets/all";
import { globalVariables } from "../../Utils/globalVariable";

interface VendorProductDetailsProps {
  visible: boolean;
  onClose: () => void;
  // productId: number; // Pass the product ID to fetch details
  mode: "view" | "edit"; // Determine if the form is in view or edit mode
  gridData?: any[]; // Optional prop to pass grid data if needed
}

const VendorProductDetails: React.FC<VendorProductDetailsProps> = ({
  visible,
  onClose,
  // productId,
  mode,
  gridData,
}) => {
  const [loading, setLoading] = useState<boolean>(false);
  const [form] = Form.useForm();
  const [fileList, setFileList] = useState<any[]>([]);
  const [randomDocID, setRandomDocID] = useState<string>(generateRandomDocID());
  const [vendorArtworkFileData, setVendorArtworkFileData] = useState<any>(null);

  function generateRandomDocID(): string {
    const chars =
      "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789";
    let docID = "";
    for (let i = 0; i < 14; i++) {
      docID += chars.charAt(Math.floor(Math.random() * chars.length));
    }
    return docID;
  }
  // const fetchProductDetails = async (): Promise<void> => {
  //   if (!productId) return;
  //   setLoading(true);
  //   try {
  //     const listName = "Operational - Artwork Management Systems";
  //     const item = await sp.web.lists.getByTitle(listName).items.getById(productId).get();
  //     form.setFieldsValue({
  //       ProductName: item.ProductName,
  //       SupplierEmail: item.SupplierEmail,
  //       CDRFile: item.CDRFile,
  //       PackagingArtworkFile: item.PackagingArtworkFile,
  //       Status: item.Status,
  //       Remarks: item.Remarks,
  //     });
  //   } catch (error) {
  //     console.error("Error fetching product details:", error);
  //     notification.error({
  //       message: "Error",
  //       description: "Failed to fetch product details. Please try again.",
  //     });
  //   } finally {
  //     setLoading(false);
  //   }
  // };

  useEffect(() => {
    if (visible && gridData) {
      setLoading(true);
      const selectedRow = Array.isArray(gridData) ? gridData[0] : gridData;
      if (selectedRow) {
        form.setFieldsValue({
          ProductName: selectedRow.Title || "",
          SupplierEmail: selectedRow.ListItemAllFields?.SupplierEmail || "",
          CDRFile: selectedRow.CDRFile || "",
          PackingMaterial: selectedRow.ListItemAllFields.PackingMaterial || "",
        });
        // Check for RandomID and fetch vendor artwork file if present
        const randomID = selectedRow.ListItemAllFields?.RandomID;
        if (randomID && randomID.trim() !== "") {
          // Fetch file from library where RandomID matches
          sp.web
            .getFolderByServerRelativeUrl(
              globalVariables.External_Vendor_Artwork_Libaray
            )
            .files.filter(`RandomID eq '${randomID}'`)
            .get()
            .then((files) => {
              console.log("Fetched vendor artwork file:", files[0]);
              if (files && files.length > 0) {
                
                setVendorArtworkFileData(files[0]);
              } else {
                setVendorArtworkFileData(null);
                console.log("No vendor artwork file found for RandomID:", randomID);
              }
            })
            .catch(() => setVendorArtworkFileData(null));
        } else {
          setVendorArtworkFileData(null);
          console.log("akjdheuwq");
          
          //khks
        }
      }
      if (selectedRow.ListItemAllFields.RandomID) {
        setRandomDocID(selectedRow.ListItemAllFields.RandomID);
      }
      setLoading(false);
    }
  }, [visible, gridData, form]);

  console.log("gridData----", gridData);
  const handleFileChange = ({ fileList }: any) => {
    setFileList(fileList.slice(-1)); // Only keep the last (single) file
  };

  // Function to update item in External_Vendor_Artwork_Libaray by file URL
  const updateVendorArtworkLibraryItem = async (
    fileUrl: string,
    updateFields: any
  ) => {
    try {
      await sp.web
        .getFileByServerRelativeUrl(fileUrl)
        .getItem()
        .then((item) => item.update(updateFields));
      // Optionally, you can show a notification or reload data here
    } catch (error) {
      console.error("Error updating vendor artwork library item:", error);
    }
  };

  const handleSubmit = async (values: any) => {
    if (!gridData) return;
    const selectedRow = Array.isArray(gridData) ? gridData[0] : gridData;
    try {
      // Update list item
      await sp.web.lists
        .getByTitle(globalVariables.listName_Artwork)
        .items.getById(selectedRow.MainListItemID)
        .update({
          RunWF: "Yes",
          IsInternal: "Yes",
          Status: "Approval of Artwork file send by Vendor",
        });

      // Upload file if selected
      let uploadedFileServerRelativeUrl = null;
      if (fileList.length > 0) {
        const file = fileList[0].originFileObj;
        const uploadResult = await sp.web
          .getFolderByServerRelativeUrl(
            globalVariables.External_Vendor_Artwork_Libaray
          )
          .files.add(file.name, file, true);
        uploadedFileServerRelativeUrl = uploadResult.data.ServerRelativeUrl;

        // Optionally update metadata for the uploaded file
        await sp.web
          .getFileByServerRelativeUrl(uploadedFileServerRelativeUrl)
          .getItem()
          .then((item) =>
            item.update({
              Title: selectedRow.Title,
              SupplierEmail: selectedRow.ListItemAllFields?.SupplierEmail || "",
              SupplierName: selectedRow.ListItemAllFields?.SupplierName || "",
              DocID: selectedRow.ListItemAllFields?.DocID || "",
              RandomID: randomDocID || "",
              PackingMaterial: values.PackingMaterial,
            })
          );
      }

      // Update metadata for existing file if needed
      if (selectedRow.ServerRelativeUrl) {
        await updateVendorArtworkLibraryItem(
          selectedRow.ServerRelativeUrl,
          {
            SCMStatus: "Updated",
            RandomID: randomDocID || "",
          }
        );
      }

      // Success notification (if you use notification)
      // notification.success({ message: "Success", description: "Data updated and file uploaded." });

      // onClose();
    } catch (error) {
      // notification.error({ message: "Error", description: "Failed to update or upload file." });
      console.error("Error updating list or uploading file:", error);
    }
  };

  return (
    <Drawer
      title={mode === "edit" ? "Edit Product Details" : "View Product Details"}
      visible={visible}
      onClose={onClose}
      width={1000}
      destroyOnClose
    >
      {loading ? (
        <Spin size="large" />
      ) : (
        <Form form={form} layout="vertical" onFinish={handleSubmit}>
          <div style={{ display: "flex", gap: 16 }}>
            <Form.Item label="Product Name" name="ProductName" style={{ flex: 1 }}>
              <Input disabled />
            </Form.Item>
            <Form.Item label="Supplier Email" name="SupplierEmail" style={{ flex: 1 }}>
              <Input disabled />
            </Form.Item>
            <Form.Item label="Packaging Material" name="PackingMaterial" style={{ flex: 1 }}>
              <Input disabled />
            </Form.Item>
          </div>
          <div style={{ display: "flex", gap: 16 }}>
            <Form.Item label="ArtWork File" name="ArtWorkFile" style={{ flex: 1 }}>
              {(() => {
                let selectedRow = null;
                if (Array.isArray(gridData)) {
                  selectedRow = gridData[0];
                } else if (typeof gridData === "object" && gridData !== null) {
                  selectedRow = gridData;
                }
                if (
                  selectedRow &&
                  selectedRow.ServerRelativeUrl &&
                  selectedRow.Name
                ) {
                  return (
                    <a
                      href={selectedRow.ServerRelativeUrl}
                      target="_blank"
                      rel="noopener noreferrer"
                    >
                      {selectedRow.Name}
                    </a>
                  );
                }
                return <span>No file available</span>;
              })()}
            </Form.Item>
            <Form.Item label="Vendor ArtWork File" name="vendorArtWorkFile" style={{ flex: 1 }}>
              {vendorArtworkFileData ? (
                <a
                  href={vendorArtworkFileData.ServerRelativeUrl}
                  target="_blank"
                  rel="noopener noreferrer"
                >
                  {vendorArtworkFileData.Name}
                </a>
              ) : (
                <Upload
                  beforeUpload={() => false}
                  multiple={false}
                  showUploadList={true}
                  accept=".pdf,.jpg,.jpeg,.png,.cdr,.ai"
                  fileList={fileList}
                  onChange={handleFileChange}
                >
                  <Button icon={<UploadOutlined />}>Select File</Button>
                </Upload>
              )}
            </Form.Item>
          </div>
          {mode === "edit" && (
            <Button type="primary" htmlType="submit">
              Save
            </Button>
          )}
        </Form>
      )}
    </Drawer>
  );
};

export default VendorProductDetails;
