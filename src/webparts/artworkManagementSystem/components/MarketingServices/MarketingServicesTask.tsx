/* eslint-disable @typescript-eslint/no-floating-promises */
/* eslint-disable @typescript-eslint/explicit-function-return-type */
/* eslint-disable @typescript-eslint/no-explicit-any */
import * as React from "react";
import { useState, useEffect } from "react";
import { Table, Button, Select, Input, notification, Tag, Modal, Upload, Progress, Spin, Row, Col, Form } from "antd";
import { CheckOutlined, CloseOutlined, PlusOutlined, DownloadOutlined, UploadOutlined } from "@ant-design/icons";
import { sp } from "@pnp/sp/presets/all";
import "./MarketingServicesTask.css"; // Import custom CSS for overlay loader

const { Option } = Select;

const MarketingServicesTask = ({ productId, userGroups }: { productId: any; userGroups: string[] }): JSX.Element => {
  const [packagingFiles, setPackagingFiles] = useState<any[]>([]);
  const [pendingUploads, setPendingUploads] = useState<any[]>([]);
  const [uploading, setUploading] = useState<boolean>(false);
  const [uploadProgress, setUploadProgress] = useState<number>(0);
  const [approverModalVisible, setApproverModalVisible] = useState<boolean>(false);
  const [rejectionComment, setRejectionComment] = useState<string>("");
  const [packingMaterialOptions, setPackingMaterialOptions] = useState<string[]>([]);
  const [, setLoading] = useState<boolean>(false);
  const [cdrFiles, setCdrFiles] = useState<any[]>([]);
  const [cdrUploading, setCdrUploading] = useState<boolean>(false);
  const [cdrUploadProgress, setCdrUploadProgress] = useState<number>(0);

  const isApprover = userGroups.some((group) =>
    ["Legal", "Regulatory", "Marketing Head"].includes(group)
  );

  const fetchPackingMaterials = async (): Promise<void> => {
    try {
      const listName = "Vendor List";
      const items = await sp.web.lists
        .getByTitle(listName)
        .items.select("PackingMaterialCategory")
        .get();

      const uniquePackingMaterials = Array.from(
        new Set(items.map((item: any) => item.PackingMaterialCategory))
      );

      setPackingMaterialOptions(uniquePackingMaterials);
    } catch (error) {
      console.error("Error fetching packing materials:", error);
      notification.error({
        message: "Error",
        description: "Failed to fetch packing materials. Please try again.",
      });
    }
  };

  const fetchPackagingFiles = async (): Promise<void> => {
    if (!productId) return;
    setLoading(true);
    try {
      const files = await sp.web
        .getFolderByServerRelativeUrl("ArtworkLibrary/PackagingArtwork")
        .files.select("Name", "ServerRelativeUrl", "UniqueId", "ListItemAllFields/DocID", "ListItemAllFields/Status", "ListItemAllFields/Remark", "ListItemAllFields/packingMaterial")
        .expand("ListItemAllFields")
        .filter(`ListItemAllFields/DocID eq ${productId}`)
        .get();

      const formattedFiles = files.map((file: any) => ({
        key: file.UniqueId,
        packingMaterial: file.ListItemAllFields.packingMaterial,
        fileName: file.Name,
        fileUrl: file.ServerRelativeUrl,
        status: file.ListItemAllFields.Status || "Pending",
        remark: file.ListItemAllFields.Remark || "",
      }));
      console.log("Formatted Packaging Files:", formattedFiles);
      console.log("Packaging Files:", files);

      setPackagingFiles(formattedFiles);
    } catch (error) {
      console.error("Error fetching packaging files:", error);
      notification.error({
        message: "Error",
        description: "Failed to fetch packaging files. Please try again.",
      });
    } finally {
      setLoading(false);
    }
  };

  const fetchCDRFiles = async (): Promise<void> => {
    if (!productId) return;
    try {
      const files = await sp.web
        .getFolderByServerRelativeUrl("ArtworkLibrary/CDR")
        .files.select("Name", "ServerRelativeUrl", "UniqueId")
        .expand("ListItemAllFields")
        .filter(`ListItemAllFields/DocID eq ${productId}`)
        .get();
      setCdrFiles(files);
    } catch (error) {
      console.error("Error fetching CDR files:", error);
    }
  };

  const handleAddRow = (): void => {
    setPendingUploads((prev) => [
      ...prev,
      {
        key: Date.now().toString(),
        packingMaterial: null,
        file: null,
        fileName: null,
        status: "Pending",
        remark: "",
      },
    ]);
  };

  const handleFileChange = (file: File, record: any): void => {
    setPendingUploads((prev) =>
      prev.map((upload) =>
        upload.key === record.key ? { ...upload, file, fileName: file.name } : upload
      )
    );
  };

  const handleSubmitUploads = async (): Promise<void> => {
    if (!productId) return;
    setUploading(true);
    try {
      const chunkSize = 10 * 1024 * 1024; // 10 MB chunk size
      let allUploadsSuccessful = true;

      for (const upload of pendingUploads) {
        if (!upload.file || !upload.packingMaterial) {
          notification.error({
            message: "Error",
            description: "Please select a packing material and file for all rows.",
          });
          allUploadsSuccessful = false;
          break;
        }

        const folderPath = "ArtworkLibrary/PackagingArtwork";
        const fileUpload = sp.web.getFolderByServerRelativeUrl(folderPath).files;

        try {
          const file = upload.file;
          const fileSize = file.size;
          const totalChunks = Math.ceil(fileSize / chunkSize);

          // Check if the file already exists
          const existingFiles = await sp.web
            .getFolderByServerRelativeUrl(folderPath)
            .files.filter(`Name eq '${file.name}'`)
            .get();

          let fileName = file.name;
          if (existingFiles.length > 0) {
            // Rename the file by appending a timestamp
            const timestamp = new Date().getTime();
            const fileExtension = fileName.substring(fileName.lastIndexOf("."));
            const fileBaseName = fileName.substring(0, fileName.lastIndexOf("."));
            fileName = `${fileBaseName}_${timestamp}${fileExtension}`;
          }

          // Upload chunks in parallel
          const uploadChunk = async (chunkIndex: number): Promise<void> => {
            const start = chunkIndex * chunkSize;
            const end = Math.min(start + chunkSize, fileSize);
            const chunk = file.slice(start, end);
            await fileUpload.addChunked(
              fileName,
              chunk,
              (data) => {
                const progress = Math.round(((chunkIndex + 1) / totalChunks) * 100);
                setUploadProgress(progress);
              },
              chunkIndex === totalChunks - 1 // Is this the last chunk?
            );
          };

          const chunkUploadPromises = Array.from({ length: totalChunks }, (_, i) =>
            uploadChunk(i)
          );
          await Promise.all(chunkUploadPromises);

          const fileItem = await sp.web
            .getFolderByServerRelativeUrl(folderPath)
            .files.getByName(fileName)
            .getItem();
          await fileItem.update({
            DocID: productId.toString(),
            PackingMaterial: upload.packingMaterial,
            Status: "Pending",
            SCMStatus: "Open",
          });
        } catch (error) {
          console.error(`Error uploading file ${upload.file.name}:`, error);
          notification.error({
            message: "Error",
            description: `Failed to upload file ${upload.file.name}. Please try again.`,
          });
          allUploadsSuccessful = false;
          break;
        }
      }

      if (allUploadsSuccessful) {
        await sp.web.lists
          .getByTitle("Operational - Artwork Management Systems")
          .items.getById(productId)
          .update({
            Status: "Final Artwork File Uploaded",
            RunWF: "Yes",
          });

        notification.success({
          message: "Success",
          description: "Files uploaded successfully.",
        });

        setPendingUploads([]);
        fetchPackagingFiles();
      } else {
        notification.error({
          message: "Error",
          description: "Not all files were uploaded successfully. Approval cannot be sent.",
        });
      }
    } catch (error) {
      console.error("Error uploading files:", error);
      notification.error({
        message: "Error",
        description: "Failed to upload files. Please try again.",
      });
    } finally {
      setUploading(false);
      setUploadProgress(0);
    }
  };

  const handleCDRUpload = async (file: File): Promise<void> => {
    if (!productId) return;
    setCdrUploading(true);
    try {
      const folderPath = "ArtworkLibrary/CDR";
      const listName = "Operational - Artwork Management Systems";

      const uploadedFile = await sp.web
        .getFolderByServerRelativeUrl(folderPath)
        .files.addChunked(file.name, file, (data) => {
          const progress = Math.round((data.blockNumber / data.totalBlocks) * 100);
          setCdrUploadProgress(progress);
        });

      const fileItem = await uploadedFile.file.getItem();
      await fileItem.update({ DocID: productId });

      await sp.web.lists.getByTitle(listName).items.getById(productId).update({
        CDRUploaded: true,
        CurrentStage: 5,
        Status: "Sent to SCM",
      });

      notification.success({
        message: "Success",
        description: "CDR file uploaded successfully.",
      });

      fetchCDRFiles();
    } catch (error) {
      console.error("Error uploading CDR file:", error);
      notification.error({
        message: "Error",
        description: "Failed to upload CDR file. Please try again.",
      });
    } finally {
      setCdrUploading(false);
      setCdrUploadProgress(0);
    }
  };

  const handleApproveFile = async (record: any): Promise<void> => {
    try {
      const updatedFiles = packagingFiles.map((file) =>
        file.key === record.key ? { ...file, status: "Approved" } : file
      );
      setPackagingFiles(updatedFiles);

      const fileItem = await sp.web.getFileByServerRelativeUrl(record.fileUrl).getItem();
      await fileItem.update({ Status: "Approved" });

      notification.success({
        message: "Success",
        description: `${record.fileName} approved successfully.`,
      });
    } catch (error) {
      console.error("Error approving file:", error);
      notification.error({
        message: "Error",
        description: "Failed to approve the file. Please try again.",
      });
    }
  };

  const handleRejectFile = async (record: any): Promise<void> => {
    if (!rejectionComment) {
      notification.error({
        message: "Error",
        description: "Please provide a comment for rejection.",
      });
      return;
    }

    try {
      const updatedFiles = packagingFiles.map((file) =>
        file.key === record.key ? { ...file, status: "Rejected", remark: rejectionComment } : file
      );
      setPackagingFiles(updatedFiles);

      const fileItem = await sp.web.getFileByServerRelativeUrl(record.fileUrl).getItem();
      await fileItem.update({ Status: "Rejected", Remark: rejectionComment });

      notification.success({
        message: "Success",
        description: `${record.fileName} rejected successfully.`,
      });

      setRejectionComment("");
      setApproverModalVisible(false);
    } catch (error) {
      console.error("Error rejecting file:", error);
      notification.error({
        message: "Error",
        description: "Failed to reject the file. Please try again.",
      });
    }
  };

  useEffect(() => {
    fetchPackingMaterials().catch((error) =>
      console.error("Error in fetchPackingMaterials:", error)
    );
    fetchPackagingFiles().catch((error) =>
      console.error("Error in fetchPackagingFiles:", error)
    );
    fetchCDRFiles().catch((error) =>
      console.error("Error in fetchCDRFiles:", error)
    );
  }, [productId]);

  const columns = [
    {
      title: "Packing Material",
      dataIndex: "packingMaterial",
      key: "packingMaterial",
      render: (text: string, record: any) => (
        <Select
          value={text}
          onChange={(value) =>
            setPendingUploads((prev) =>
              prev.map((upload) =>
                upload.key === record.key ? { ...upload, packingMaterial: value } : upload
              )
            )
          }
          style={{ width: "100%" }}
          disabled={record.status === "Approved"} 
        >
          {packingMaterialOptions.map((material) => (
            <Option key={material} value={material}>
              {material}
            </Option>
          ))}
        </Select>
      ),
    },
    {
      title: "File Name",
      dataIndex: "fileName",
      key: "fileName",
      render: (text: string, record: any) =>
        record.fileUrl ? (
          <a href={record.fileUrl} target="_blank" rel="noopener noreferrer">
            {text}
          </a>
        ) : (
          <span style={{ color: "red" }}>No file uploaded</span>
        ),
    },
    {
      title: "Status",
      dataIndex: "status",
      key: "status",
      render: (status: string) => {
        const color = status === "Approved" ? "green" : status === "Rejected" ? "red" : "orange";
        return <Tag color={color}>{status}</Tag>;
      },
    },
    {
      title: "Remark",
      dataIndex: "remark",
      key: "remark",
      render: (text: string, record: any) => (
        <Input
          value={text}
          onChange={(e: React.ChangeEvent<HTMLInputElement>) =>
            setPackagingFiles((prev) =>
              prev.map((file) =>
                file.key === record.key ? { ...file, remark: e.target.value } : file
              )
            )
          }
          placeholder="Add remark"
          disabled={record.status === "Approved"} // Disable input if file is approved
        />
      ),
    },
    {
      title: "Actions",
      key: "actions",
      render: (_: any, record: any) => (
        <div style={{ display: "flex", gap: "8px" }}>
          {isApprover && (
            <>
              <Button
                type="primary"
                icon={<CheckOutlined />}
                onClick={() => handleApproveFile(record)}
                disabled={record.status === "Approved"} // Disable button if file is approved
              >
                Approve
              </Button>
              <Button
                type="primary"
                danger
                icon={<CloseOutlined />}
                onClick={() => setApproverModalVisible(true)}
                disabled={record.status === "Rejected"} // Disable button if file is rejected
              >
                Reject
              </Button>
            </>
          )}
          {record.fileUrl ? (
            <Button
              type="default"
              icon={<DownloadOutlined />}
              onClick={() => window.open(record.fileUrl, "_blank")}
            >
              Download
            </Button>
          ) : (
            <Upload
              beforeUpload={(file) => {
                handleFileChange(file, record);
                return false;
              }}
              showUploadList={true}
            >
              <Button icon={<UploadOutlined />}>Upload</Button>
            </Upload>
          )}
        </div>
      ),
    },
  ];

  const fileColumns = [
    {
      title: "File Name",
      dataIndex: "Name",
      key: "Name",
      render: (text: string, record: any) => (
        <a href={record.ServerRelativeUrl} target="_blank" rel="noopener noreferrer">
          {text}
        </a>
      ),
    },
    {
      title: "Actions",
      key: "actions",
      render: (_: any, record: any) => (
        <Button
          type="default"
          icon={<DownloadOutlined />}
          onClick={() => window.open(record.ServerRelativeUrl, "_blank")}
        >
          Download
        </Button>
      ),
    },
  ];


  return (
    <div className="marketing-services-task">
      {uploading && (
        <div className="overlay-loader">
          <div className="loader-content">
            <Spin size="large" />
            <Progress percent={uploadProgress} status="active" style={{ marginTop: "16px", width: "100%" }} />
          </div>
        </div>
      )}
      <h2>Final Packaging Artwork</h2>
      <Button
        type="dashed"
        icon={<PlusOutlined />}
        onClick={handleAddRow}
        style={{ marginBottom: "16px" }}
      >
        Add Row
      </Button>
      <Table
        dataSource={pendingUploads.length > 0 ? pendingUploads : packagingFiles}
        columns={columns}
        rowKey="key"
        bordered
        pagination={false}
      />
      <Button
        type="primary"
        onClick={handleSubmitUploads}
        style={{ marginTop: "16px" }}
        disabled={pendingUploads.length === 0}
      >
        Submit Files
      </Button>

      {/* CDR File Upload */}
      <Row gutter={16} style={{ marginTop: 16 }}>
        <Col span={24}>
          <Form.Item label="CDR Files" name="cdrFiles">
            <Upload
              beforeUpload={handleCDRUpload}
              showUploadList={false}
            >
              <Button icon={<UploadOutlined />}>Upload CDR File</Button>
            </Upload>
            {cdrUploading && (
              <Progress percent={cdrUploadProgress} status="active" style={{ marginTop: 8, width: "50%" }} />
            )}
            {cdrFiles.length > 0 && (
              <Table
                dataSource={cdrFiles}
                columns={fileColumns}
                rowKey="UniqueId"
                pagination={false}
                bordered
                size="small"
                locale={{ emptyText: "No files uploaded." }}
                style={{ marginTop: 16 }}
              />
            )}
          </Form.Item>
        </Col>
      </Row>

      <Modal
        title="Reject File"
        visible={approverModalVisible}
        onOk={() => handleRejectFile(pendingUploads[0])}
        onCancel={() => setApproverModalVisible(false)}
      >
        <Input.TextArea
          rows={4}
          placeholder="Enter rejection comment"
          value={rejectionComment}
          onChange={(e: React.ChangeEvent<HTMLTextAreaElement>) => setRejectionComment(e.target.value)}
        />
      </Modal>

     
    </div>
  );
};

export default MarketingServicesTask;