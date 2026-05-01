/* eslint-disable @typescript-eslint/explicit-function-return-type */
/* eslint-disable @typescript-eslint/no-explicit-any */
/* eslint-disable @typescript-eslint/no-floating-promises */
import * as React from "react";
import {
  Form,
  Row,
  Col,
  Input,
  Upload,
  Button,
  notification,
  Spin,
  Table,
} from "antd";
import {
  DownloadOutlined,
  UploadOutlined,
} from "@ant-design/icons";
// import { uploadFileToSharePoint } from "../../Services/SharepointListServies";
import { sp } from "@pnp/sp/presets/all";
import { globalVariables } from "../../Utils/globalVariable";
import { useState, useEffect } from "react";
import styles from "../PMCMTask/PMCMTask.module.scss";

interface PMCMTaskProps {
  currentStage: number;
  isOwner: boolean;
  isFaciaAvailable: boolean;
  isMopAvailable: boolean;
  productId: number | undefined;
  initialFGCode?: string;
  initialBOM?: string;
  initialBrandName?: string;
  initialMOP?: string;
  visible?: boolean;
}

const PMCMTask: React.FC<PMCMTaskProps> = ({
  currentStage,
  isOwner,
  isFaciaAvailable,
  isMopAvailable,
  productId,
  initialFGCode,
  initialBOM,
  initialBrandName,
  visible,
}) => {
  const [form] = Form.useForm();
  const [faciaStatus, setFaciaStatus] = useState<
    "Approved" | "Rejected" | "Pending" | null
  >(null);
  const [mopStatus, setMopStatus] = useState<
    "Approved" | "Rejected" | "Pending" | null
  >(null);
  const [faciaRemark, setFaciaRemark] = useState<string>("");
  const [mopRemark, setMopRemark] = useState<string>("");
  const [loadingFaicaFiles, setLoadingFaicaFiles] = useState<boolean>(true);
  const [loadingMopFiles, setLoadingMopFiles] = useState<boolean>(true);
  const [faicaFiles, setFaicaFiles] = useState<any[]>([]);
  const [mopFiles, setMopFiles] = useState<any[]>([]);

  const handleFileUpload = async (file: File, type: "FAICA" | "MOP", productId: number | undefined): Promise<void> => {
    if (!productId) return;
    try {
        const folderPath = type === "FAICA" ? "ArtworkLibrary/FAICA" : "ArtworkLibrary/MOP";
        const listName = "Operational - Artwork Management Systems";

        const uploadedFile = await sp.web.getFolderByServerRelativeUrl(folderPath).files.add(file.name, file, true);
        const fileItem = await uploadedFile.file.getItem();
        await fileItem.update({ DocID: productId });

        await sp.web.lists.getByTitle(listName).items.getById(productId).update({
            Status: `${type} File Uploaded`,
            RunWF: "Yes",
        });

        notification.success({
            message: "Success",
            description: `${type} file uploaded successfully.`,
        });
    } catch (error) {
        console.error(`Error uploading ${type} file:`, error);
        notification.error({
            message: "Error",
            description: `Failed to upload ${type} file. Please try again.`,
        });
    }
};

  useEffect(() => {
    if (!visible) {
      form.resetFields();

      setFaicaFiles([]);
      setMopFiles([]);

      setLoadingFaicaFiles(true);
      setLoadingMopFiles(true);
    }
  }, [visible, form]);

  const fetchUploadedFiles = async (): Promise<void> => {
    if (!productId) return;
    try {
      // setLoadingFiles(true);
      // const folderPath = "ArtworkLibrary/CIBRC Files"; // Example folder path
      // const files = await fetchFilesFromFolder("https://piind.sharepoint.com/sites/AppDev/AMS", folderPath, productId);
      // setFiles(files);
    } catch (error) {
      console.error("Error fetching uploaded files:", error);
    } finally {
      // setLoadingFiles(false);
    }
  };

  const fetchFaicaFiles = async (): Promise<void> => {
    if (!productId) return;
    try {
      setLoadingFaicaFiles(true);
      const files = await sp.web
        .getFolderByServerRelativeUrl("ArtworkLibrary/FAICA")
        .files.select("Name", "ServerRelativeUrl", "UniqueId")
        .expand("ListItemAllFields")
        .filter(`ListItemAllFields/DocID eq ${productId}`)
        .get();
      setFaicaFiles(files);
    } catch (error) {
      console.error("Error fetching FAICA files:", error);
    } finally {
      setLoadingFaicaFiles(false);
    }
  };

  const fetchMopFiles = async (): Promise<void> => {
    if (!productId) return;
    try {
      setLoadingMopFiles(true);
      const files = await sp.web
        .getFolderByServerRelativeUrl("ArtworkLibrary/MOP")
        .files.select("Name", "ServerRelativeUrl", "UniqueId")
        .expand("ListItemAllFields")
        .filter(`ListItemAllFields/DocID eq ${productId}`)
        .get();
      setMopFiles(files);
    } catch (error) {
      console.error("Error fetching MOP files:", error);
    } finally {
      setLoadingMopFiles(false);
    }
  };

  // Helper for file table columns
  const fileColumns = [
    {
      title: "File Name",
      dataIndex: "Name",
      key: "Name",
      render: (text: string, record: any) => (
        <a
          href={record.ServerRelativeUrl}
          target="_blank"
          rel="noopener noreferrer"
          style={{ color: "#1964af", fontWeight: 500 }}
        >
          {text}
        </a>
      ),
    },
    {
      title: "Download",
      key: "Download",
      render: (_: any, record: any) => (
        <Button
          type="primary"
          icon={<DownloadOutlined />}
          onClick={() => window.open(record.ServerRelativeUrl, "_blank")}
        >
          Download
        </Button>
      ),
    },
  ];

  React.useEffect(() => {
    fetchUploadedFiles().catch((error) =>
      console.error("Error in fetchUploadedFiles:", error)
    );
  }, [productId]);

  useEffect(() => {
    if (visible) {
      fetchFaicaFiles().catch((error) =>
        console.error("Error in fetchFaicaFiles:", error)
      );
      fetchMopFiles().catch((error) =>
        console.error("Error in fetchMopFiles:", error)
      );
    }
  }, [visible, productId]);

  React.useEffect(() => {
    form.setFieldsValue({
      fgCode: initialFGCode,
      boxText: initialBOM,
      brandName: initialBrandName,
    });
  }, [initialFGCode, initialBOM, initialBrandName, form]);

  // Fetch approval status and remarks for Facia and MOP
  useEffect(() => {
    const fetchFileStatuses = async (): Promise<void> => {
      if (!productId) return;
      try {
        // Fetch Facia file status
        const faciaFiles = await sp.web
          .getFolderByServerRelativeUrl("ArtworkLibrary/FAICA")
          .files.select(
            "UniqueId",
            "ListItemAllFields/DocID",
            "ListItemAllFields/Status",
            "ListItemAllFields/Remark"
          )
          .expand("ListItemAllFields")
          .filter(`ListItemAllFields/DocID eq ${productId}`)
          .get();
        if (faciaFiles.length > 0) {
          const faciaFile: any = faciaFiles[0];
          setFaciaStatus(faciaFile.ListItemAllFields?.Status || "Pending");
          setFaciaRemark(faciaFile.ListItemAllFields?.Remark || "");
        } else {
          setFaciaStatus(null);
          setFaciaRemark("");
        }
        // Fetch MOP file status
        const mopFiles = await sp.web
          .getFolderByServerRelativeUrl("ArtworkLibrary/MOP")
          .files.select(
            "UniqueId",
            "ListItemAllFields/DocID",
            "ListItemAllFields/Status",
            "ListItemAllFields/Remark"
          )
          .expand("ListItemAllFields")
          .filter(`ListItemAllFields/DocID eq ${productId}`)
          .get();
        if (mopFiles.length > 0) {
          const mopFile: any = mopFiles[0];
          setMopStatus(mopFile.ListItemAllFields?.Status || "Pending");
          setMopRemark(mopFile.ListItemAllFields?.Remark || "");
        } else {
          setMopStatus(null);
          setMopRemark("");
        }
      } catch {
        setFaciaStatus(null);
        setMopStatus(null);
        setFaciaRemark("");
        setMopRemark("");
      }
    };
    fetchFileStatuses();
  }, [productId, isFaciaAvailable, isMopAvailable]);

  const handleFinish = async (values: Record<string, any>): Promise<void> => {
    if (!productId) {
      notification.error({
        message: "Error",
        description: "Product ID is missing. Cannot update PM CM Task.",
      });
      return;
    }

    try {
      const listName = globalVariables.listName_Artwork; // Replace with your list name

      const metadata = {
        FGCode: values.fgCode,
        BOM: values.boxText,
        BrandName: values.brandName,
      };

      await sp.web.lists
        .getByTitle(listName)
        .items.getById(productId)
        .update(metadata);

      notification.success({
        message: "Success",
        description: "PM CM Task updated successfully.",
      });
    } catch (error) {
      console.error("Error updating PM CM Task:", error);
      notification.error({
        message: "Error",
        description: "Failed to update PM CM Task. Please try again.",
      });
    }
  };

  const renderFileSection = (
    title: string,
    status: "Approved" | "Rejected" | "Pending" | null,
    remark: string,
    files: any[],
    loading: boolean,
    uploadHandler: (file: File) => void
  ) => (
    <div
      style={{
        marginBottom: "16px",
        padding: "16px",
        border: "1px solid #e8e8e8",
        borderRadius: "8px",
        backgroundColor: "#f9f9f9",
      }}
    >
      <h4 style={{ color: "#1890ff", marginBottom: "8px" }}>{title}</h4>
      {status === "Rejected" && (
        <div style={{ marginBottom: 8 }}>
          <span style={{ color: "red", fontWeight: "bold" }}>Rejected</span>
          {remark && (
            <div>
              <b>Remark:</b> {remark}
            </div>
          )}
        </div>
      )}
      {status === "Approved" && (
        <div style={{ marginBottom: 8 }}>
          <span style={{ color: "green", fontWeight: "bold" }}>Approved</span>
        </div>
      )}
      <Form.Item label={`Upload ${title} File`} name={`upload${title}`}>
        <Upload
          beforeUpload={(file) => {
            uploadHandler(file);
            return false;
          }}
          showUploadList={false}
        >
          <Button icon={<UploadOutlined />} disabled={status === "Approved"}>
            Upload {title}
          </Button>
        </Upload>
      </Form.Item>
      <div style={{ marginTop: "16px" }}>
        {loading ? (
          <Spin size="large" />
        ) : (
          <Table
            dataSource={files}
            columns={fileColumns}
            rowKey="UniqueId"
            pagination={false}
            bordered
            locale={{ emptyText: `No ${title} files attached.` }}
            size="small"
          />
        )}
      </div>
    </div>
  );

  return (
    <Form layout="vertical" form={form} onFinish={handleFinish}>
      <Row gutter={16}>
        <Col span={12}>
          <Form.Item
            label="Brand Name"
            name="brandName"
            rules={[
              { required: true, message: "Please enter the brand name!" },
            ]}
          >
            <Input
              placeholder="Enter Brand Name"
              disabled={currentStage > 2 && !isOwner}
            />
          </Form.Item>
        </Col>
        <Col span={12}>
          <Form.Item
            label="FG Code"
            name="fgCode"
            rules={[{ required: true, message: "Please enter the FG Code!" }]}
          >
            <Input
              placeholder="Enter FG Code"
              disabled={currentStage > 2 && !isOwner}
            />
          </Form.Item>
        </Col>
      </Row>
      <Row gutter={16}>
        <Col span={12}>
          <Form.Item
            label="BOM"
            name="boxText"
            rules={[{ required: true, message: "Please enter the Box Text!" }]}
          >
            <Input
              placeholder="Enter Box Text"
              disabled={currentStage > 2 && !isOwner}
            />
          </Form.Item>
        </Col>
      </Row>

      <Row gutter={16}>
        <Col span={12}>
          {renderFileSection(
            "Facia",
            faciaStatus,
            faciaRemark,
            faicaFiles,
            loadingFaicaFiles,
            (file) => handleFileUpload(file, "FAICA", productId)
          )}
        </Col>
        <Col span={12}>
          {renderFileSection(
            "MOP",
            mopStatus,
            mopRemark,
            mopFiles,
            loadingMopFiles,
            (file) => handleFileUpload(file, "MOP", productId)
          )}
        </Col>
      </Row>

      <Button
        type="primary"
        htmlType="submit"
        className={styles.submitButton}
        style={{ marginTop: "16px" }}
      >
        Submit PM CM Task
      </Button>
    </Form>
  );
};

export default PMCMTask;
         
