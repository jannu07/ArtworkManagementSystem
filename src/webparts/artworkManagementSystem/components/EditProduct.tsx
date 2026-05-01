/* eslint-disable @rushstack/no-new-null */
/* eslint-disable @typescript-eslint/no-explicit-any */
import * as React  from "react";
import { useEffect, useState } from "react";
import {
  Drawer,
  Form,
  Select,
  Input,
  DatePicker,
  Button,
  Row,
  Col,
  notification,
  Spin,
  Steps,
  Table,
} from "antd";
// import type { UploadFile } from "antd/es/upload/interface";
import {  FileOutlined, DownloadOutlined } from "@ant-design/icons";
import { getSharePointItems, updateSharePointItem } from "../Services/SharepointListServies";
import { globalVariables, listURL } from "../Utils/globalVariable";
import { sp } from "@pnp/sp/presets/all";
import * as moment from "moment";
import { useLoading } from "../contexts/LoadingContext"; 
import PMCMTask from "./PMCMTask/PMCMTask";
import QCTask from "./QCTask/QCTask"; // <-- Add this import
// import MarketingServicesTask from "./MarketingServices/MarketingServicesTask";

const { Option } = Select;
const { Step } = Steps;

interface EditProductProps {
  visible: boolean;
  onClose: () => void;
  itemId: number | null;
}

const EditProduct: React.FC<EditProductProps> = ({ visible, onClose, itemId }) => {
  const { setLoading } = useLoading();
  const [form] = Form.useForm();
  const [registrationTypes, setRegistrationTypes] = useState<string[]>([]);
  const [registrationCategories, setRegistrationCategories] = useState<string[]>([]);
  const [productTypes, setProductTypes] = useState<string[]>([]);
  const [currentStage, setCurrentStage] = useState<number>(1);
  const [isOwner, setIsOwner] = useState<boolean>(false);

  // New states for separate file categories
  const [cibrcFiles, setCibrcFiles] = useState<any[]>([]);
  const [faicaFiles, setFaicaFiles] = useState<any[]>([]);
  const [mopFiles, setMopFiles] = useState<any[]>([]);
  const [loadingCibrcFiles, setLoadingCibrcFiles] = useState<boolean>(true);
  // const [loadingFaicaFiles, setLoadingFaicaFiles] = useState<boolean>(true);
  // const [loadingMopFiles, setLoadingMopFiles] = useState<boolean>(true);
  const [isFaicaApproved, setIsFaicaApproved] = useState(false);

  const steps = [
    { title: "Product Details" },
    { title: "PM, CM Task" },
    { title: "QC Task" },
    ...(isFaicaApproved ? [{ title: "Marketing Services" }] : []),
  ];

  // Check user group and FAICA approval
  useEffect(() => {
    
    const checkMarketingServiceMember = async (): Promise<void> => {
      // This function is no longer needed since isMarketingServiceMember is removed.
      // If you need to check for marketing service membership in the future, implement logic here.
    };
    const checkFaicaApproved = async (): Promise<void> => {
      if (!itemId) return;
      const faicaFiles = await sp.web
        .getFolderByServerRelativeUrl("ArtworkLibrary/FAICA")
        .files.select("ListItemAllFields/DocID", "ListItemAllFields/Status")
        .expand("ListItemAllFields")
        .filter(`ListItemAllFields/DocID eq ${itemId}`)
        .get();
      setIsFaicaApproved(faicaFiles.some(f => (f as any).ListItemAllFields?.Status === "Approved"));
    };

    if (visible) {
      checkMarketingServiceMember().catch((error) =>
        notification.error({ message: "Error", description: "Failed to upload Specification." })
      );
      checkFaicaApproved().catch((error) =>
        notification.error({ message: "Error", description: "Failed to check FAICA approval." })
      );
    }
  }, [visible, itemId]);


  // Fetch Registration Types and Categories from SharePoint List
  const fetchRegistrationData = async (): Promise<void> => {
    try {
      const siteUrl = listURL.dev_Artwork;
      const listName = "Registration List";

      const items = await getSharePointItems(siteUrl, listName);

      const types = items
        .filter((item) => item.RegistrationType === "Type")
        .map((item) => item.Title);

      const categories = items
        .filter((item) => item.RegistrationType === "Category")
        .map((item) => item.Title);

      setRegistrationTypes(types);
      setRegistrationCategories(categories);
    } catch (error) {
      console.error("Error fetching registration data:", error);
    }
  };

  // Fetch Product Types from SharePoint List
  const fetchProductTypes = async (): Promise<void> => {
    try {
      const siteUrl = listURL.dev_Artwork;
      const listName = "Product Type";

      const items = await getSharePointItems(siteUrl, listName);

      const types = items.map((item) => item.Title);

      setProductTypes(types);
    } catch (error) {
      console.error("Error fetching product types:", error);
    }
  };

  // Fetch item details and prefill the form
  const fetchItemDetails = async (): Promise<void> => {
    if (!itemId) return;
    try {
      setLoading(true);
      const siteUrl = listURL.dev_Artwork;
      const listName = globalVariables.listName_Artwork;

      sp.setup({
        sp: {
          baseUrl: siteUrl,
        },
      });

      try {
        const item = await sp.web.lists.getByTitle(listName).items.getById(itemId).get();
        form.setFieldsValue({
          productName: item.Title,
          registrationType: item.RegistrationType,
          registrationCategory: item.RegistrationCategory,
          productType: item.ProductType,
          cropLabelPesto: item.CropLabel_x002f_Pesto,
          rcNumber: item.RCNumber,
          agendaNo: item.AgendaNo_x002e_,
          date: item.Date ? moment(item.Date) : null,
          factoryAddress: item.FactoryAddress,
          cibCertificateNo: item.CIBCertificateNo_x002e_,
          certificateDate: item.CertificateDate ? moment(item.CertificateDate) : null,
          FGCode: item.FGCode,
          BOM: item.BOM,
          BrandName: item.BrandName,
          MOP: item.MOP,
        });
      } catch (error) {
        console.error("Error fetching item details:", error);
      }
    } catch (error) {
      console.error("Error fetching item details:", error);
    } finally {
      setLoading(false); 
    }
  };

  // Fetch files for each folder separately
  const fetchCibrcFiles = async (): Promise<void> => {
    if (!itemId) return;
    try {
      setLoadingCibrcFiles(true);
      const files = await sp.web
        .getFolderByServerRelativeUrl("ArtworkLibrary/CIBRC Files")
        .files.select("Name", "ServerRelativeUrl", "UniqueId")
        .expand("ListItemAllFields")
        .filter(`ListItemAllFields/DocID eq ${itemId}`)
        .get();
      setCibrcFiles(files);
    } catch (error) {
      console.error("Error fetching CIBRC files:", error);
    } finally {
      setLoadingCibrcFiles(false);
    }
  };

  // const fetchFaicaFiles = async (): Promise<void> => {
  //   if (!itemId) return;
  //   try {
  //     setLoadingFaicaFiles(true);
  //     const files = await sp.web
  //       .getFolderByServerRelativeUrl("ArtworkLibrary/FAICA")
  //       .files.select("Name", "ServerRelativeUrl", "UniqueId")
  //       .expand("ListItemAllFields")
  //       .filter(`ListItemAllFields/DocID eq ${itemId}`)
  //       .get();
  //     setFaicaFiles(files);
  //   } catch (error) {
  //     console.error("Error fetching FAICA files:", error);
  //   } finally {
  //     setLoadingFaicaFiles(false);
  //   }
  // };

  // const fetchMopFiles = async (): Promise<void> => {
  //   if (!itemId) return;
  //   try {
  //     setLoadingMopFiles(true);
  //     const files = await sp.web
  //       .getFolderByServerRelativeUrl("ArtworkLibrary/MOP")
  //       .files.select("Name", "ServerRelativeUrl", "UniqueId")
  //       .expand("ListItemAllFields")
  //       .filter(`ListItemAllFields/DocID eq ${itemId}`)
  //       .get();
  //     setMopFiles(files);
  //   } catch (error) {
  //     console.error("Error fetching MOP files:", error);
  //   } finally {
  //     setLoadingMopFiles(false);
  //   }
  // };

  // Fetch user group and current stage
  useEffect(() => {
    const fetchUserAndStage = async (): Promise<void> => {
      try {
        const groups = await sp.web.currentUser.groups();
        const isPMCMMember = groups.some((group) => group.Title === "PM_CM_Member");
        const isOwnerGroup = groups.some((group) => group.Title === "Artwork Management System Owners");

        setCurrentUserGroup(isPMCMMember ? "PM_CM_Member" : null); // Set group if user is in PM_CM_Member
        setIsOwner(isOwnerGroup); // Set owner state

        if (itemId) {
          const item = await sp.web.lists.getByTitle(globalVariables.listName_Artwork)
            .items.getById(itemId)
            .select("CurrentStage")
            .get();
          setCurrentStage(item.CurrentStage || 1);
        }
      } catch (error) {
        console.error("Error fetching user group or stage:", error);
      }
    };

    fetchUserAndStage().catch((error) => console.error("Error in fetchUserAndStage:", error));
  }, [itemId]);

  useEffect(() => {
    fetchRegistrationData().catch((error) =>
      console.error("Error in fetchRegistrationData:", error)
    );
    fetchProductTypes().catch((error) =>
      console.error("Error in fetchProductTypes:", error)
    );
    if (visible) {
      fetchItemDetails().catch((error) =>
        console.error("Error in fetchItemDetails:", error)
      );
      fetchCibrcFiles().catch((error) =>
        console.error("Error in fetchCibrcFiles:", error)
      );
      // fetchFaicaFiles().catch((error) =>
      //   console.error("Error in fetchFaicaFiles:", error)
      // );
      // fetchMopFiles().catch((error) =>
      //   console.error("Error in fetchMopFiles:", error)
      // );
    }
  }, [visible, itemId]);

  // Reset form and file states when opening/closing drawer
  useEffect(() => {
    if (!visible) {
      form.resetFields();
      setCibrcFiles([]);
      setFaicaFiles([]);
      setMopFiles([]);
      setLoadingCibrcFiles(true);
      // setLoadingFaicaFiles(true);
      // setLoadingMopFiles(true);
    }
  }, [visible, form]);

  // Fetch item details and files in sequence when drawer opens or currentStage changes
  useEffect(() => {
    if (visible && itemId) {
      (async () => {
        await fetchItemDetails();
        await Promise.all([
          fetchCibrcFiles(),
          // fetchFaicaFiles(),
          // fetchMopFiles(),
        ]);
      })().catch((error) => {
        console.error("Error in sequential fetch:", error);
      });
    }
  }, [visible, itemId, currentStage]); // <-- add currentStage as dependency

  const handleSubmit = async (values: Record<string, any>): Promise<void> => {
    try {
      setLoading(true);

      const siteUrl = listURL.dev_Artwork;
      const listName = globalVariables.listName_Artwork;

      const metadata = {
        Title: values.productName,
        RegistrationType: values.registrationType,
        RegistrationCategory: values.registrationCategory,
        ProductType: values.productType,
        FactoryAddress: values.factoryAddress,
        CIBCertificateNo_x002e_: values.cibCertificateNo,
        CertificateDate: values.certificateDate ? values.certificateDate.toISOString() : null,
      };

      if (itemId) {
        // Update existing item
        await updateSharePointItem(siteUrl, listName, itemId, metadata);
        notification.success({
          message: "Success",
          description: "Product updated successfully.",
        });
      } else {
        notification.error({
          message: "Error",
          description: "Item ID is missing. Cannot update the product.",
        });
      }
    } catch (error) {
      console.error("Error submitting product:", error);
      notification.error({
        message: "Error",
        description: "There was an error updating the product. Please try again.",
      });
    } finally {
      setLoading(false);
    }
  };

  const handleStageTransition = async (): Promise<void> => {
    if (!itemId) return;
    try {
      await sp.web.lists.getByTitle(globalVariables.listName_Artwork)
        .items.getById(itemId)
        .update({ CurrentStage: currentStage + 1 });
      setCurrentStage(currentStage + 1);
      notification.success({
        message: "Stage Updated",
        description: `Moved to Stage ${currentStage + 1}.`,
      });
    } catch (error) {
      console.error("Error updating stage:", error);
    }
  };

  // Helper for file table columns
  const fileColumns = [
    {
      title: "File Name",
      dataIndex: "Name",
      key: "Name",
      render: (text: string, record: any) => (
        <a href={record.ServerRelativeUrl} target="_blank" rel="noopener noreferrer" style={{ color: "#1964af", fontWeight: 500 }}>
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

  // Helper to check if all required fields and files are available
  const isPMCMComplete = React.useMemo(() => {
    // Check if BrandName, FGCode, BOM are filled
    const values = form.getFieldsValue();
    const hasBrandName = !!values.BrandName && values.BrandName.trim() !== "";
    const hasFGCode = !!values.FGCode && values.FGCode.trim() !== "";
    const hasBOM = !!values.BOM && values.BOM.trim() !== "";
    // Check if at least one FAICA and one MOP file are present
    const hasFaicaFile = faicaFiles.length > 0;
    const hasMopFile = mopFiles.length > 0;
    return hasBrandName && hasFGCode && hasBOM && hasFaicaFile && hasMopFile;
  }, [form, faicaFiles, mopFiles]);

  // Automatically move to stage 3 if all PMCM requirements are met
  useEffect(() => {
    if (currentStage === 2 && isPMCMComplete) {
      setCurrentStage(3);
      // Optionally update SharePoint as well
      if (itemId) {
        sp.web.lists.getByTitle(globalVariables.listName_Artwork)
          .items.getById(itemId)
          .update({ CurrentStage: 3 })
          .catch((error) => console.error("Error updating stage to 3:", error));
      }
    }
  }, [isPMCMComplete, currentStage, itemId]);

  return (
    <Drawer
      title="Edit Product"
      width={2000}
      onClose={onClose}
      visible={visible}
      bodyStyle={{ paddingBottom: 80 }}
      destroyOnClose
    >
      <Steps current={currentStage - 1} onChange={(step) => setCurrentStage(step + 1)} style={{ marginBottom: "24px" }}>
        {steps.map((step, idx) => (
          <Step key={idx} title={step.title} />
        ))}
      </Steps>

      {/* Product Details Tab: Only CIBRC Files */}
      {currentStage === 1 && (
        <Form layout="vertical" form={form} onFinish={handleSubmit}>
          <Row gutter={16}>
            <Col span={12}>
              <Form.Item
                label="Registration Type"
                name="registrationType"
                rules={[{ required: true, message: "Please select a registration type!" }]}
              >
                <Select placeholder="Select Registration Type" disabled={currentStage > 1 && !isOwner}>
                  {registrationTypes.map((type) => (
                    <Option key={type} value={type}>
                      {type}
                    </Option>
                  ))}
                </Select>
              </Form.Item>
            </Col>
            <Col span={12}>
              <Form.Item
                label="Registration Category"
                name="registrationCategory"
                rules={[{ required: true, message: "Please select a registration category!" }]}
              >
                <Select placeholder="Select Registration Category" disabled={currentStage > 1 && !isOwner}>
                  {registrationCategories.map((category) => (
                    <Option key={category} value={category}>
                      {category}
                    </Option>
                  ))}
                </Select>
              </Form.Item>
            </Col>
          </Row>
          <Row gutter={16}>
            <Col span={12}>
              <Form.Item
                label="Product Type"
                name="productType"
                rules={[{ required: true, message: "Please select a product type!" }]}
              >
                <Select placeholder="Select Product Type">
                  {productTypes.map((type) => (
                    <Option key={type} value={type}>
                      {type}
                    </Option>
                  ))}
                </Select>
              </Form.Item>
            </Col>
            <Col span={12}>
              <Form.Item
                label="Product Name"
                name="productName"
                rules={[{ required: true, message: "Please enter the product name!" }]}
              >
                <Input placeholder="Enter Product Name" />
              </Form.Item>
            </Col>
          </Row>

          <Row gutter={16}>
            <Col span={12}>
              <Form.Item
                label="Manufactured/Imported By"
                name="manufacturedBy"
                rules={[{ required: true, message: "Please enter the manufacturer name!" }]}
              >
                <Input placeholder="Enter Manufacturer Name" />
              </Form.Item>
            </Col>
            <Col span={12}>
              <Form.Item
                label="Marketed By"
                name="marketedBy"
                rules={[{ required: true, message: "Please enter the marketer name!" }]}
              >
                <Input placeholder="Enter Marketer Name" />
              </Form.Item>
            </Col>
          </Row>
          <Row gutter={16}>
            <Col span={12}>
              <Form.Item
                label="Factory Address"
                name="factoryAddress"
                rules={[{ required: true, message: "Please enter the factory address!" }]}
              >
                <Input placeholder="Enter Factory Address" />
              </Form.Item>
            </Col>
            <Col span={12}>
              <Form.Item
                label="CIB Certificate No."
                name="cibCertificateNo"
                rules={[{ required: true, message: "Please enter the CIB Certificate No!" }]}
              >
                <Input placeholder="Enter CIB Certificate No." />
              </Form.Item>
            </Col>
          </Row>
          <Row gutter={16}>
            <Col span={12}>
              <Form.Item
                label="Certificate Date"
                name="certificateDate"
                rules={[{ required: true, message: "Please select the certificate date!" }]}
              >
                <DatePicker style={{ width: "100%" }} />
              </Form.Item>
            </Col>
            <Col span={12}>
              <Form.Item>
                <div style={{ display: "flex", alignItems: "center", marginBottom: "16px" }}>
                  <FileOutlined style={{ fontSize: "24px", marginRight: "8px", color: "#1890ff" }} />
                  <h3 style={{ margin: 0 }}>CIBRC Files</h3>
                </div>
                {loadingCibrcFiles ? (
                  <Spin size="large" />
                ) : (
                  <Table
                    dataSource={cibrcFiles}
                    columns={fileColumns}
                    rowKey="UniqueId"
                    pagination={false}
                    bordered
                    locale={{ emptyText: "No CIBRC files attached." }}
                    size="small"
                  />
                )}
              </Form.Item>
            </Col>
          </Row>
          
        </Form>
      )}

      {/* PM, CM Task Tab: Only FAICA and MOP Files */}
      {(currentStage === 2 || currentStage === 3) && (
        <>
          {currentStage === 2 && (
            <PMCMTask
              currentStage={currentStage}
              isOwner={isOwner}
              isFaciaAvailable={faicaFiles.length > 0}
              isMopAvailable={mopFiles.length > 0}
              productId={itemId === null ? undefined : itemId}
              initialFGCode={form.getFieldValue("FGCode") || ""}
              initialBrandName={form.getFieldValue("BrandName") || ""}
              initialBOM={form.getFieldValue("BOM") || ""}
              visible={visible}
            />
          )}

        </>
      )}

      {/* QC Task Tab */}
      {currentStage === 3 && (
        <QCTask productId={itemId === null ? undefined : itemId} />
      )}

      {/* Transition Button: Only show if not owner, not at stage 3, and PMCM is not complete */}
      {!isOwner && currentStage < 3 && !isPMCMComplete && (
        <Button
          type="primary"
          onClick={handleStageTransition}
          style={{ marginTop: "16px" }}
        >
          Move to Next Stage
        </Button>
      )}
      {/* Marketing Services Task Tab
      {currentStage === 4 && (
        <MarketingServicesTask productId={itemId === null ? undefined : itemId} />
      )} */}

    </Drawer>
  );
};

export default EditProduct;
function setCurrentUserGroup(arg0: string | null): void {
  throw new Error("Function not implemented.");
}

