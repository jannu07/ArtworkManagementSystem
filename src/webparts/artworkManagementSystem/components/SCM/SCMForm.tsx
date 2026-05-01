/* eslint-disable @typescript-eslint/no-explicit-any */
/* eslint-disable @typescript-eslint/explicit-function-return-type */
/* eslint-disable @typescript-eslint/no-unused-vars */
/* eslint-disable @typescript-eslint/no-floating-promises  */

import * as React from "react";
import { useState, useEffect } from "react";
import {
  Form,
  Input,
  Select,
  Table,
  Button,
  Row,
  Col,
  notification,
  Checkbox,
} from "antd";
import { sp } from "@pnp/sp/presets/all";
import { globalVariables, listURL } from "../../Utils/globalVariable";
import { CheckboxChangeEvent } from "antd/es/checkbox";

sp.setup({
  sp: {
    baseUrl: listURL.dev_Artwork, // Use the correct site URL
  },
});

const { Option } = Select;

interface SCMFormProps {
  productId: number | undefined;
  initialValues?: {
    productCategories: string;
    productName: string;
    mopPackSize: string;
    // packingMaterialCategories?: string[];
    supplierName?: string;
    supplierEmail?: string;
  };
}

const SCMForm: React.FC<SCMFormProps> = ({ initialValues, productId }) => {
  // const [packingMaterialCategories] = useState([
  //   "BOP TAPE",
  //   "LABEL",
  //   "LDPE SHRINK",
  //   "LEAFLET",
  //   "MONOCARTON",
  //   "NECK TIE",
  //   "POUCH",
  //   "SHIPPER BOX",
  //   "SHIPPER LABEL",
  // ]);
  const [form] = Form.useForm();
  // const [supplierNameOptions, setSupplierNameOptions] = useState<
  //   { name: string; email: string }[]
  // >([]);
  // const [selectedSupplierEmail, setSelectedSupplierEmail] =
  //   useState<string>("");

  const vendorList = "Vendor List";

  const [packagingFiles, setPackagingFiles] = useState<any[]>([]);
  const [pendingUploads, setPendingUploads] = useState<any[]>([]);
  const [packingMaterialOptions, setPackingMaterialOptions] = useState<
    string[]
  >([]);
  const [supplierOptionsByMaterial, setSupplierOptionsByMaterial] = useState<{
    [key: string]: { name: string; email: string }[];
  }>({});
  const [selectedRowKeys, setSelectedRowKeys] = useState<string[]>([]);

  // useEffect(() => {
  //   if (initialValues) {
  //     form.setFieldsValue(initialValues);
  //     setSelectedSupplierEmail(initialValues.supplierEmail || "");
  //   }
  // }, [initialValues]);

  // const fetchSuppliers = async (category: string) => {
  //   try {
  //     const listName = "Vendor List";

  //     const items = await sp.web.lists
  //       .getByTitle(listName)
  //       .items.filter(`PackingMaterialCategory eq '${category}'`)
  //       .select("SupplierName, SupplierEmail") // Ensure SupplierName is included in the query
  //       .get();

  //     if (items.length === 0) {
  //       notification.warning({
  //         message: "No Suppliers Found",
  //         description: `No suppliers found for the selected category: ${category}.`,
  //       });
  //     }

  //     setSupplierNameOptions(
  //       items.map((item) => ({
  //         name: item.SupplierName || "Unknown Supplier", // Default to "Unknown Supplier" if empty
  //         email: item.SupplierEmail || "No Email", // Default to "No Email" if empty
  //       }))
  //     );
  //   } catch (error) {
  //     console.error("Error fetching suppliers:", error);
  //     notification.error({
  //       message: "Error",
  //       description: "Failed to fetch suppliers. Please try again.",
  //     });
  //   }
  // };

  // const handleCategoryChange = (category: string) => {
  //   fetchSuppliers(category).catch((error) =>
  //     console.error("Error in fetchSuppliers:", error)
  //   );
  // };

  // const handleSupplierNameChange = (supplierName: string) => {
  //   const selectedSupplier = supplierNameOptions.find(
  //     (supplier) => supplier.name === supplierName
  //   );
  //   if (selectedSupplier) {
  //     setSelectedSupplierEmail(selectedSupplier.email); // Automatically set the email
  //     form.setFieldsValue({ supplierEmail: selectedSupplier.email });
  //   } else {
  //     setSelectedSupplierEmail(""); // Reset email if no match is found
  //     form.setFieldsValue({ supplierEmail: "" });
  //   }
  // };

  const handleSubmit = async (values: any): Promise<void> => {
    const tableData =
      pendingUploads.length > 0 ? pendingUploads : packagingFiles;
    const selectedRows = tableData.filter((row) =>
      selectedRowKeys.includes(row.key)
    );

    if (selectedRows.length === 0) {
      notification.error({
        message: "Validation Error",
        description: "Please select at least one row to submit.",
      });
      return;
    }

    const missingSupplierRows = selectedRows.filter(
      (row) =>
        row.SCMStatus === "Open" &&
        (!row.supplierName || row.supplierName.trim() === "")
    );
    if (missingSupplierRows.length > 0) {
      notification.error({
        message: "Validation Error",
        description:
          "Supplier Name is required for every selected row. Please fill all Supplier Names before submitting.",
      });
      return;
    }
    if (!productId) {
      notification.error({
        message: "Error",
        description: "Product ID is missing. Cannot update SCM Task.",
      });
      return;
    }
    // Collect all supplier names and emails from selected rows
    const allSupplierNames = selectedRows
      .map((row) => row.supplierName)
      .join(",");
    const allSupplierEmails = selectedRows
      .map((row) => row.supplierEmail)
      .join(";");
    console.log("All Supplier Names:", allSupplierNames);
    console.log("All Supplier Emails:", allSupplierEmails);

    try {
      const listName = globalVariables.listName_Artwork;
      const metadata = {
        SupplierEmail: allSupplierEmails,
        RunWF: "Yes",
        Status: "Sent to Supplier for Packaging Artwork", // Updated status
        isExternal: "Yes",
      };

      await sp.web.lists
        .getByTitle(listName)
        .items.getById(productId)
        .update(metadata);

      // Update Artwork_Libaray documents for each selected row
      for (const row of selectedRows) {
        console.log("row------", row);
        console.log(
          "globalVariables.Artwork_Libaray----",
          globalVariables.Artwork_Libaray
        );

        try {
          await sp.web
            .getFileByServerRelativeUrl(row.fileUrl)
            .getItem()
            .then((item) =>
              item.update({
                SupplierName: row.supplierName,
                SupplierEmail: row.supplierEmail,
                SCMStatus: "Approval for Artwork file",
                isExternal: "Yes",
              })
            );
        } catch (err) {
          console.error(
            `Error updating Artwork_Libaray for ID ${row.ID}:`,
            err
          );
        }
      }

      notification.success({
        message: "Success",
        description: "Data submitted successfully!!",
      });
    } catch (error) {
      console.error("Error submitting SCM data:", error);
      notification.error({
        message: "Error",
        description: "Failed to submit SCM data. Please try again.",
      });
    }
  };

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
    try {
      const files = await sp.web
        .getFolderByServerRelativeUrl("ArtworkLibrary/PackagingArtwork")
        .files.select(
          "Name",
          "ServerRelativeUrl",
          "UniqueId",
          "ListItemAllFields/ID",
          "ListItemAllFields/DocID",
          "ListItemAllFields/Status",
          "ListItemAllFields/Remark",
          "ListItemAllFields/packingMaterial",

          "ListItemAllFields/SupplierName",
          "ListItemAllFields/SupplierEmail",
          "ListItemAllFields/SCMStatus"
        )
        .expand("ListItemAllFields")
        .filter(`ListItemAllFields/DocID eq ${productId}`)
        .get();

      const formattedFiles = files.map((file: any) => ({
        key: file.UniqueId,
        ID: file.ListItemAllFields.ID,
        DocID: file.ListItemAllFields.DocID,
        packingMaterial: file.ListItemAllFields.packingMaterial,
        fileName: file.Name,
        fileUrl: file.ServerRelativeUrl,
        status: file.ListItemAllFields.Status || "Pending",
        remark: file.ListItemAllFields.Remark || "",
        supplierName: file.ListItemAllFields.SupplierName,
        supplierEmail: file.ListItemAllFields.SupplierEmail,
        SCMStatus: file.ListItemAllFields.SCMStatus,
      }));
      console.log("Formatted Packaging Files:", formattedFiles);
      console.log("Packaging Files:", files);

      setPackagingFiles(formattedFiles);
      // Initialize pendingUploads if empty
      setPendingUploads((prev) => (prev.length === 0 ? formattedFiles : prev));
    } catch (error) {
      console.error("Error fetching packaging files:", error);
      notification.error({
        message: "Error",
        description: "Failed to fetch packaging files. Please try again.",
      });
    } finally {
      // setLoading(false);
    }
  };

  useEffect(() => {
    fetchPackingMaterials().catch((error) =>
      console.error("Error in fetchPackingMaterials:", error)
    );
    fetchPackagingFiles().catch((error) =>
      console.error("Error in fetchPackagingFiles:", error)
    );
  }, [productId]);

  //---- Fetch suppliers for each packing material in table rows ---//
  useEffect(() => {
    const fetchSuppliersForRows = async () => {
      const materials = (
        pendingUploads.length > 0 ? pendingUploads : packagingFiles
      ).map((row) => row.packingMaterial);
      const uniqueMaterials = Array.from(new Set(materials.filter(Boolean)));
      const options: { [key: string]: { name: string; email: string }[] } = {};
      for (const material of uniqueMaterials) {
        try {
          const items = await sp.web.lists
            .getByTitle(vendorList)
            .items.filter(`PackingMaterialCategory eq '${material}'`)
            .select("SupplierName , SupplierEmail")
            .get();

          console.log(`Fetched suppliers for material ${material}:`, items);

          options[material] = items.map((item) => ({
            name: item.SupplierName || "Unknown Supplier",
            email: item.SupplierEmail || "No Email",
          }));
        } catch (error) {
          options[material] = [];
        }
      }
      setSupplierOptionsByMaterial(options);
    };
    fetchSuppliersForRows();
  }, [pendingUploads, packagingFiles]);

  //----- Update supplier email when supplier name changes in table row ---//
  const handleSupplierNameChange = (
    rowKey: string,
    supplierName: string,
    packingMaterial: string
  ) => {
    const supplier = supplierOptionsByMaterial[packingMaterial]?.find(
      (s) => s.name === supplierName
    );
    const updatedUploads = pendingUploads.map((upload) =>
      upload.key === rowKey
        ? {
            ...upload,
            supplierName,
            supplierEmail: supplier ? supplier.email : "",
          }
        : upload
    );
    console.log(
      {
        rowKey,
        supplierName,
        packingMaterial,
        supplier,
        updatedUploads,
      },
      "handleSupplierNameChange useful data"
    );
    setPendingUploads(updatedUploads);
  };

  const handleSelectAll = (e: CheckboxChangeEvent) => {
    const allKeys = (
      pendingUploads.length > 0 ? pendingUploads : packagingFiles
    ).map((row) => row.key);
    setSelectedRowKeys(e.target.checked ? allKeys : []);
  };

  const handleRowCheckboxChange = (rowKey: string, checked: boolean) => {
    setSelectedRowKeys((prev) =>
      checked ? [...prev, rowKey] : prev.filter((key) => key !== rowKey)
    );
  };
  const columns = [
    {
      title: (
        <Checkbox
          checked={
            selectedRowKeys.length ===
              (pendingUploads.length > 0 ? pendingUploads : packagingFiles)
                .length && selectedRowKeys.length > 0
          }
          indeterminate={
            selectedRowKeys.length > 0 &&
            selectedRowKeys.length <
              (pendingUploads.length > 0 ? pendingUploads : packagingFiles)
                .length
          }
          onChange={handleSelectAll}
        />
      ),
      dataIndex: "checkbox",
      key: "checkbox",
      render: (_: any, record: any) => (
        <Checkbox
          checked={selectedRowKeys.includes(record.key)}
          onChange={(e) =>
            handleRowCheckboxChange(record.key, e.target.checked)
          }
          disabled={record.SCMStatus !== "Open"}
        />
      ),
      width: 50,
    },
    {
      title: "ID",
      dataIndex: "ID",
      key: "ID",
      render: (text: string, record: any) => (
        <Input
          value={record.ID || ""}
          // readOnly
          placeholder="ID"
          disabled
        />
      ),
    },
    {
      title: "Packing Material",
      dataIndex: "packingMaterial",
      key: "packingMaterial",
      render: (_: string, record: any) => (
        <Select
          value={record.packingMaterial || undefined}
          onChange={(value) =>
            setPendingUploads((prev) =>
              prev.map((upload) =>
                upload.key === record.key
                  ? { ...upload, packingMaterial: value }
                  : upload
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
      title: "Supplier Name",
      dataIndex: "supplierName",
      key: "supplierName",
      render: (text: string, record: any) => (
        <Select
          value={record.supplierName || undefined}
          onChange={(value) => {
            handleSupplierNameChange(record.key, value, record.packingMaterial);
          }}
          style={{ width: "100%" }}
          showSearch
          optionFilterProp="children"
          placeholder="Select Supplier Name"
          disabled={
            !!record.supplierName &&
            !!record.supplierEmail &&
            record.SCMStatus !== "Open"
          }
        >
          {(supplierOptionsByMaterial[record.packingMaterial] || []).map(
            (supplier) => (
              <Option key={supplier.name} value={supplier.name}>
                {supplier.name}
              </Option>
            )
          )}
        </Select>
      ),
    },
    {
      title: "Supplier Email",
      dataIndex: "supplierEmail",
      key: "supplierEmail",
      render: (text: string, record: any) => (
        <Input
          value={record.supplierEmail || ""}
          placeholder="Supplier Email"
          disabled={!!record.supplierName && !!record.supplierEmail}
        />
      ),
    },
  ];

  return (
    <Form
      form={form}
      layout="vertical"
      onFinish={handleSubmit}
      initialValues={initialValues}
    >
      <Row gutter={16}>
        <Col span={8}>
          <Form.Item
            label="Product Categories (Brand Name)"
            name="productCategories"
            rules={[
              { required: true, message: "Please enter the product category!" },
            ]}
          >
            <Input placeholder="Enter Product Category" />
          </Form.Item>
        </Col>
        <Col span={8}>
          <Form.Item
            label="Product Name"
            name="productName"
            rules={[
              { required: true, message: "Please enter the product name!" },
            ]}
          >
            <Input placeholder="Enter Product Name" />
          </Form.Item>
        </Col>
        <Col span={8}>
          <Form.Item
            label="MOP Pack Size"
            name="mopPackSize"
            rules={[
              { required: true, message: "Please enter the MOP pack size!" },
            ]}
          >
            <Input placeholder="Enter MOP Pack Size" />
          </Form.Item>
        </Col>
      </Row>
      <Row gutter={16}>
        {/* <Col span={12}>
          <Form.Item
            label="Packing Material Categories"
            name="packingMaterialCategories"
            rules={[
              {
                required: true,
                message: "Please select a packing material category!",
              },
            ]}
          >
            <Select
              placeholder="Select Packing Material Category"
              onChange={handleCategoryChange}
            >
              {packingMaterialCategories.map((category) => (
                <Option key={category} value={category}>
                  {category}
                </Option>
              ))}
            </Select>
          </Form.Item>
        </Col> */}
      </Row>
      {/* <Row gutter={16}>
        <Col span={12}>
          <Form.Item
            label="Supplier Name"
            name="supplierName"
            rules={[
              { required: true, message: "Please select a supplier name!" },
            ]}
          >
            <Select
              placeholder="Select Supplier Name"
              onChange={handleSupplierNameChange} // Automatically set email on name change
            >
              {supplierNameOptions.map((supplier) => (
                <Option key={supplier.name} value={supplier.name}>
                  {supplier.name}
                </Option>
              ))}
            </Select>
          </Form.Item>
        </Col>
        <Col span={12}>
          <Form.Item
            label="Supplier Email"
            name="supplierEmail"
            rules={[
              { required: true, message: "Please enter the supplier email!" },
            ]}
          >
            <Input
              value={selectedSupplierEmail}
              readOnly
              placeholder="Supplier Email"
            />
          </Form.Item>
        </Col>
      </Row> */}
      <>
        <h3>Table</h3>

        <Table
          dataSource={
            pendingUploads.length > 0 ? pendingUploads : packagingFiles
          }
          columns={columns}
          rowKey="key"
          bordered
          pagination={false}
        />
      </>
      <Button type="primary" htmlType="submit" style={{ marginTop: "16px" }}>
        Submit
      </Button>
    </Form>
  );
};

export default SCMForm;
