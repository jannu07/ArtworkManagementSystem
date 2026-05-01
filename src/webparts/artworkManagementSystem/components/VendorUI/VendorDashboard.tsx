/* eslint-disable no-void */
/* eslint-disable @typescript-eslint/no-explicit-any */
/* eslint-disable @typescript-eslint/explicit-function-return-type */
import * as React from "react";
import { useState, useEffect } from "react";
import { Table, Spin, notification, Button } from "antd";
import { sp } from "@pnp/sp/presets/all";
import { globalVariables, listURL } from "../../Utils/globalVariable";
import VendorProductDetails from "./VendorProductDetails";

interface VendorDashboardProps {
  userEmail: string; // Pass the logged-in vendor's email
}

const VendorDashboard: React.FC<VendorDashboardProps> = ({ userEmail }) => {
  const [data, setData] = useState<any[]>([]);
  const [loading, setLoading] = useState<boolean>(true);
  const [detailsDrawerVisible, setDetailsDrawerVisible] = useState(false);
  const [detailsDrawerMode, setDetailsDrawerMode] = useState<"view" | "edit">(
    "view"
  );
  const [detailsProductId, setDetailsProductId] = useState<number | null>(null);
  const [selectedFileData, setSelectedFileData] = useState<any | null>(null);
  // Configure sp.setup to use the vendor_Artwork URL
  sp.setup({
    sp: {
      baseUrl: listURL.vendor_Artwork, // Use the correct base URL for Vendor UI
    },
  });

  
  const fetchVendorRequests = async (): Promise<void> => {
    setLoading(true);
    try {
      const listName = globalVariables.listName_Artwork;
      const items = await sp.web.lists
        .getByTitle(listName)
        .items.filter(`substringof('${userEmail}', SupplierEmail)`)
        .select("ID, Title, ProductType, MOP, Status, SupplierEmail,DocID")
        .get();

      const allLibraryFiles = [];
      for (const item of items) {
        const libraryFiles = await sp.web
          .getFolderByServerRelativeUrl(globalVariables.Artwork_Libaray)
          .files.expand("ListItemAllFields")
          // .filter(
          //   `ListItemAllFields/DocID eq ${
          //     item.DocID
          //   } and ListItemAllFields/SCMStatus eq ${"Approval for Artwork file"} and substringof('${userEmail}', ListItemAllFields/SupplierEmail)`
          // )
          .filter(
            `ListItemAllFields/DocID eq ${item.DocID} and substringof('${userEmail}', ListItemAllFields/SupplierEmail)`
          )
          .select(
            "Name",
            "ServerRelativeUrl",
            "ListItemAllFields/ID",
            "ListItemAllFields/DocID",
            "ListItemAllFields/SupplierEmail",
            "ListItemAllFields/isExternal",
            "ListItemAllFields/Status",
            "ListItemAllFields/PackingMaterial",
            "ListItemAllFields/SCMStatus",
            "ListItemAllFields/RandomID",
            "ListItemAllFields/ServerRelativeUrl",
            
          )
          .get();
        // Add item fields to each library file
        const filesWithItemData = libraryFiles.map((file) => ({
          ...file,
          Title: item.Title,
          MainListItemID : item.ID,
          ProductType: item.ProductType,
          // PackingMaterial: item.PackingMaterial,
          MOP: item.MOP,
          Status: item.Status,
        }));
        allLibraryFiles.push(...filesWithItemData);
      }

      console.log("Fetched vendor requests:----", items);
      console.log("Fetched related library files:----", allLibraryFiles);

      setData(allLibraryFiles);
    } catch (error: any) {
      console.error("Error fetching vendor requests:", error);
      if (
        error.message?.includes(
          "Attempted to perform an unauthorized operation"
        )
      ) {
        notification.error({
          message: "Unauthorized",
          description:
            "You do not have permission to access this data. Please contact your administrator.",
        });
      } else {
        notification.error({
          message: "Error",
          description: "Failed to fetch vendor requests. Please try again.",
        });
      }
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    fetchVendorRequests().catch((error) =>
      console.error("Error in fetchVendorRequests:", error)
    );
  }, [userEmail]);

  const handleOpenDetails = (
    productId: number,
    mode: "view" | "edit",
    fileData?: any
  ) => {
    setDetailsProductId(productId);
    setDetailsDrawerMode(mode);
    setSelectedFileData(fileData || null);
    setDetailsDrawerVisible(true);
  };
  const handleCloseDetails = () => {
    setDetailsDrawerVisible(false);
    setDetailsProductId(null);
    // Optionally refresh data after closing
    fetchVendorRequests().catch((error) =>
      console.error("Error in fetchVendorRequests:", error)
    );
  };

  const columns = [
    { title: "Product Name", dataIndex: "Title", key: "Title" },
    { title: "Product Type", dataIndex: "ProductType", key: "ProductType" },
    { title: "MOP", dataIndex: "MOP", key: "MOP" },
    {
      title: "Packing Material",
      key: "PackingMaterial",
      render: (_: any, record: any) =>
        record.ListItemAllFields?.PackingMaterial || "",
    },
    {
      title: "Status",
      render: (_: any, record: any) =>
        record.ListItemAllFields?.SCMStatus || "",
    },
    { title: "Remarks", dataIndex: "Remarks", key: "Remarks" },
    {
      title: "Actions",
      key: "Actions",
      render: (_: any, record: { ID: number; Status: string }) => (
        <div style={{ display: "flex", gap: "8px" }}>
          <Button
            type="primary"
            onClick={() => handleOpenDetails(record.ID, "view", record)}
          >
            View Details
          </Button>
          {record.Status !== "Completed" && (
            <Button
              type="default"
              onClick={() => handleOpenDetails(record.ID, "edit", record)}
            >
              Edit
            </Button>
          )}
        </div>
      ),
    },
  ];

  return (
    <div>
      <h1>Vendor Dashboard</h1>
      {loading ? (
        <Spin size="large" />
      ) : (
        <Table dataSource={data} columns={columns} rowKey="ID" />
      )}
      {detailsDrawerVisible && detailsProductId !== null && (
        <VendorProductDetails
          visible={detailsDrawerVisible}
          onClose={handleCloseDetails}
          // productId={detailsProductId}
          mode={detailsDrawerMode}
          gridData={selectedFileData}
        />
      )}
    </div>
  );
};

export default VendorDashboard;
