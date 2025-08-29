"use client";

import { useState } from "react";
import {
  Card,
  Upload,
  Button,
  Table,
  message,
  Spin,
  Space,
  Typography,
} from "antd";
import * as XLSX from "xlsx";
import JSZip from "jszip";
import { UploadOutlined, DownloadOutlined } from "@ant-design/icons";

const { Title } = Typography;

// Mapping for the output template based on orders_template.csv
// Mapeo de los encabezados de salida basado en la plantilla de órdenes
const TEMPLATE_HEADERS = [
  "Purchase Order",
  "Status",
  "BOL",
  "INCOTERM",
  "Puerto Destino",
  "Fecha de Inicio",
  "Fecha Promesa",
  "Fecha Real",
];

// Map input headers to output template headers
// Mapea los encabezados de entrada a los encabezados de salida
const EXPORT_TEMPLATE_MAP = {
  "Purchase Order": "Referencia",
  Status: "production", // Placeholder as per orders_template.csv example
  BOL: "BillofLading",
  INCOTERM: "Grupo de compras",
  "Puerto Destino": "ETA a Puerto",
  "Fecha de Inicio": "Fecha documento",
  "Fecha Promesa": "Fecha de entrega",
  "Fecha Real": "Fecha de Entrega Real",
};

/**
 * Main application component for order management and export.
 * Componente principal de la aplicación para la gestión y exportación de órdenes.
 */
export default function OrderProcessor() {
  const [groupedOrders, setGroupedOrders] = useState([]);
  const [loading, setLoading] = useState(false);
  const [fileName, setFileName] = useState("");

  /**
   * Handles the file upload and processing.
   * Maneja la subida y el procesamiento del archivo.
   * @param {File} file - The uploaded file.
   */
  const beforeUpload = (file) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      setLoading(true);
      try {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: "array" });
        const sheetName = workbook.SheetNames[0];
        const sheet = workbook.Sheets[sheetName];
        // Using sheet_to_json with a semicolon delimiter for CSVs
        const jsonData = XLSX.utils.sheet_to_json(sheet, {
          header: 1,
          raw: false,
          defval: "",
          delimiter: file.name.endsWith(".csv") ? ";" : ",",
        });

        // Get the real headers from the first row of data
        const headers = jsonData[0];
        const orders = jsonData.slice(1);

        processOrders(orders, headers);
        message.success(`Se procesaron ${orders.length} órdenes.`);
      } catch (error) {
        console.error("Error processing the file:", error);
        message.error(
          "Error al procesar el archivo. Asegúrate de que el formato sea correcto."
        );
        setLoading(false);
      }
    };

    reader.readAsArrayBuffer(file);
    setFileName(file.name);
    return false; // Prevent default upload behavior
  };

  /**
   * Processes the orders and groups them by provider.
   * Procesa las órdenes y las agrupa por proveedor.
   * @param {Array<Array<any>>} orders - The raw order data.
   * @param {string[]} headers - The column headers.
   */
  const processOrders = (orders, headers) => {
    const idAcreedorIndex = headers.indexOf("ID Acreedor");
    const proveedorIndex = headers.indexOf("Nombre de Proveedor");

    if (idAcreedorIndex === -1) {
      message.error('El archivo no contiene la columna "ID Acreedor".');
      setLoading(false);
      return;
    }

    const groupedData = {};

    orders.forEach((row) => {
      const taxId = row[idAcreedorIndex];
      const proveedor = row[proveedorIndex] || "Desconocido";

      if (taxId) {
        const orderObject = {};
        headers.forEach((header, index) => {
          orderObject[header] = row[index];
        });

        if (!groupedData[taxId]) {
          groupedData[taxId] = {
            key: taxId,
            idAcreedor: taxId,
            proveedor: proveedor,
            orders: [],
          };
        }
        groupedData[taxId].orders.push(orderObject);
      }
    });

    setGroupedOrders(Object.values(groupedData));
    setLoading(false);
    message.success(
      `Se procesaron ${orders.length} órdenes y se agruparon por ${
        Object.keys(groupedData).length
      } proveedores únicos.`
    );
  };

  /**
   * Exports orders for a single provider to a CSV file.
   * Exporta las órdenes de un solo proveedor a un archivo CSV.
   * @param {Object} providerData - The provider's data object.
   */
  const exportToCSV = (providerData) => {
    const dataToExport = [
      {
        "Purchase Order": "Internal ID",
        Status: "Status",
        BOL: "BillofLanding",
        INCOTERM: "incoterm",
        "Puerto Destino": "Port",
        "Fecha de Inicio": "Fecha de Inicio",
        "Fecha Promesa": "Fecha Promesa",
        "Fecha Real": "Fecha Real",
      },
      {
        "Purchase Order": "Purchase Order",
        Status: "Status",
        BOL: "BOL",
        INCOTERM: "INCOTERM",
        "Puerto Destino": "Puerto Destino",
        "Fecha de Inicio": "Fecha de Inicio",
        "Fecha Promesa": "Fecha Promesa",
        "Fecha Real": "Fecha Real",
      },
      ...providerData.orders.map((order) => {
        const newRow = {};
        TEMPLATE_HEADERS.forEach((templateHeader) => {
          const sourceHeader = EXPORT_TEMPLATE_MAP[templateHeader];
          if (sourceHeader === "production") {
            newRow[templateHeader] = "production"; // Set static value
          } else if (order[sourceHeader] !== undefined) {
            newRow[templateHeader] = order[sourceHeader];
          } else {
            newRow[templateHeader] = ""; // Empty string if not found
          }
        });
        return newRow;
      }),
    ];

    const worksheet = XLSX.utils.json_to_sheet(dataToExport, {
      header: TEMPLATE_HEADERS,
    });
    XLSX.utils.sheet_add_aoa(
      worksheet,
      [
        [
          "",
          "",
          "Opcional",
          "Opcional",
          "Opcional",
          "Opcional",
          "Opcional",
          "Opcional",
        ],
      ],
      { origin: "A1" }
    );
    // Generate CSV string with semicolon separator
    const csvString = XLSX.utils.sheet_to_csv(worksheet, { FS: ";" });

    // Create a Blob and download
    const blob = new Blob([csvString], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `Ordenes_${providerData.idAcreedor}.csv`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  /**
   * Exports all provider orders to a single ZIP file containing separate CSVs.
   * Exporta todas las órdenes de los proveedores a un solo archivo ZIP.
   */
  const exportAllToZip = () => {
    const zip = new JSZip();
    groupedOrders.forEach((providerData) => {
      const dataToExport = [
        {
          "Purchase Order": "Internal ID",
          Status: "Status",
          BOL: "BillofLanding",
          INCOTERM: "incoterm",
          "Puerto Destino": "Port",
          "Fecha de Inicio": "Fecha de Inicio",
          "Fecha Promesa": "Fecha Promesa",
          "Fecha Real": "Fecha Real",
        },
        {
          "Purchase Order": "Purchase Order",
          Status: "Status",
          BOL: "BOL",
          INCOTERM: "INCOTERM",
          "Puerto Destino": "Puerto Destino",
          "Fecha de Inicio": "Fecha de Inicio",
          "Fecha Promesa": "Fecha Promesa",
          "Fecha Real": "Fecha Real",
        },
        ...providerData.orders.map((order) => {
          const newRow = {};
          TEMPLATE_HEADERS.forEach((templateHeader) => {
            const sourceHeader = EXPORT_TEMPLATE_MAP[templateHeader];
            if (sourceHeader === "production") {
              newRow[templateHeader] = "production";
            } else if (order[sourceHeader] !== undefined) {
              newRow[templateHeader] = order[sourceHeader];
            } else {
              newRow[templateHeader] = "";
            }
          });
          return newRow;
        }),
      ];

      const worksheet = XLSX.utils.json_to_sheet(dataToExport, {
        header: TEMPLATE_HEADERS,
      });
      XLSX.utils.sheet_add_aoa(
        worksheet,
        [
          [
            "",
            "",
            "Opcional",
            "Opcional",
            "Opcional",
            "Opcional",
            "Opcional",
            "Opcional",
          ],
        ],
        { origin: "A1" }
      );
      const csvString = XLSX.utils.sheet_to_csv(worksheet, { FS: ";" });
      zip.file(`Ordenes_${providerData.idAcreedor}.csv`, csvString);
    });

    zip.generateAsync({ type: "blob" }).then((content) => {
      const a = document.createElement("a");
      const url = URL.createObjectURL(content);
      a.href = url;
      a.download = `Ordenes_Birdie_${
        new Date().toISOString().split("T")[0]
      }.zip`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
      message.success("Todos los archivos se han exportado en un archivo ZIP.");
    });
  };

  // Columns for the main providers table
  // Columnas para la tabla principal de proveedores
  const providerColumns = [
    {
      title: "ID Acreedor",
      dataIndex: "idAcreedor",
      key: "idAcreedor",
    },
    {
      title: "Nombre del Proveedor",
      dataIndex: "proveedor",
      key: "proveedor",
    },
    {
      title: "Cantidad de Órdenes",
      dataIndex: "orders",
      key: "orders",
      render: (orders) => orders.length,
    },
    {
      title: "Acciones",
      key: "action",
      render: (_, record) => (
        <Space size="middle">
          <Button
            type="primary"
            onClick={(e) => {
              e.stopPropagation();
              exportToCSV(record);
            }}
            icon={<DownloadOutlined />}
          >
            Exportar CSV
          </Button>
        </Space>
      ),
    },
  ];

  // Columns for the expanded orders table
  // Columnas para la tabla expandida de órdenes
  const expandedColumns = [
    {
      title: "Purchase Order",
      dataIndex: "Referencia",
      key: "Referencia",
    },
    {
      title: "Status",
      dataIndex: "Status",
      key: "Status",
      render: () => "Production",
    },
    {
      title: "BOL",
      dataIndex: "BillofLading",
      key: "BillofLading",
    },
    {
      title: "INCOTERM",
      dataIndex: "Grupo de compras",
      key: "Grupo de compras",
    },
    {
      title: "Puerto Destino",
      dataIndex: "Port",
      key: "Port",
    },
    {
      title: "Fecha de Inicio",
      dataIndex: "Fecha documento",
      key: "Fecha documento",
    },
    {
      title: "Fecha Promesa",
      dataIndex: "Fecha de entrega",
      key: "Fecha de entrega",
    },
    {
      title: "Fecha Real",
      dataIndex: "Fecha de Entrega Real",
      key: "Fecha de Entrega Real",
    },
  ];

  return (
    <div className="max-w-7xl mx-auto p-4 md:p-8 space-y-8 bg-gray-100 min-h-screen font-sans">
      <Card className="shadow-lg rounded-lg">
        <Title level={2} className="text-center">
          Gestión y Exportación de Órdenes
        </Title>
        <p className="text-center text-gray-600 mb-6">
          Sube tu archivo CSV o XLSX para procesar y agrupar las órdenes por
          proveedor.
        </p>
        <div className="flex flex-col md:flex-row items-center justify-center space-y-4 md:space-y-0 md:space-x-4">
          <Upload
            beforeUpload={beforeUpload}
            showUploadList={false}
            accept=".csv, .xlsx"
          >
            <Button type="primary" size="large" icon={<UploadOutlined />}>
              Subir Archivo
            </Button>
          </Upload>
          <span className="text-gray-500">
            {fileName
              ? `Archivo: ${fileName}`
              : "No se ha seleccionado ningún archivo."}
          </span>
          <Button
            onClick={exportAllToZip}
            disabled={groupedOrders.length === 0}
            size="large"
            className="bg-green-500 text-white hover:!bg-green-600"
            icon={<DownloadOutlined />}
          >
            Exportar Todos (.zip)
          </Button>
        </div>
      </Card>

      {loading && (
        <div className="flex justify-center items-center h-48">
          <Spin tip="Procesando archivo..." size="large" />
        </div>
      )}

      {groupedOrders.length > 0 && (
        <Card className="shadow-lg rounded-lg">
          <Title level={3}>Proveedores y Órdenes</Title>
          <Table
            columns={providerColumns}
            dataSource={groupedOrders}
            pagination={{ pageSize: 10 }}
            rowKey="idAcreedor"
            expandable={{
              expandedRowRender: (record) => (
                <Table
                  columns={expandedColumns}
                  dataSource={record.orders}
                  pagination={{ pageSize: 5 }}
                  size="small"
                  rowKey={(record, index) => `${record.idAcreedor}-${index}`}
                />
              ),
              rowExpandable: (record) => record.orders.length > 0,
            }}
            className="w-full"
          />
        </Card>
      )}
    </div>
  );
}
