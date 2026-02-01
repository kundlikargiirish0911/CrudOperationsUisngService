import * as React from 'react';
//import styles from './AntTabledemo.module.scss';
import type { IAntTabledemoProps } from './IAntTabledemoProps';
//import { escape } from '@microsoft/sp-lodash-subset';
import { Dropdown, IDropdownOption, PrimaryButton } from '@fluentui/react';
import { useState, useEffect } from 'react';
import { sp } from "@pnp/sp/presets/all";
import PaginatedServiceClass from "../../../CommonService/PagingService";
import jsPDF from 'jspdf';
import 'jspdf-autotable';
import autoTable from 'jspdf-autotable';
import * as XLSX from 'xlsx';
import { Input, Table } from 'antd';

const PageDropdownoptions: IDropdownOption[] = [
  { key: 5, text: '5 Items' },
  { key: 10, text: '10 Items' },
  { key: 15, text: '15 Items' },
  { key: 20, text: '20 Items' },
]

const AntTabledemo: React.FC<IAntTabledemoProps> = (Props) => {

  const [AllListItems, setAllListItems] = useState<any[]>([]);

  const [searchText, setSearchText] = useState<string>("");
  const [loading, setLoading] = useState<boolean>(false);

  const [pageSize, setPageSize] = useState<number>(5);
  const [page, setPage] = useState<number>(1);

  useEffect(() => {
    sp.setup({
      spfxContext: Props.antcontext as any
    });
    const loadList = async () => {
      setLoading(true);
      const response = await PaginatedServiceClass.Getallsplistpageditems();
      setAllListItems(response);
      setLoading(false);
    }
    loadList();
  }, [Props.antcontext]);

  //search filter
  const filteredItems = AllListItems.filter((item) =>
    item?.Title?.toLowerCase().includes(searchText.toLowerCase()) ||
    item?.field_1?.toLowerCase().includes(searchText.toLowerCase()) ||
    item?.field_2?.toLowerCase().includes(searchText.toLowerCase()) ||
    item?.field_3?.toLowerCase().includes(searchText.toLowerCase()) ||
    item?.field_5?.toString().includes(searchText)
  );

  //pagination slicing
  const paginatedItems = filteredItems.slice((page - 1) * pageSize, page * pageSize);

  //columns
  const columns = [
    {
      title: "Name",
      dataIndex: "Title",
      key: "Title",
      sorter: (a: any, b: any) => (a.Title || "").localeCompare(b.Title || "")
    },
    {
      title: "FullName",
      dataIndex: "field_1",
      key: "field_1",
      sorter: (a: any, b: any) => (a.field_1 || "").localeCompare(b.field_1 || "")
    },
    {
      title: "JobTitle",
      dataIndex: "field_2",
      key: "field_2",
      sorter: (a: any, b: any) => (a.field_2 || 0) - (b.field_2 || 0)
    },
    {
      title: "Department",
      dataIndex: "field_3",
      key: "field_3",
      sorter: (a: any, b: any) => (a.field_3 || "").localeCompare(b.field_3 || "")
    },
    {
      title: "Gender",
      dataIndex: "field_5",
      key: "field_5",
      sorter: (a: any, b: any) => (a.field_5 || "").localeCompare(b.field_5 || "")
    }
  ];

  //search boc
  const handleSearch = (e: any) => setSearchText(e.target.value);

  //Export to excel
  const exportToExcel = () => {
    const workSheet = XLSX.utils.json_to_sheet(filteredItems);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, workSheet, "SPListData");
    XLSX.writeFile(workbook, "SPListData.xlsx");
  }

  //export to pdf
  const exportToPDF = () => {
    const doc = new jsPDF();
    doc.text("SharePoint lis data", 10, 10);
    const tableRows: any[] = [];

    filteredItems.forEach((item) => {
      tableRows.push([item.Title, item.field_1, item.field_2, item.field_3, item.field_5]);
    });
    autoTable(doc, {
      head: [["EID", "FullName", "Designation", "Department", "Gender"]],
      body: tableRows,
      startY: 20
    });
    doc.save("SPListData.pdf");
  }
  return (
    <>
        <h2>Welcome Ant Design Table Learning....</h2>
      {/* Search box */}
      <Input
        placeholder="search here.."
        style={{ marginBottom: 20, width: "300px", border:"2px"}}
        value={searchText}
        onChange={handleSearch}
      />

      {/* Page Size */}
      <Dropdown
        label='Page Size'
        options={PageDropdownoptions}
        selectedKey={pageSize}
        onChange={(_, options) => {
          setPageSize(options?.key as any);
          setPage(1);
        }}
        style={{ width: 200, marginBottom: 20 }}
      />
      {/* Export button */}
      <div style={{ marginBottom: 20, display: "flex", gap: "10px" }}>
        <PrimaryButton
          text='Export to Excel'
          onClick={exportToExcel}
          iconProps={{ iconName: 'ExcelLogo' }}  //ExcelLogo //ExcelDocument
        />
        <PrimaryButton
          text='Export to PDF'
          onClick={exportToPDF}
          iconProps={{ iconName: 'pdf' }}
          styles={{ root: { background: "purple", borderColor: "black" } }}
        />

      </div>
      {/* Table */}
  
      <Table
        columns={columns}
        dataSource={paginatedItems}
        loading={loading}
        pagination={{
          current: page,
          pageSize: pageSize,
          total: filteredItems.length,
          onChange: (p) => setPage(p)
        }}
        rowKey="Key"
      />
    </>
  )

}
export default AntTabledemo