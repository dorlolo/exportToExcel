package main

import (
	"testing"

	"github.com/dorlolo/exportToExcel"
)

func TestColWidthWithoutFillData(t *testing.T) {
	// Test case 1: Disable auto-reset column width and set fixed width
	ex1 := exportToExcel.NewExcel(".", "test_col_width_fixed.xlsx")
	st1 := ex1.NewSheet("Sheet1", CustomerImportTemplate{},
		exportToExcel.OptionAutoResetColWidth(false), // 关闭列宽自适应
		exportToExcel.OptionSetColWidth(150, 0),      // 设置固定宽度
	)

	// 生成表头
	if err := st1.Title.Gen(
		st1.Title.NewTitleItem(4, "公司名称", 1, 1),
		st1.Title.NewTitleItem(4, "用工单位名称", 1, 2),
		st1.Title.NewTitleItem(4, "用工单位社会信用代码", 1, 3),
		st1.Title.NewTitleItem(4, "合同签署日期", 1, 4),
		st1.Title.NewTitleItem(4, "合同结束日期", 1, 5),
		st1.Title.NewTitleItem(4, "企业负责人", 1, 6),
	); err != nil {
		t.Error(err)
		return
	}

	// 保存文件
	if err := ex1.Save(); err != nil {
		t.Error(err)
		return
	}

	// Test case 2: Enable auto-reset column width
	ex2 := exportToExcel.NewExcel(".", "test_col_width_auto.xlsx")
	st2 := ex2.NewSheet("Sheet1", CustomerImportTemplate{},
		exportToExcel.OptionSetColWidth(30, 50), // 设置最小和最大宽度
	)

	// 生成表头
	if err := st2.Title.Gen(
		st2.Title.NewTitleItem(4, "公司名称", 1, 1),
		st2.Title.NewTitleItem(4, "用工单位名称", 1, 2),
		st2.Title.NewTitleItem(4, "用工单位社会信用代码", 1, 3),
		st2.Title.NewTitleItem(4, "合同签署日期", 1, 4),
		st2.Title.NewTitleItem(4, "合同结束日期", 1, 5),
		st2.Title.NewTitleItem(4, "企业负责人", 1, 6),
	); err != nil {
		t.Error(err)
		return
	}

	// 保存文件
	if err := ex2.Save(); err != nil {
		t.Error(err)
		return
	}
}

type CustomerImportTemplate struct {
	CompanyName       string `json:"companyName"`
	CustomerName      string `json:"customerName"`
	CreditCode        string `json:"creditCode"`
	ContractStartDate string `json:"contractStartDate"`
	ContractEndDate   string `json:"contractEndDate"`
	EnterpriseLeader  string `json:"enterpriseLeader"`
}
