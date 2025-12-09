sap.ui.define([
    "sap/ui/core/mvc/Controller",
    "sap/ui/model/json/JSONModel",
    "sap/m/MessageToast"
], function (Controller, JSONModel, MessageToast) {
    "use strict";

    return Controller.extend("project1.controller.View1", {

        onInit: function () {
            // Initialize a temporary model for the table if needed, 
            // but we will set the final one in onUploadExcel
            this._data = []; // store validated data for download
        },

        // ================================
        // Upload & Process Excel
        // ================================
        onUploadExcel: function (oEvent) {
            var oFile = oEvent.getParameter("files")[0];
            if (!oFile) {
                MessageToast.show("Please upload a file.");
                return;
            }

            // Check if the global XLSX object is available.
            // THIS IS THE LINE THAT WAS FAILING. It must use 'window.XLSX'.
            if (typeof window.XLSX === 'undefined') {
                MessageToast.show("XLSX library not loaded. Check script path in index.html!");
                console.error("XLSX library not loaded globally.");
                return;
            }

            var reader = new FileReader();
            reader.onload = function (e) {
                try {
                    // Access the global library object
                    var workbook = window.XLSX.read(e.target.result, { type: "binary" });
                    var sheetName = workbook.SheetNames[0];
                    var sheet = workbook.Sheets[sheetName];
                    var excelData = window.XLSX.utils.sheet_to_json(sheet, { defval: "" });

                    var validated = this.validateExcel(excelData);

                    // Store validated data for download button
                    this._data = validated; 

                    // 1. Wrap data for JSON Model
                    var oData = {
                        Employees: validated
                    };

                    // 2. Create and set the Model with the named 'employeeModel'
                    var oModel = new JSONModel(oData);
                    this.getView().setModel(oModel, "employeeModel"); 
                    
                    // 3. Bind the Table items (only needed if not defined in XML)
                    // If your XML view has items="{employeeModel>/Employees}", you can remove this.
                    var oTable = this.getView().byId("table");
                    if (oTable && !oTable.getBindingInfo("items")) {
                         oTable.bindItems({
                            path: "employeeModel>/Employees",
                            template: this.getView().byId("_IDGenColumnListItem").clone()
                        });
                    }

                    MessageToast.show("Excel Uploaded & Validated! Rows: " + validated.length);

                } catch (error) {
                    console.error("Error processing file:", error);
                    MessageToast.show("Error processing file: " + error.message);
                }
            }.bind(this);

            reader.readAsBinaryString(oFile);
        },

        // ================================
        // Validate Data
        // ================================
        validateExcel: function (data) {
            return data.map(function (row) {
                var sStatus = "Valid";
                
                // Phone must be 10 digits (using toString() to handle pure number columns)
                var sPhone = String(row.Phone || "");
                if (!/^\d{10}$/.test(sPhone)) {
                    row.Phone = row.Phone + " (Invalid)";
                    sStatus = "Error";
                }

                // Email must contain @motherson.com
                var sEmail = String(row["Email Id"] || "");
                if (!sEmail || !sEmail.includes("@motherson.com")) {
                    row["Email Id"] = row["Email Id"] + " (Invalid)";
                    sStatus = "Error";
                }
                
                // Add the status field
                row.ValidationStatus = sStatus; 

                return row;
            });
        },

        // ================================
        // Download Excel
        // ================================
        onDownloadExcel: function () {
            if (!this._data || this._data.length === 0) {
                MessageToast.show("Upload and process a file first.");
                return;
            }
            
            if (typeof window.XLSX === 'undefined') {
                MessageToast.show("XLSX library not available for download.");
                return;
            }

            // Access the global library object
            var ws = window.XLSX.utils.json_to_sheet(this._data);
            var wb = window.XLSX.utils.book_new();
            window.XLSX.utils.book_append_sheet(wb, ws, "ValidatedData");
            window.XLSX.writeFile(wb, "Validated_Employees.xlsx");

            MessageToast.show("File Downloaded!");
        }

    });
});