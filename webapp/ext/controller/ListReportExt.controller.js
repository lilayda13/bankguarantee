sap.ui.define(["sap/ui/core/Fragment", "sap/m/MessageToast", "xlsx", "sap/ui/model/Filter",
    "sap/ui/model/FilterOperator",
    "sap/ui/Device",
    "sap/ui/core/format/DateFormat",
    "sap/m/MessageBox",
    "sap/ui/core/BusyIndicator"],
    function (Fragment, MessageToast, XLSX, Filter, FilterOperator, Device, DateFormat, MessageBox, BusyIndicator) {
        "use strict";
        return {
            excelSheetsData: [],
            pDialog: null,
            shownErrors: [], 

            onInit: function () {
                var oDataModel = this.getOwnerComponent().getModel();
                this.oMainModel = this.getOwnerComponent().getModel("mainModel");
                this.getView().setModel(this.oMainModel, "mainModel");
                this._initModel();
            },



            _initModel: function () {

            },
            openExcelUploadDialog: function () {

                var that = this;
                this.excelSheetsData = [];
                var oView = this.getView();
                if (!this.pDialog) {
                    Fragment.load({
                        id: "uploadDialogSet2",
                        name: "bankguarantee.Fragments.ExcelUpload",
                        type: "XML",
                        controller: this
                    }).then((oDialog) => {
                        this.pDialog = oDialog;
                        this.pDialog.setModel(that.oMainModel, "mainModel");
                        that._resetDialogContent();
                        this.pDialog.open();
                    });
                } else {
                    this._resetDialogContent();

                    this.pDialog.open();
                }
            },
            onUploadPress: function () {
                var oFileUploader = Fragment.byId("uploadDialogSet2", "setUpload"); 

                var oFile = oFileUploader.oFileUpload.files;

                if (oFile.length === 0) {
                    MessageToast.show("Lütfen bir dosya seçiniz.");
                    return;
                }

                var oFile = oFile[0];
                var fileName = oFile.name;

                var reader = new FileReader();
                var that = this;

                // **NİHAİ ÇÖZÜM: Edm.DateTime formatı için (YYYY-MM-DDTHH:mm:ss)**
                function convertJulianToDate(julianDate) {
                    if (!julianDate) return null; // Boş değer null döner

                    let dateToConvert = julianDate;

                    // 1. Eğer girdi bir sayıysa (Julian Date)
                    if (typeof dateToConvert === 'number') {
                        const baseDate = new Date(1900, 0, 1); 
                        baseDate.setDate(baseDate.getDate() + dateToConvert - 2); 
                        dateToConvert = baseDate;
                    } 
                    
                    // 2. Eğer girdi bir string ise
                    else if (typeof dateToConvert === 'string' && dateToConvert.length > 0) {
                        let trimmedDate = dateToConvert.trim();
                        if (trimmedDate.length === 0) return null;

                        // String'i Date objesine çevirmeyi dene
                        // Bu, YYYY-MM-DD, MM/DD/YYYY, DD.MM.YYYY gibi formatları yakalar.
                        const parsedDate = new Date(trimmedDate);
                        
                        if (!isNaN(parsedDate.getTime())) {
                            dateToConvert = parsedDate;
                        } else {
                            // Dönüşüm başarısız olursa, null döndür
                            return null; 
                        }
                    } else {
                        return null; 
                    }

                    // 3. Eğer başarılı bir Date objemiz varsa, Edm.DateTime formatına dönüştür.
                    if (dateToConvert instanceof Date && !isNaN(dateToConvert.getTime())) {
                        const year = dateToConvert.getFullYear();
                        const month = String(dateToConvert.getMonth() + 1).padStart(2, '0');
                        const day = String(dateToConvert.getDate()).padStart(2, '0');
                        
                        // YYYY-MM-DDTHH:mm:ss formatında dön (UTC gece yarısı)
                        // Bu format, ABAP'ta DATS alanına yazılırken saat bilgisini göz ardı etmesini sağlar.
                        return `${year}-${month}-${day}T00:00:00`; 
                    }

                    return null;
                }
                // **Düzeltilmiş Fonksiyon Sonu**


                reader.onload = (e) => {
                    try {
                        let xlsx_content = e.currentTarget.result;
                        let workbook = XLSX.read(xlsx_content, { type: 'binary' });

                        that.excelSheetsData = [];

                        workbook.SheetNames.forEach(function (sheetName) {
                            that.excelSheetsData.push(XLSX.utils.sheet_to_row_object_array(workbook.Sheets[sheetName]));
                        });

                        let processedData = [];
                        let emptyFields = [];

                        this.excelSheetsData.forEach(sheetData => {
                            sheetData.forEach((row, rowIndex) => {

                                // Tüm string alanlarına trim() ve String() uygulandı
                                let item = {
                                    Bankguaranteenumber: String(row["Teminat Numarası"] || "").trim(),              
                                    Transactionno: String(row["İşlem Numarası"] || "").trim(),                      
                                    Bankguaranteetype: String(row["Teminat Tipi"] || "").trim(),                    
                                    Financialinstrcontactperson: String(row["İlgili Kişi"] || "").trim(),           
                                    Companyname: String(row["Şirket Adı"] || "").trim(),                            
                                    Companyaddress: String(row["Şirket Adresi"] || "").trim(),                      
                                    Companycode: String(row["Şirket Kodu"] || "").trim(),                           
                                    Financialinstrumentproducttype: String(row["Ürün Türü"] || "").trim(),          
                                    Financialinstrtransactiontype: String(row["İşlem Tipi"] || "").trim(),          
                                    Counterparty: String(row["Muhatap"] || "").trim(),                              
                                    Nominalcurrency: String(row["Para Birimi"] || "TRY").trim(),                    
                                    Nominalamount: parseFloat(
                                        (typeof row["Tutar"] === "string" ? row["Tutar"].replace(/[^0-9.,]/g, "").trim() : row["Tutar"]) || "0"
                                    ).toFixed(2),                                                   
                                    Casttermstartdate: row["Vade Başlangıcı"] || "",                 
                                    Casttermenddate: row["Vade Sonu"] || "",                         
                                    Contractdate: row["Sözleşme Tarihi"] || "",                         
                                };

                                processedData.push(item);
                            });
                        });

                        const results = processedData.map(item => ({
                            "Bankguaranteenumber": item.Bankguaranteenumber,
                            "Transactionno": item.Transactionno,
                            "Bankguaranteetype": item.Bankguaranteetype,
                            "Financialinstrcontactperson": item.Financialinstrcontactperson,
                            "Companyname": item.Companyname,
                            "Companyaddress": item.Companyaddress,
                            "Companycode": item.Companycode,
                            "Financialinstrumentproducttype": item.Financialinstrumentproducttype,
                            "Financialinstrtransactiontype": item.Financialinstrtransactiontype,
                            "Counterparty": item.Counterparty,
                            "Nominalamount": item.Nominalamount, 
                            "Nominalcurrency": item.Nominalcurrency,
                            "Casttermstartdate": item.Casttermstartdate, 
                            "Casttermenddate": item.Casttermenddate,                          
                            "Contractdate": item.Contractdate, 
                        }));

                        
                        const duplicates = [];
                        const seenKeys = new Set();

                        processedData.forEach((item, index) => {
                            const key = `${item.Bankguaranteenumber}-${item.Transactionno}`; 
                            if (seenKeys.has(key)) {
                                duplicates.push({ ...item, row: index + 1 });
                            } else {
                                seenKeys.add(key);
                            }
                        });

                        if (duplicates.length > 0) {
                            MessageBox.error("Yüklenen Excel dosyasında aşağıdaki satırlarda mükerrer kayıtlar bulundu. Lütfen kontrol ediniz.", {
                                title: "Hata",
                            });
                            return; 
                        }

                        var oModel = this.getView().getModel();

                        results.forEach(record => {
                            
                            record = {
                                Bankguaranteenumber: record.Bankguaranteenumber,       
                                Transactionno: record.Transactionno,                   
                                Bankguaranteetype: record.Bankguaranteetype,           
                                Financialinstrcontactperson: record.Financialinstrcontactperson, 
                                Companyname: record.Companyname,                       
                                Companyaddress: record.Companyaddress,                 
                                Companycode: record.Companycode,                       
                                Financialinstrumentproducttype: record.Financialinstrumentproducttype, 
                                Financialinstrtransactiontype: record.Financialinstrtransactiontype,   
                                Counterparty: record.Counterparty,                     
                                Nominalamount: parseFloat(record.Nominalamount).toFixed(2), 
                                Nominalcurrency: record.Nominalcurrency,            
                                Casttermstartdate: convertJulianToDate(record.Casttermstartdate), 
                                Casttermenddate: convertJulianToDate(record.Casttermenddate),       
                                Contractdate: convertJulianToDate(record.Contractdate),                
                            };

                            console.log("Düzeltilmiş Kayıt (Edm.DateTime Formatı YYYY-MM-DDTHH:mm:ss, Boşlar null):", JSON.stringify(record, null, 2));
                            if (that.pDialog) {
                                that.pDialog.close();
                            }
                            oModel.create("/ztrm_i_teminat", record, {
                                success: function (oData) {
                                    MessageToast.show("Excel dosyası başarıyla yüklendi.");
                                },
                                error: function (oError) {
                                    console.error("Hata oluştu:", oError);

                                    try {
                                        const response = JSON.parse(oError.responseText);
                                        let errorMessage = response.error.message.value;

                                        if (errorMessage === "The key value is already in use. Please enter a different one.") {
                                            errorMessage = "Mükerrer işlem, lütfen kontrol ediniz.";
                                        }

                                        if (that.shownErrors.includes(errorMessage)) {
                                            console.warn("Bu hata zaten gösterildi:", errorMessage);
                                            return;
                                        }

                                        that.shownErrors.push(errorMessage);

                                        MessageBox.error(errorMessage, {
                                            title: "Hata",
                                            onClose: function () {
                                                const index = that.shownErrors.indexOf(errorMessage);
                                                if (index > -1) {
                                                    that.shownErrors.splice(index, 1);
                                                }
                                            }
                                        });
                                    } catch (e) {
                                        console.error("Hata mesajı işlenemedi:", e);

                                        const genericError = "Beklenmeyen bir hata oluştu.";
                                        if (!that.shownErrors.includes(genericError)) {
                                            that.shownErrors.push(genericError);

                                            MessageBox.error(genericError, {
                                                title: "Hata",
                                                onClose: function () {
                                                    const index = that.shownErrors.indexOf(genericError);
                                                    if (index > -1) {
                                                        that.shownErrors.splice(index, 1);
                                                    }
                                                }
                                            });
                                        }
                                    }
                                }.bind(that) 
                            });
                        });
                    } catch (error) {
                        console.error("Excel işleme hatası:", error);
                    }
                };
                reader.readAsBinaryString(oFile);
            },



            checkForExistingRecords: function (oEvent) {
                this.uploadExcelData(oEvent);
            },



            onPress: function (oEvent, sPaymentorder) {

                var oSelectedItem = oEvent.getSource();
                var oContext = oSelectedItem.getBindingContext("mainModel");

                var oRowData = oContext.getObject();

                sPaymentorder = oRowData.Paymentorder;

                this.oMainModel.setProperty("/oRowData", sPaymentorder);
                this.oMainModel.setProperty("/oSelectData", oRowData);
                this.oMainModel.setProperty("/Items", []);
                this._loadItemsForPaymentorder(sPaymentorder);
                this._oRouter.navTo("detailShot");
            },


            onFileTypeChange: function (oEvent) {

                var sSelectedFileTypeKey = oEvent.getSource().getSelectedKey();

                var oSelectedItem = oEvent.getSource().getSelectedItem();

                var sSelectedFileTypeText = "";

                if (oSelectedItem) {
                    sSelectedFileTypeText = oSelectedItem.getText();
                }


                this.oMainModel.setProperty("/selectedFileTypeKey", sSelectedFileTypeKey);
                this.oMainModel.setProperty("/selectedFileTypeText", sSelectedFileTypeText);

                console.log("Selected Key:", sSelectedFileTypeKey);
                console.log("Selected Text:", sSelectedFileTypeText);
            },



            onSearch: function (oEvent) {
                var oView = this.getView();
                var oTable = oView.byId("table");
                var oBinding = oTable.getBinding("items");

                var sFreightOrder = oView.byId("_IDGenInput1").getValue();
                var sSourceLocation = oView.byId("_IDGenInput2").getValue();
                var sTenderStatus = oView.byId("_IDGenInput20").getValue();
                var sDriverName = oView.byId("_IDGenInput3").getValue();
                var sNumberPlate = oView.byId("_IDGenInput4").getValue();
                var sExitDate = this.oMainModel.getProperty("/sExitDate");
                var formattedDate;
                
                if (sExitDate) {
                    var oDate = new Date(sExitDate.values ? sExitDate.values[0] : sExitDate); 

                    var day = String(oDate.getDate()).padStart(2, '0');
                    var month = String(oDate.getMonth() + 1).padStart(2, '0');
                    var year = oDate.getFullYear();

                    formattedDate = day + "." + month + "." + year;
                }

                var aFilters = [];

                if (sFreightOrder) {
                    aFilters.push(new Filter("Paymentorder", FilterOperator.Contains, sFreightOrder));
                }
                if (sSourceLocation) {
                    aFilters.push(new Filter("Payercompany", FilterOperator.Contains, sSourceLocation));
                }
                if (sTenderStatus) {
                    aFilters.push(new Filter("Status", FilterOperator.Contains, sTenderStatus));
                }
                if (sDriverName) {
                    aFilters.push(new Filter("CreatedBy", FilterOperator.Contains, sDriverName));
                }
                if (sNumberPlate) {
                    aFilters.push(new Filter("LastChangedBy", FilterOperator.Contains, sNumberPlate));
                }
                if (formattedDate) {
                    aFilters.push(new Filter("Paymentdate", FilterOperator.Contains, formattedDate));
                }

                oBinding.filter(aFilters);
            },

            onFilterChange: function (oEvent) {
                this.onSearch();
            },

            onAfterVariantLoad: function (oEvent) {
                this.onSearch();
            },
            handleChange: function (oEvent) {
                var oDateTimePicker = oEvent.getSource();
                var sValue = oEvent.getParameter("value");

                if (!sValue) {
                    oDateTimePicker.setValueState("Error");
                } else {
                    oDateTimePicker.setValueState("None");
                }
            },
            onChange: function (oEvent) {
                var oView = this.getView();
                var oTable = oView.byId("table");
                var oBinding = oTable.getBinding("items");

                var sExitDate = oView.byId("dynamic-range4242").getValue();
                var aFilters = [];

                this.oMainModel.setProperty("/sExitDate", sExitDate);
                // oBinding.filter(aFilters); 
            },

            onTempDownload: function (oEvent) {

                const temp = [
                    "Teminat Numarası", "İşlem Numarası", "Teminat Tipi", "İlgili Kişi", "Şirket Adı", "Şirket Adresi",
                    "Şirket Kodu", "Ürün Türü", "İşlem Tipi", "Muhatap", "Tutar", "Para Birimi",
                    "Vade Başlangıcı", "Vade Sonu", "Sözleşme Tarihi"
                ];
                const wb = XLSX.utils.book_new();
                const ws = XLSX.utils.aoa_to_sheet([temp]);

                XLSX.utils.book_append_sheet(wb, ws, "Teminat listesi");

                XLSX.writeFile(wb, "Template.xlsx");
            },
            onCloseDialog: function () {
                if (this.pDialog) {
                    this._resetDialogContent();
                    this.pDialog.close();
                }
            },
            _resetDialogContent: function () {

                var oFileUploader = Fragment.byId("uploadDialogSet2", "setUpload");
                var oVBox = Fragment.byId("uploadDialogSet2", "DGenVBox_excel");

                if (oFileUploader) {
                    oFileUploader.setValue(""); 
                }

                if (oVBox) {
                    oVBox.destroyItems();
                }

                var oInputs = [
                    Fragment.byId("uploadDialogSet2", "someInput1"),
                    Fragment.byId("uploadDialogSet2", "someInput2"),
                ];

                oInputs.forEach(function (oInput) {
                    if (oInput) {
                        oInput.setValue(""); 
                    }
                });
            },
        };
    });