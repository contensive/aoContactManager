using System;
using System.Collections.Generic;
using Contensive.Addons.ContactManager.Controllers;
using Contensive.BaseClasses;
using Contensive.Models.Db;

namespace Contensive.Addons.ContactManager.Views {
    /// <summary>
    /// Search result list form of the Contact Manager
    /// </summary>
    public sealed class ListView {
        // 
        // =================================================================================
        // 
        /// <summary>
        /// Processes a list form button, including the group tool, and returns the form to display next
        /// </summary>
        public static Constants.FormIdEnum processRequest(CPBaseClass cp, Controllers.ApplicationController ae, RequestModel request) {
            var resultFormId = Constants.FormIdEnum.FormList;
            try {
                switch (request.Button ?? "") {
                    case Constants.ButtonNewSearch: {
                            ae.userProperties.contactSearchCriteria = "";
                            ae.userProperties.contactGroupCriteria = "";
                            request.FormID = Constants.FormIdEnum.FormSearch;
                            resultFormId = Constants.FormIdEnum.FormSearch;
                            break;
                        }
                    case Constants.ButtonApply: {
                            // 
                            // Add to or remove from group
                            // 
                            //
                            // -- Execute verifies the token before any button is processed; checked again here so bulk actions can never run without it
                            if (!cp.Html.VerifyFormCsrf()) {
                                ae.statusMessage = $"<P>{ContactManagerAddon.csrfFailedMessage}<P>";
                                return Constants.FormIdEnum.FormList;
                            }
                            string SQLCriteria = "(1=1)";
                            string SearchCaption = "";
                            buildSearch(cp, ae, ref SQLCriteria, ref SearchCaption, out string searchWarning);
                            if (!string.IsNullOrEmpty(searchWarning) && request.GroupToolSelect != 0) {
                                ae.statusMessage = $"<P>{searchWarning} No one in the search results was changed.<P>";
                            }
                            string GroupName;
                            int RowPointer;
                            int memberID;
                            string SQL;
                            switch (request.GroupToolAction) {
                                case Constants.GroupToolActionEnum.AddToGroup: {
                                        // 
                                        // ----- Add to Group
                                        // 
                                        if (request.GroupID == 0) {
                                            // 
                                            // Group required and not provided
                                            // 
                                            cp.UserError.Add("Please select a Target Group for this operation");
                                        } else if (request.GroupToolSelect == 0) {
                                            //
                                            // Add selection to Group (only if not already a member)
                                            //
                                            if (request.RowCount > 0) {
                                                GroupName = cp.Group.GetName(request.GroupID.ToString());
                                                var loopTo = request.RowCount - 1;
                                                for (RowPointer = 0; RowPointer <= loopTo; RowPointer++) {
                                                    if (cp.Doc.GetBoolean("M." + RowPointer)) {
                                                        memberID = cp.Doc.GetInteger("MID." + RowPointer);
                                                        var existingRules = DbBaseModel.createList<MemberRuleModel>(cp, $"(MemberID={memberID})and(GroupID={request.GroupID})");
                                                        if (existingRules.Count == 0) {
                                                            cp.Group.AddUser(GroupName, memberID);
                                                        }
                                                    }
                                                }
                                            }
                                        } else {
                                            //
                                            // Add everyone in search criteria to this group (only members not already in group)
                                            //
                                            int CCID = cp.Content.GetID("Member Rules");
                                            // -- the join is needed because group criteria reference ccMemberRules; distinct adds each person once
                                            string sqlGroupId = cp.Db.EncodeSQLNumber(request.GroupID);
                                            SQL = $"insert into ccMemberRules (Active,ContentControlID,GroupID,MemberID) select distinct 1,{cp.Db.EncodeSQLNumber(CCID)},{sqlGroupId},ccMembers.ID from ccMembers left join ccMemberRules on ccMemberRules.MemberID=ccMembers.ID where ({SQLCriteria}) and not exists (select 1 from ccMemberRules r where r.MemberID=ccMembers.ID and r.GroupID={sqlGroupId})";


                                            cp.Db.ExecuteNonQuery(SQL);
                                        }
                                        resultFormId = Constants.FormIdEnum.FormList;
                                        break;
                                    }
                                case Constants.GroupToolActionEnum.RemoveFromGroup: {
                                        // 
                                        // ----- Remove From Group
                                        // 
                                        if (request.GroupID == 0) {
                                            // 
                                            // Group required and not provided
                                            // 
                                            cp.UserError.Add("Please select a Target Group for this operation");
                                        } else if (request.GroupToolSelect == 0) {
                                            // 
                                            // Remove selection from Group
                                            // 
                                            if (request.RowCount > 0) {
                                                GroupName = cp.Group.GetName(request.GroupID.ToString());
                                                var loopTo1 = request.RowCount - 1;
                                                for (RowPointer = 0; RowPointer <= loopTo1; RowPointer++) {
                                                    if (cp.Doc.GetBoolean("M." + RowPointer)) {
                                                        memberID = cp.Doc.GetInteger("MID." + RowPointer);
                                                        cp.Content.Delete("Member Rules", $"(GroupID={cp.Db.EncodeSQLNumber(request.GroupID)})and(MemberID={cp.Db.EncodeSQLNumber(memberID)})");
                                                    }
                                                }
                                            }
                                        } else {
                                            // 
                                            // Remove everyone in search criteria from this group
                                            // 
                                            SQL = $"delete from ccMemberRules where GroupID={cp.Db.EncodeSQLNumber(request.GroupID)} and MemberID in (select ccMembers.ID from (ccMembers left join ccMemberRules on ccMemberRules.MemberID=ccMembers.ID) where {SQLCriteria})";




                                            cp.Db.ExecuteNonQuery(SQL);
                                        }

                                        break;
                                    }
                                case Constants.GroupToolActionEnum.ExportGroup: {
                                        // 
                                        // ----- Export
                                        // 
                                        cp.Utils.AppendLog("ListFormController.ProcessRequest, export");
                                        // 
                                        bool Aborttask = false;
                                        if (true) {
                                            string ExportName = SearchCaption;
                                            if (request.GroupToolSelect == 0) {
                                                string RowSQL;
                                                // 
                                                // Export selection from Group
                                                // 
                                                ExportName = "Selected rows from " + ExportName;
                                                RowSQL = "";
                                                if (request.RowCount > 0) {
                                                    GroupName = cp.Group.GetName(request.GroupID.ToString());
                                                    var loopTo2 = request.RowCount - 1;
                                                    for (RowPointer = 0; RowPointer <= loopTo2; RowPointer++) {
                                                        if (cp.Doc.GetBoolean("M." + RowPointer)) {
                                                            memberID = cp.Doc.GetInteger("MID." + RowPointer);
                                                            RowSQL = RowSQL + "OR(ccMembers.ID=" + memberID + ")";
                                                        }
                                                    }
                                                    if (string.IsNullOrEmpty(RowSQL)) {
                                                        // 
                                                        // nothing selected, abort export
                                                        // 
                                                        Aborttask = true;
                                                        ae.statusMessage = "<P>You requested to only download the selected entries, and none were selected.<P>";
                                                    } else if (string.IsNullOrEmpty(SQLCriteria)) {
                                                        // 
                                                        // This is the only criteria
                                                        // 
                                                        SQLCriteria = $" WHERE({RowSQL.Substring(2)})";
                                                    } else {
                                                        //
                                                        // Add this criteria to the previous
                                                        //
                                                        SQLCriteria = $"{SQLCriteria} And({RowSQL.Substring(2)})";
                                                    }
                                                }
                                            } else {
                                                // 
                                                // Export the search criteria
                                                // 
                                            }
                                            if (!Aborttask) {
                                                string SQLFrom = "ccMembers";
                                                if (!string.IsNullOrEmpty(ae.userProperties.contactGroupCriteria)) {
                                                    SQLFrom = "(" + SQLFrom + " left join ccMemberRules on ccMemberRules.MemberID=ccMembers.ID )";
                                                }
                                                int ContentID = ae.userProperties.contactContentID;
                                                var cs = cp.CSNew();
                                                cs.Open("Content Fields", "ContentID=" + ContentID, "EditSortPriority", true, "Name,Caption,Type,LookupContentID");
                                                string SelectList = "";
                                                string FieldNameList = "";
                                                while (cs.OK()) {
                                                    string FieldName = cs.GetText("name");
                                                    switch (cs.GetInteger("type")) {
                                                        case Constants.FieldTypeLookup: {
                                                                // 
                                                                // just add the ID into the list
                                                                // 
                                                                SelectList = SelectList + ",ccMembers." + FieldName;
                                                                FieldNameList = FieldNameList + "," + FieldName;
                                                                break;
                                                            }
                                                        case Constants.FieldTypeFileText: {
                                                                break;
                                                            }
                                                        // 
                                                        // read file for text - skip field
                                                        // 
                                                        // no field involved, skip it
                                                        case Constants.FieldTypeRedirect:
                                                        case Constants.FieldTypeManyToMany: {
                                                                break;
                                                            }

                                                        default: {
                                                                // 
                                                                // just add value
                                                                SelectList = SelectList + ",ccMembers." + FieldName;
                                                                FieldNameList = FieldNameList + "," + FieldName;
                                                                break;
                                                            }
                                                    }
                                                    cs.GoNext();
                                                }
                                                cs.Close();
                                                if (string.IsNullOrEmpty(SelectList)) {
                                                    ae.statusMessage = "<P>There was a problem requesting your download.<P>";
                                                } else {
                                                    SelectList = SelectList.Substring(1);
                                                    if (!string.IsNullOrEmpty(FieldNameList)) {
                                                        FieldNameList = FieldNameList.Substring(1);
                                                    }
                                                    // ExportName = CStr(Now()) & " snapshot of " & LCase(ExportName)
                                                    SQL = "select Distinct " + SelectList + " from " + SQLFrom + " where " + SQLCriteria;
                                                    // 
                                                    // --- tmp only -- need a new api method to cp.addon,executeAsync( addonid, dictionaryofArgs, DownloadName, downloadfilename )
                                                    // 
                                                    // todo - download feature disabled, DownloadModel and TaskModel.resultDownloadId removed from platform
                                                    ae.statusMessage = "<P>The download feature is temporarily disabled.<P>";
                                                    //var addon = DbBaseModel.create<AddonModel>(cp, Constants.addonGuidExportCSV);
                                                    //if (addon is null) {
                                                    //    //
                                                    //    ae.statusMessage = "<P>There was a problem requesting your download. The Csv Export Addon is not installed.<P>";
                                                    //} else {
                                                    //    ae.statusMessage = "<P>Your download request has been submitted and will be available on the <a href=" + cp.Site.GetText("adminurl") + "?af=30>Download Requests</a> page shortly.<P>";
                                                    //    //
                                                    //    var download = DbBaseModel.addDefault<DownloadModel>(cp);
                                                    //    download.name = "Contact Manager Export by " + cp.User.Name + ", " + DateTime.Now.ToString();
                                                    //    download.requestedBy = cp.User.Id;
                                                    //    download.dateRequested = DateTime.Now;
                                                    //    download.filename.content = Environment.NewLine;
                                                    //    download.filename.filename = ContactManager.Controllers.GenericController.getVirtualRecordUnixPathFilename(DownloadModel.tableMetadata.tableNameLower, "filename", download.id, "export.csv");
                                                    //    download.save(cp);
                                                    //    //
                                                    //    var args = new Dictionary<string, string>() { { "sql", SQL } };
                                                    //    //
                                                    //    var cmdDetail = new TaskModel.CmdDetailClass() {
                                                    //        addonId = addon.id,
                                                    //        addonName = addon.name,
                                                    //        args = args
                                                    //    };
                                                    //    //
                                                    //    var task = DbBaseModel.addDefault<TaskModel>(cp);
                                                    //    task.name = "addon [#" + cmdDetail.addonId + "," + cmdDetail.addonName + "]";
                                                    //    task.cmdDetail = cp.JSON.Serialize(cmdDetail);
                                                    //    task.resultDownloadId = download.id;
                                                    //    task.save(cp);
                                                    //}
                                                }
                                            }
                                        }
                                        resultFormId = Constants.FormIdEnum.FormList;
                                        break;
                                    }
                                case Constants.GroupToolActionEnum.SetGroupEmail: {
                                        // 
                                        // ----- Set AllowBulkEmail field
                                        // 
                                        if (request.GroupToolSelect == 0) {
                                            // 
                                            // Just selection
                                            // 
                                            int RecordCnt = 0;
                                            if (request.RowCount > 0) {
                                                GroupName = cp.Group.GetName(request.GroupID.ToString());
                                                var loopTo3 = request.RowCount - 1;
                                                for (RowPointer = 0; RowPointer <= loopTo3; RowPointer++) {
                                                    if (cp.Doc.GetBoolean("M." + RowPointer)) {
                                                        memberID = cp.Doc.GetInteger("MID." + RowPointer);
                                                        cp.Db.ExecuteNonQuery($"update ccMembers set AllowBulkEmail=1 where ID={cp.Db.EncodeSQLNumber(memberID)}");
                                                        RecordCnt += 1;
                                                    }
                                                }
                                            }
                                            ae.statusMessage = "<P>Allow Group Email was set for " + RecordCnt + " people.<P>";
                                        } else {
                                            // 
                                            // Set for everyone in search criteria
                                            // 
                                            SQL = $"Update ccMembers set AllowBulkEmail=1 where ID in (select distinct ccMembers.ID from (ccMembers left join ccMemberRules on ccMemberRules.MemberID=ccMembers.ID) where {SQLCriteria})";




                                            cp.Db.ExecuteNonQuery(SQL);
                                            ae.statusMessage = "<P>Allow Group Email was set for all people in this selection.<P>";
                                        }

                                        break;
                                    }
                            }

                            break;
                        }
                }
            } catch (Exception ex) {
                // 
                cp.Utils.AppendLog($"ListView.processRequest, exception [{ex}]");
                // 
                cp.Site.ErrorReport(ex);
                throw;
            }
            return resultFormId;
        }
        // 
        // =================================================================================
        // 
        /// <summary>
        /// Builds the list of people matching the saved search
        /// </summary>
        public static string getResponse(CPBaseClass cp, Controllers.ApplicationController ae) {
            string result = "";
            try {
                // 
                if (true) {
                    var layout = cp.AdminUI.CreateLayoutBuilder();
                    // 
                    bool IsAdmin = cp.User.IsAdmin;
                    string TextTest = cp.Doc.GetText(Constants.RequestNamePageSize);
                    int pageSize;
                    if (string.IsNullOrEmpty(TextTest)) {
                        pageSize = cp.Utils.EncodeInteger(cp.Visit.GetText("cmPageSize", "50"));
                    } else {
                        pageSize = cp.Utils.EncodeInteger(TextTest);
                        cp.Visit.SetProperty("cmPageSize", pageSize.ToString());
                    }
                    if (pageSize == 0) {
                        pageSize = 50;
                    }
                    //
                    // -- the cell array and the query are sized from pageSize, so keep it in a sane range
                    pageSize = Math.Max(1, Math.Min(500, pageSize));
                    int PageNumber = cp.Doc.GetInteger(Constants.RequestNamePageNumber);
                    if (PageNumber == 0) {
                        PageNumber = 1;
                    }
                    int GroupID = cp.Doc.GetInteger("GroupID");
                    int GroupToolAction = cp.Doc.GetInteger("GroupToolAction");
                    string AdminURL = cp.Site.GetText("adminurl");
                    int ColumnMax = 5;
                    // 
                    int TopCount = PageNumber * pageSize;
                    string[] ColCaption;
                    // 
                    ColCaption = new string[ColumnMax + 1];
                    string[] ColAlign;
                    ColAlign = new string[ColumnMax + 1];
                    string[] ColWidth;
                    ColWidth = new string[ColumnMax + 1];
                    bool[] ColSortable;
                    ColSortable = new bool[ColumnMax + 1];
                    string[,] Cells;
                    Cells = new string[pageSize + 1, ColumnMax + 1];
                    // 
                    int SortColPtr = 3;
                    TextTest = cp.Visit.GetText("cmSortColumn", "");
                    if (!string.IsNullOrEmpty(TextTest)) {
                        SortColPtr = cp.Utils.EncodeInteger(TextTest);
                    }
                    SortColPtr = AdminUIController.getReportSortColumnPtr(cp, SortColPtr);
                    if ((SortColPtr.ToString() ?? "") != (TextTest ?? "")) {
                        cp.Visit.SetProperty("cmSortColumn", SortColPtr.ToString());
                    }
                    string SQLOrderDir = "";
                    if (AdminUIController.getReportSortType(cp) == 2) {
                        SQLOrderDir = " Desc";
                    }
                    // 
                    // Headers
                    // 
                    int CPtr = 0;
                    ColCaption[CPtr] = "<input type=checkbox id=\"cmSelectAll\">";
                    // ColCaption(CPtr) = "<INPUT TYPE=CheckBox OnClick=""CheckInputs('DelCheck',this.checked);""><BR><img src=/cclib/images/spacer.gif width=10 height=1>"
                    ColAlign[CPtr] = "center";
                    ColWidth[CPtr] = "30px";
                    ColSortable[CPtr] = false;
                    CPtr += 1;
                    // 
                    ColCaption[CPtr] = "Name";
                    ColAlign[CPtr] = "left";
                    ColWidth[CPtr] = "";
                    ColSortable[CPtr] = true;
                    int DefaultSortColumnPtr = CPtr;
                    string SQLOrderBy = "";
                    if (CPtr == SortColPtr) {
                        SQLOrderBy = "Order By ccMembers.Name";
                    }
                    CPtr += 1;
                    // 
                    ColCaption[CPtr] = "Organization";
                    ColAlign[CPtr] = "left";
                    ColWidth[CPtr] = "20%";
                    ColSortable[CPtr] = true;
                    if (CPtr == SortColPtr) {
                        SQLOrderBy = "Order By Organizations.Name";
                    }
                    CPtr += 1;
                    // 
                    ColCaption[CPtr] = "Phone";
                    // ColCaption(CPtr) = "Phone<BR><img src=/cclib/images/spacer.gif width=100 height=1>"
                    ColAlign[CPtr] = "left";
                    ColWidth[CPtr] = "20%";
                    ColSortable[CPtr] = true;
                    if (CPtr == SortColPtr) {
                        SQLOrderBy = "Order By ccMembers.Phone";
                    }
                    CPtr += 1;
                    // 
                    ColCaption[CPtr] = "email";
                    // ColCaption(CPtr) = "email<BR><img src=/cclib/images/spacer.gif width=150 height=1>"
                    ColAlign[CPtr] = "left";
                    ColWidth[CPtr] = "20%";
                    ColSortable[CPtr] = true;
                    if (CPtr == SortColPtr) {
                        SQLOrderBy = "Order By ccMembers.Email";
                    }
                    CPtr += 1;
                    string RQS = cp.Doc.RefreshQueryString;
                    // 
                    // SubTab Menu
                    // 
                    RQS = cp.Doc.RefreshQueryString;
                    RQS = cp.Utils.ModifyQueryString(RQS, "tab", "", false);
                    string Criteria = "(1=1)";
                    string SearchCaption = "";
                    buildSearch(cp, ae, ref Criteria, ref SearchCaption, out string searchWarning);
                    // 
                    // Get DataRowCount
                    // This had been commented out - but it is needed for the "matches found" caption
                    // 
                    string SQL = $"select count(distinct ccMembers.ID) as cnt from ccMembers left join ccMemberRules on ccMemberRules.MemberID=ccMembers.ID where {Criteria}";
                    using (var CS = cp.CSNew()) {
                        CS.OpenSQL(SQL);
                        var DataRowCount = default(int);
                        if (CS.OK()) {
                            DataRowCount = CS.GetInteger("cnt");
                        }
                        CS.Close();
                        // 
                        // Get Data
                        // 
                        string DefaultName = "Guest";
                        SQL = "Select distinct Top " + TopCount + " ccMembers.name,ccMembers.FirstName,ccMembers.LastName,ccMembers.ID, ccMembers.ContentControlID, ccMembers.Visits, ccMembers.LastVisit, ccMembers.Phone, ccMembers.Email,Organizations.Name as OrgName from ((ccMembers left join organizations on Organizations.ID=ccMembers.OrganizationID) left join ccMemberRules on ccMemberRules.MemberID=ccMembers.ID) where " + Criteria + SQLOrderBy + SQLOrderDir;




                        CS.OpenSQL(SQL, "", pageSize, PageNumber);
                        int RowPointer = 0;
                        if (!CS.OK()) {
                            Cells[0, 3] = "This search returned no results";
                            RowPointer = 1;
                        } else {
                            // DataRowCount = Main.GetCSRowCount(CS)
                            while (CS.OK() & RowPointer < pageSize) {
                                CPtr = 0;
                                int RecordID = CS.GetInteger("ID");
                                string CheckBox = cp.Html.CheckBox("M." + RowPointer, false, "cmSelect");
                                Cells[RowPointer, CPtr] = CheckBox + cp.Html.Hidden("MID." + RowPointer, RecordID.ToString());
                                CPtr += 1;
                                string RecordName = CS.GetText("name");
                                RecordName = string.IsNullOrEmpty(RecordName) ? $"{DefaultName}&nbsp;{RecordID}" : cp.Utils.EncodeHTML(RecordName);
                                Cells[RowPointer, CPtr] = $"<a href=\"?{RQS}&{Constants.RequestNameMemberID}={RecordID}\">{RecordName}</a>";
                                CPtr += 1;
                                Cells[RowPointer, CPtr] = cp.Utils.EncodeHTML(CS.GetText("OrgName"));
                                CPtr += 1;
                                Cells[RowPointer, CPtr] = cp.Utils.EncodeHTML(CS.GetText("phone"));
                                CPtr += 1;
                                Cells[RowPointer, CPtr] = cp.Utils.EncodeHTML(CS.GetText("email"));
                                CPtr += 1;
                                RowPointer += 1;
                                CS.GoNext();
                            }
                        }
                        CS.Close();
                        result += cp.Html.Hidden("M.Count", RowPointer.ToString());
                        string BlankPanel = "<div class=\"cmBody ccPanel3DReverse\">x</div>";
                        string RowPageSize = $"<TABLE border=0 cellpadding=4 cellspacing=0 width=500><TR><td class=\"p-1 APLeft\">Rows Per Page</TD><td class=\"p-1 APRight\">{cp.Html5.InputText(Constants.RequestNamePageSize, 4, pageSize.ToString())}</TD></TR></Table>";




                        string RowGroups = $"<TABLE border=0 cellpadding=4 cellspacing=0 width=500><TR><td class=\"p-1 APLeft\" valign=top>Actions</TD><td class=\"p-1 APRight\"><div class=\"APRight\">Source Contacts</div><div class=\"form-check\"><div class=\"APRight form-check\">{cp.Html5.RadioBox("GroupToolSelect", 0, 0, "form-check-input", "js-source-on-page")}&nbsp;<label for=\"js-source-on-page\">Only those selected on this page</label></div><div class=\"APRight form-check\"><input class=\"form-check-input\" type=radio name=GroupToolSelect value=1 id=\"js-source-everyone\">&nbsp;<label for=\"js-source-everyone\">Everyone in search results</label></div><div style=\"border-top:1px solid black;border-bottom:1px solid white;margin-top:4px;margin-bottom:4px;\"></div><div class=APRight>Perform Action</div><div class=\"APRight form-check\">{cp.Html5.RadioBox("GroupToolAction", 0, 0, "form-check-input", "js-action-none")} <label for=\"js-action-none\">No Action</label></div><div class=\"APRight form-check\">{cp.Html5.RadioBox("GroupToolAction", 1, 0, "form-check-input", "js-action-add")} <label for=\"js-action-add\">Add to Target Group</label></div><div class=\"APRight form-check\">{cp.Html5.RadioBox("GroupToolAction", 2, 0, "form-check-input", "js-action-remove")} <label for=\"js-action-remove\">Remove from Target Group</label></div><div class=\"APRight form-check\">{cp.Html5.RadioBox("GroupToolAction", 3, 0, "form-check-input", "js-action-export")} <label for=\"js-action-export\">Export comma delimited file</label></div><div class=\"APRight form-check\">{cp.Html5.RadioBox("GroupToolAction", 4, 0, "form-check-input", "js-action-allowEmail")} <label for=\"js-action-allowEmail\">Set Allow Group Email</label></div><div style=\"border-top:1px solid black;border-bottom:1px solid white;margin-top:4px;margin-bottom:4px;\"></div><div class=APRight style=\"padding-bottom:6px;\">Target Group</div><div class=\"APRight form-check\">{cp.Html.SelectContent("GroupID", GroupID.ToString(), "Groups", "", "Select Target Group", "form-select")}</div></div></TD></TR></Table>";



















                        string ActionPanel = $"{Environment.NewLine}<style>.contactManager .APLeft{{width:100px;text-align:left;}}.contactManager .APRight{{text-align:left;}}.contactManager .APRightIndent{{text-align:left;padding-left:10px;}}</style>{Environment.NewLine}{BlankPanel.Replace("x", RowPageSize)}{BlankPanel.Replace("x", RowGroups)}";









                        string PostTableCopy = "<div class=\"cmBody ccPanel3D\">" + ActionPanel + "</div>" + cp.Html.Hidden("M.Count", RowPointer.ToString()) + cp.Html.Hidden(Constants.RequestNameFormID, Convert.ToInt32((int)Constants.FormIdEnum.FormList).ToString()) + "";



                        // 
                        // Header
                        // 
                        string Description = "This is a list of people that satisfy the current search criteria. Create a new search to change the criteria. Use the tools at the bottom to make changes to this selection.</p>" +
                            "<p>" + DataRowCount + " Matches found" + ae.statusMessage;


                        string PreTableCopy = "";
                        string Body = AdminUIController.getReport2(cp, RowPointer, ColCaption, ColAlign, ColWidth, Cells, pageSize, PageNumber, PreTableCopy, PostTableCopy, DataRowCount, "ccPanel", ColSortable, SortColPtr);
                        // 
                        // Assemble page
                        layout.body = Body;
                        layout.description = Description;
                        layout.failMessage = "";
                        layout.includeBodyColor = true;
                        layout.includeBodyPadding = true;
                        layout.infoMessage = "";
                        layout.isOuterContainer = true;
                        layout.portalSubNavTitleList = new System.Collections.Generic.List<string>();
                        layout.successMessage = "";
                        layout.title = "Contact Manager";
                        layout.warningMessage = searchWarning;
                        layout.addFormButton(Constants.ButtonApply);
                        layout.addFormButton(Constants.ButtonNewSearch);
                        // 
                        result = layout.getHtml();
                    }
                }
            } catch (Exception ex) {
                cp.Site.ErrorReport(ex);
                throw;
            }
            return result;
        }
        // 
        // =================================================================================
        /// <summary>
        /// 
        /// </summary>
        /// <param name="cp"></param>
        /// <param name="ae"></param>
        /// <param name="return_Criteria"></param>
        /// <param name="return_SearchCaption"></param>
        public static void buildSearch(CPBaseClass cp, Controllers.ApplicationController ae, ref string return_Criteria, ref string return_SearchCaption) {
            buildSearch(cp, ae, ref return_Criteria, ref return_SearchCaption, out _);
        }
        // 
        // =================================================================================
        /// <summary>
        /// Builds the SQL criteria and caption for the saved search. A saved criterion whose field is not a valid people field
        /// fails closed: it adds AND(1=0) so the search, and every bulk action that uses it, matches no one.
        /// </summary>
        /// <param name="cp"></param>
        /// <param name="ae"></param>
        /// <param name="return_Criteria"></param>
        /// <param name="return_SearchCaption"></param>
        /// <param name="return_Warning">Empty, or a message for the admin when a criterion was rejected</param>
        public static void buildSearch(CPBaseClass cp, Controllers.ApplicationController ae, ref string return_Criteria, ref string return_SearchCaption, out string return_Warning) {
            return_Warning = "";
            try {
                string LookupName;
                int ContactContentID;
                string ContactGroupCriteria;
                string ContactSearchCriteria;
                string[] CriteriaValues;
                int CriteriaCount;
                int CriteriaPointer;
                string[] FieldParms;
                string SQLValue;
                string[] GroupIDs;
                string GroupDelimiter;
                var GroupPtr = default(int);
                string SQLNow;
                string SQL;
                string FieldCaption;
                var FieldContentLookupID = default(int);
                string FieldContentLookupName;
                // 
                ContactContentID = cp.Content.GetID("people");
                ContactGroupCriteria = ae.userProperties.contactGroupCriteria;
                ContactSearchCriteria = ae.userProperties.contactSearchCriteria;
                return_SearchCaption = "";
                string hint = "";
                // 
                // Search Criteria Fields  (crlf FieldName tab FieldType tab FieldVAlue tab Operator)
                // 
                if (!string.IsNullOrEmpty(ContactSearchCriteria)) {
                    hint += ",110";
                    CriteriaValues = ContactSearchCriteria.Split(new[] { Environment.NewLine }, StringSplitOptions.None);
                    CriteriaCount = CriteriaValues.Length;
                    var loopTo = CriteriaCount - 1;
                    for (CriteriaPointer = 0; CriteriaPointer <= loopTo; CriteriaPointer++) {
                        hint += ",120";
                        if (!string.IsNullOrEmpty(CriteriaValues[CriteriaPointer])) {
                            hint += ",130";
                            FieldParms = CriteriaValues[CriteriaPointer].Split('\t');
                            //
                            // -- a malformed saved criterion fails closed (no rows), never silently widens the search
                            if (FieldParms.Length - 1 < 3) {
                                return_Criteria += "AND(1=0)";
                                return_Warning = "The saved search includes an unreadable criterion, so it matches no one. Click New Search to create a new search.";
                                continue;
                            }
                            if (FieldParms.Length - 1 >= 3) {
                                // 
                                // Look up caption
                                // 
                                FieldCaption = "";
                                bool fieldFound = false;
                                SQL = $"select caption,LookupContentID from ccfields where name={cp.Db.EncodeSQLText(FieldParms[0])} and contentid={ContactContentID}";
                                using (var CS = cp.CSNew()) {
                                    CS.OpenSQL(SQL);
                                    if (CS.OK()) {
                                        fieldFound = true;
                                        FieldCaption = CS.GetText("caption");
                                        FieldContentLookupID = CS.GetInteger("LookupContentID");
                                    }
                                    CS.Close();
                                }
                                //
                                // -- the field name is spliced into the SQL below, so only accept a name that is a real field of people
                                // -- a rejected criterion fails closed (no rows), never silently widens the search
                                if (!fieldFound || !System.Text.RegularExpressions.Regex.IsMatch(FieldParms[0], "^[A-Za-z0-9_]+$")) {
                                    return_Criteria += "AND(1=0)";
                                    return_Warning = "The saved search includes a field that is not a valid people field, so it matches no one. Click New Search to create a new search.";
                                    continue;
                                }
                                if (string.IsNullOrEmpty(FieldCaption)) {
                                    FieldCaption = FieldParms[0];
                                    FieldContentLookupID = 0;
                                }
                                switch (cp.Utils.EncodeInteger(FieldParms[1])) {
                                    case Constants.FieldTypeLongText:
                                    case Constants.FieldTypeText: {
                                            // 
                                            // text
                                            // 
                                            hint += ",140";
                                            switch (FieldParms[3] ?? "") {
                                                case "1": {
                                                        // 
                                                        // is empty
                                                        // 
                                                        hint += ",150";
                                                        return_Criteria = return_Criteria + "AND((ccMembers." + FieldParms[0] + " is null)or(ccMembers." + FieldParms[0] + "=''))";
                                                        return_SearchCaption += ", " + FieldCaption + " is empty";
                                                        break;
                                                    }
                                                case "2": {
                                                        // 
                                                        // is not empty
                                                        // 
                                                        hint += ",160";
                                                        return_Criteria = return_Criteria + "AND(ccMembers." + FieldParms[0] + " is not null)";
                                                        return_SearchCaption += ", " + FieldCaption + " is not empty";
                                                        break;
                                                    }
                                                case "3": {
                                                        // 
                                                        // includes a string
                                                        // 
                                                        hint += ",170";
                                                        if (!string.IsNullOrEmpty(FieldParms[2])) {
                                                            SQLValue = cp.Db.EncodeSQLTextLike(FieldParms[2]);
                                                            return_Criteria = return_Criteria + "AND(ccMembers." + FieldParms[0] + " like " + SQLValue + ")";
                                                            return_SearchCaption += ", " + FieldCaption + " includes '" + FieldParms[2] + "'";
                                                        }

                                                        break;
                                                    }
                                            }

                                            break;
                                        }
                                    case Constants.FieldTypeLookup: {
                                            // 
                                            // Lookup
                                            // 
                                            hint += ",180";
                                            if (cp.Utils.EncodeInteger(FieldParms[2]) > 0) {
                                                LookupName = "";
                                                if (FieldContentLookupID != 0) {
                                                    FieldContentLookupName = cp.Content.GetRecordName("Content", FieldContentLookupID);
                                                    if (!string.IsNullOrEmpty(FieldContentLookupName) && int.TryParse(FieldParms[2], out _)) {
                                                        LookupName = cp.Content.GetRecordName(FieldContentLookupName, cp.Utils.EncodeInteger(FieldParms[2]));
                                                    }
                                                }
                                                if (string.IsNullOrEmpty(LookupName)) {
                                                    LookupName = FieldParms[2];
                                                }

                                                return_Criteria = return_Criteria + $"AND(ccMembers.{FieldParms[0]}={cp.Db.EncodeSQLNumber(cp.Utils.EncodeInteger(FieldParms[2]))})";
                                                return_SearchCaption += ", " + FieldCaption + " = " + LookupName;
                                            }
                                            break;
                                        }
                                    case Constants.FieldTypeDate: {
                                            // 
                                            // date
                                            // 
                                            hint += ",185";
                                            switch (cp.Utils.EncodeInteger(FieldParms[3])) {
                                                case 1: {
                                                        return_Criteria = return_Criteria + "AND(ccMembers." + FieldParms[0] + "=" + cp.Db.EncodeSQLDate(cp.Utils.EncodeDate(FieldParms[2])) + ")";
                                                        return_SearchCaption += ", " + FieldCaption + " = " + FieldParms[2];
                                                        break;
                                                    }
                                                case 2: {
                                                        return_Criteria = return_Criteria + "AND(ccMembers." + FieldParms[0] + ">" + cp.Db.EncodeSQLDate(cp.Utils.EncodeDate(FieldParms[2])) + ")";
                                                        return_SearchCaption += ", " + FieldCaption + " > " + FieldParms[2];
                                                        break;
                                                    }
                                                case 3: {
                                                        return_Criteria = return_Criteria + "AND(ccMembers." + FieldParms[0] + "<" + cp.Db.EncodeSQLDate(cp.Utils.EncodeDate(FieldParms[2])) + ")";
                                                        return_SearchCaption += ", " + FieldCaption + " < " + FieldParms[2];
                                                        break;
                                                    }
                                            }

                                            break;
                                        }
                                    case Constants.FieldTypeCurrency:
                                    case Constants.FieldTypeFloat:
                                    case Constants.FieldTypeInteger:
                                    case var @case when @case == Constants.FieldTypeLookup: {
                                            // 
                                            // number
                                            // 
                                            hint += ",190";
                                            switch (cp.Utils.EncodeInteger(FieldParms[3])) {
                                                case 1: {
                                                        return_Criteria = return_Criteria + "AND(ccMembers." + FieldParms[0] + "=" + cp.Db.EncodeSQLNumber(cp.Utils.EncodeNumber(FieldParms[2])) + ")";
                                                        return_SearchCaption += ", " + FieldCaption + " = " + FieldParms[2];
                                                        break;
                                                    }
                                                case 2: {
                                                        return_Criteria = return_Criteria + "AND(ccMembers." + FieldParms[0] + ">" + cp.Db.EncodeSQLNumber(cp.Utils.EncodeNumber(FieldParms[2])) + ")";
                                                        return_SearchCaption += ", " + FieldCaption + " > " + FieldParms[2];
                                                        break;
                                                    }
                                                case 3: {
                                                        return_Criteria = return_Criteria + "AND(ccMembers." + FieldParms[0] + "<" + cp.Db.EncodeSQLNumber(cp.Utils.EncodeNumber(FieldParms[2])) + ")";
                                                        return_SearchCaption += ", " + FieldCaption + " < " + FieldParms[2];
                                                        break;
                                                    }
                                            }

                                            break;
                                        }
                                    case Constants.FieldTypeBoolean: {
                                            // 
                                            // boolean
                                            // 
                                            hint += ",200";
                                            if (FieldParms[2].Equals("1")) {
                                                // 
                                                // 1 = search for true
                                                // 
                                                return_Criteria = return_Criteria + "AND(ccMembers." + FieldParms[0] + ">0)";
                                                return_SearchCaption += ", " + FieldCaption + " is true";
                                            } else if (FieldParms[2].Equals("2")) {
                                                // 
                                                // 2 = search for false
                                                // 
                                                return_Criteria = return_Criteria + "AND((ccMembers." + FieldParms[0] + "=0)or(ccMembers." + FieldParms[0] + " is null))";
                                                return_SearchCaption += ", " + FieldCaption + " is false";
                                            } else {
                                                // 
                                                // 0 = ignore
                                                // 
                                            }

                                            break;
                                        }

                                    default: {
                                            break;
                                        }
                                }
                            }
                        }
                    }
                }
                if (!string.IsNullOrEmpty(return_SearchCaption)) {
                    hint += ",210";
                    return_SearchCaption = return_SearchCaption.Substring(2);
                    return_SearchCaption = " where " + return_SearchCaption;
                }
                // 
                // Group Rules Criteria
                // 
                hint += ",220";
                if (ContactGroupCriteria.StartsWith(",")) {
                    ContactGroupCriteria = ContactGroupCriteria.Substring(1);
                }
                if (ContactGroupCriteria.EndsWith(",")) {
                    ContactGroupCriteria = ContactGroupCriteria.Substring(0, ContactGroupCriteria.Length - 1);
                }
                if (!string.IsNullOrEmpty(ContactGroupCriteria)) {
                    hint += ",230";
                    GroupIDs = ContactGroupCriteria.Split(',');
                    GroupDelimiter = "";
                    SQLNow = cp.Db.EncodeSQLDate(DateTime.Now);
                    if (GroupIDs.Length - 1 == 0) {
                        hint += ",240";
                        if (string.IsNullOrEmpty(return_SearchCaption)) {
                            return_SearchCaption = " in group '" + getGroupCaption(cp, cp.Utils.EncodeInteger(GroupIDs[GroupPtr])) + "'";
                        } else {
                            return_SearchCaption += ", in group '" + getGroupCaption(cp, cp.Utils.EncodeInteger(GroupIDs[GroupPtr])) + "'";
                        }
                        return_Criteria += $"AND((ccMemberRules.GroupID={cp.Db.EncodeSQLNumber(cp.Utils.EncodeInteger(GroupIDs[0]))})and((ccMemberRules.DateExpires is null)or(ccMemberRules.DateExpires>{SQLNow})))";
                    } else {
                        hint += ",250";
                        if (!string.IsNullOrEmpty(return_SearchCaption)) {
                            return_SearchCaption += ", in group(s) ";
                        } else {
                            return_SearchCaption = " in group(s) ";
                        }
                        string GroupCriteria = "";
                        var loopTo1 = GroupIDs.Length - 1;
                        for (GroupPtr = 0; GroupPtr <= loopTo1; GroupPtr++) {
                            hint += ",260";
                            GroupCriteria += $"OR((ccMemberRules.GroupID={cp.Db.EncodeSQLNumber(cp.Utils.EncodeInteger(GroupIDs[GroupPtr]))})and((ccMemberRules.DateExpires is null)or(ccMemberRules.DateExpires>{SQLNow})))";
                            // Criteria = Criteria & "AND(ccMemberRules.GroupID=GroupIDs(GroupPtr))"
                            if (GroupPtr == GroupIDs.Length - 1 & GroupPtr != 0) {
                                hint += ",270";
                                return_SearchCaption += " or '" + getGroupCaption(cp, cp.Utils.EncodeInteger(GroupIDs[GroupPtr])) + "'";
                            } else {
                                hint += ",280";
                                return_SearchCaption += GroupDelimiter + "'" + getGroupCaption(cp, cp.Utils.EncodeInteger(GroupIDs[GroupPtr])) + "'";
                            }
                            GroupDelimiter = ", ";
                        }
                        return_Criteria = return_Criteria + "and(" + GroupCriteria.Substring(2) + ")";
                    }
                }
                // 
                // Add Content Criteria
                // 
                hint += ",300";
                // If Not String.IsNullOrEmpty(return_Criteria) Then
                // return_Criteria = " WHERE " & Mid(return_Criteria, 4)
                // End If
                return;
            } catch (Exception ex) {
                cp.Site.ErrorReport(ex);
                throw;
            }

            // 
        }
        // 
        // =================================================================================
        // 
        private static string getGroupCaption(CPBaseClass cp, int groupId) {
            var @group = DbBaseModel.create<GroupModel>(cp, groupId);
            if (group is not null) {
                return string.IsNullOrWhiteSpace(group.name) ? group.caption : group.name;
            }
            return "";
        }
    }
}