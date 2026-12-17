
using Contensive.BaseClasses;

namespace Contensive.Addons.ContactManager {
    /// <summary>
/// requests processed by this form
/// </summary>
    public class RequestModel {
        /// <summary>
        /// Number of the tab selected
        /// </summary>
        public int TabNumber { get; set; }
        /// <summary>
        /// Name of the button the user clicked
        /// </summary>
        public string Button { get; set; }
        /// <summary>
        /// Id of the person shown on the detail form
        /// </summary>
        public int DetailMemberID { get; set; }
        /// <summary>
        /// Form to display, validated against the known forms
        /// </summary>
        public Constants.FormIdEnum FormID { get; set; }
        /// <summary>
        /// Number of rows submitted with the list form
        /// </summary>
        public int RowCount { get; set; }
        /// <summary>
        /// Id of the group selected in the group tool
        /// </summary>
        public int GroupID { get; set; }
        /// <summary>
        /// Action selected in the group tool, validated against the known actions
        /// </summary>
        public Constants.GroupToolActionEnum GroupToolAction { get; set; }
        /// <summary>
        /// Selection made in the group tool
        /// </summary>
        public int GroupToolSelect { get; set; }
        /// <summary>
        /// Sub-tab selected on the group selection tab
        /// </summary>
        public string SelectionGroupSubTab { get; set; }
        /// <summary>
        /// Sub-tab selected on the search selection tab
        /// </summary>
        public string SelectionSearchSubTab { get; set; }
        // 
        /// <summary>
        /// Reads the Contact Manager request values from the current document
        /// </summary>
        public RequestModel(CPBaseClass cp) {
            // 
            // todo - convert request names to Constants
            // 
            TabNumber = cp.Doc.GetInteger("tab");
            Button = cp.Doc.GetText("Button");
            DetailMemberID = cp.Doc.GetInteger(Constants.RequestNameMemberID);
            RowCount = cp.Doc.GetInteger("M.Count");
            GroupID = cp.Doc.GetInteger("GroupID");
            GroupToolSelect = cp.Doc.GetInteger("GroupToolSelect");
            SelectionGroupSubTab = cp.Doc.GetText("SelectionGroupSubTab");
            SelectionSearchSubTab = cp.Doc.GetText("SelectionSearchSubTab");
            // 
            int testAction = cp.Doc.GetInteger("GroupToolAction");
            GroupToolAction = testAction > 0 & testAction < 5 ? (Constants.GroupToolActionEnum)testAction : Constants.GroupToolActionEnum.nop;
            // 
            int testFormId = cp.Doc.GetInteger(Constants.RequestNameFormID);
            FormID = testFormId > 0 & testFormId < 4 ? (Constants.FormIdEnum)testFormId : Constants.FormIdEnum.FormUnknown;

        }
    }
}