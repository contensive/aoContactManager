using System;
using System.Diagnostics;

using Contensive.BaseClasses;

namespace Contensive.Addons.ContactManager.Views {
    /// <summary>
    /// Addon entry point for the Contact Manager tool; routes the request to the list, search or detail form
    /// </summary>
    public class ContactManagerAddon : AddonBaseClass {
        /// <summary>
        /// Message shown when a form post fails the CSRF check. Nothing is changed.
        /// </summary>
        internal const string csrfFailedMessage = "Your form could not be processed because it expired or did not come from this site. Nothing was changed. Please reload the Contact Manager and try again.";
        // 
        // =====================================================================================
        /// <summary>
        /// AddonDescription
        /// </summary>
        /// <param name="cp"></param>
        /// <returns></returns>
        public override object Execute(CPBaseClass cp) {
            string result = "";
            var sw = new Stopwatch();
            sw.Start();
            try {
                //
                // -- the tool edits people, passwords and group membership, administrators only
                if (!cp.User.IsAdmin) { return "You must be an administrator to use the Contact Manager."; }
                //
                // -- if not running inside a portal, redirect to run within the CRM portal
                if (!cp.AdminUI.EndpointContainsPortal()) {
                    return cp.AdminUI.RedirectToPortalFeature(Constants.guidCRMPortal, Constants.guidPortalFeatureContactManager, "");
                }
                //
                // -- initialize application. If authentication needed and not login page, pass true
                using (var ae = new Controllers.ApplicationController(cp, false)) {
                    var request = new RequestModel(cp);
                    cp.Doc.AddRefreshQueryString("tab", request.TabNumber.ToString());
                    // 
                    request.FormID = request.FormID != Constants.FormIdEnum.FormUnknown ? request.FormID : getDefaultFormId(request);
                    if (!string.IsNullOrEmpty(request.Button)) {
                        // 
                        // -- every button post can change data, so verify the form's CSRF token before processing anything
                        if (!cp.Html.VerifyFormCsrf()) {
                            return $"<div class=\"contactManager\"><p>{csrfFailedMessage}</p></div>";
                        }
                        // 
                        // ----- Process Previous Forms
                        // 
                        switch (request.FormID) {
                            case Constants.FormIdEnum.FormSearch: {
                                    // 
                                    request.FormID = SearchView.processRequest(cp, ae, request);
                                    break;
                                }
                            case Constants.FormIdEnum.FormList: {
                                    // 
                                    request.FormID = ListView.processRequest(cp, ae, request);
                                    break;
                                }
                            case Constants.FormIdEnum.FormDetails: {
                                    // 
                                    request.FormID = DetailView.processRequest(cp, request);
                                    break;
                                }
                        }
                    }
                    bool IsAdminPath = true;
                    // 
                    // ----- Output the next form
                    switch (request.FormID) {
                        case Constants.FormIdEnum.FormDetails: {
                                // 
                                result += DetailView.getResponse(cp, ae, request.DetailMemberID);
                                break;
                            }
                        case Constants.FormIdEnum.FormList: {
                                // 
                                result += ListView.getResponse(cp, ae);
                                break;
                            }

                        default: {
                                // 
                                result += SearchView.getResponse(cp, ae, IsAdminPath);
                                break;
                            }
                    }
                    // result = "<div class=ccbodyadmin>" & result & "</div>"
                    // 
                    // wrapper for style strength
                    result = $"<div class=\"contactManager\">{result}</div>";
                }
            } catch (Exception ex) {
                cp.Site.ErrorReport(ex);
                return "There was an error executing the Contact Manager.";
            }
            return result;
        }
        // 
        // ========================================================================
        /// <summary>
        /// return the default formId
        /// </summary>
        /// <param name="request"></param>
        /// <returns></returns>
        private Constants.FormIdEnum getDefaultFormId(RequestModel request) {
            if (request.DetailMemberID != 0)
                return Constants.FormIdEnum.FormDetails;
            return Constants.FormIdEnum.FormList;
            // If ((ae.userProperties.contactSearchCriteria <> "") Or (ae.userProperties.contactGroupCriteria <> "")) Then Return FormIdEnum.FormList
            // Return FormIdEnum.FormSearch
        }
    }
}