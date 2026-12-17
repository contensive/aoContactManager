using System;
using System.Collections.Generic;
using System.Net;
using System.Text;
using Contensive.BaseClasses;
using static Contensive.Addons.ContactManager.Constants;

namespace Contensive.Addons.ContactManager.Controllers {
    /// <summary>
    /// Helper methods that build HTML tags, buttons, forms and panels
    /// </summary>
    public static class HtmlController {
        //
        internal const string ButtonDelete = "  Delete  ";
        internal const string ButtonFileChange = "   Upload   ";
        internal const string ButtonFileDelete = "    Delete    ";
        internal const string ButtonClose = "  Close   ";
        internal const string ButtonAdd = "   Add    ";
        //
        //
        //====================================================================================================
        /// <summary>
        /// create an html block tag like div
        /// </summary>
        /// <param name="TagName"></param>
        /// <param name="InnerHtml"></param>
        /// <param name="HtmlName"></param>
        /// <param name="HtmlClass"></param>
        /// <param name="HtmlId"></param>
        /// <returns></returns>
        public static string genericBlockTag(string TagName, string InnerHtml, string HtmlClass, string HtmlId, string HtmlName) {
            var result = new StringBuilder("<");
            result.Append(TagName.Trim());
            result.Append(!string.IsNullOrEmpty(HtmlName) ? " name=\"" + HtmlName + "\"" : "");
            result.Append(!string.IsNullOrEmpty(HtmlClass) ? " class=\"" + HtmlClass + "\"" : "");
            result.Append(!string.IsNullOrEmpty(HtmlId) ? " id=\"" + HtmlId + "\"" : "");
            result.Append(">");
            result.Append(InnerHtml);
            result.Append("</");
            result.Append(TagName.Trim());
            result.Append(">");
            return result.ToString();
        }
        //
        /// <summary>
        /// Returns a block tag with the given inner HTML
        /// </summary>
        public static string genericBlockTag(string TagName, string InnerHtml) => genericBlockTag(TagName, InnerHtml, "", "", "");
        //
        /// <summary>
        /// Returns a block tag with the given inner HTML and class
        /// </summary>
        public static string genericBlockTag(string TagName, string InnerHtml, string HtmlClass) => genericBlockTag(TagName, InnerHtml, HtmlClass, "", "");
        //
        /// <summary>
        /// Returns a block tag with the given inner HTML, class and id
        /// </summary>
        public static string genericBlockTag(string TagName, string InnerHtml, string HtmlClass, string HtmlId) => genericBlockTag(TagName, InnerHtml, HtmlClass, HtmlId, "");
        //
        // ====================================================================================================
        //
        //public static string a(string innerHtml, string href) => "<a href=\"" + WebUtility.HtmlEncode(href) + "\">" + innerHtml + "</a>";
        /// <summary>
        /// Returns an anchor tag with an HTML-encoded href and a class
        /// </summary>
        public static string a(string innerHtml, string href, string htmlClass) => "<a href=\"" + WebUtility.HtmlEncode(href) + "\" class=\"" + htmlClass + "\">" + innerHtml + "</a>";
        //
        //====================================================================================================
        //
        //public static string li(string innerHtml) => genericBlockTag("li", innerHtml);
        ////
        //public static string li(string innerHtml, string htmlClass) => genericBlockTag("li", innerHtml, htmlClass, "");
        ////
        //public static string li(string innerHtml, string htmlClass, string htmlId) => genericBlockTag("li", innerHtml, htmlClass, htmlId);
        //
        //====================================================================================================
        //
        /// <summary>
        /// Returns a div with the given inner HTML
        /// </summary>
        public static string div(string innerHtml) => genericBlockTag("div", innerHtml);
        //
        /// <summary>
        /// Returns a div with the given inner HTML and class
        /// </summary>
        public static string div(string innerHtml, string htmlClass) => genericBlockTag("div", innerHtml, htmlClass);
        //
        /// <summary>
        /// Returns a div with the given inner HTML, class and id
        /// </summary>
        public static string div(string innerHtml, string htmlClass, string htmlId) => genericBlockTag("div", innerHtml, htmlClass, htmlId);
        //
        //====================================================================================================
        //
        //public static string ul(string innerHtml) => genericBlockTag("ul", innerHtml, "", "", "");
        //
        /// <summary>
        /// Returns a ul with the given inner HTML and class
        /// </summary>
        public static string ul(string innerHtml, string htmlClass) => genericBlockTag("ul", innerHtml, htmlClass);
        //
        //public static string ul(string innerHtml, string htmlClass, string htmlId) => genericBlockTag("ul", innerHtml, htmlClass, htmlId);
        //
        //====================================================================================================
        /// <summary>
        /// Returns the HTML for a list of buttons, skipping add and delete buttons when not allowed
        /// </summary>
        public static string getButtonsFromList(List<ButtonMetadata> ButtonList, bool AllowDelete, bool AllowAdd) {
            string s = "";
            foreach (ButtonMetadata button in ButtonList) {

                if (button.isDelete) {
                    s += getButtonDanger(button.value, "if(!DeleteCheck()) return false;", !AllowDelete);
                } else if (button.isAdd) {
                    s += getButtonPrimary(button.value, "return processSubmit(this);", !AllowAdd);
                } else if (button.isClose) {
                    s += getButtonPrimary(button.value, "window.close();");
                } else {
                    s += getButtonPrimary(button.value);
                }

            }
            return s;
        }
        //
        //====================================================================================================
        /// <summary>
        /// Returns the HTML for a comma-delimited list of buttons, skipping add and delete buttons when not allowed
        /// </summary>
        public static string getButtonsFromList( string ButtonList, bool AllowDelete, bool AllowAdd) {
            return getButtonsFromList(buttonStringToButtonList(ButtonList), AllowDelete, AllowAdd);
        }
        //
        // ====================================================================================================
        //
        /// <summary>
        /// Converts a comma-delimited button string into a list of button metadata
        /// </summary>
        public static List<ButtonMetadata> buttonStringToButtonList(string ButtonList) {
            var result = new List<ButtonMetadata>();
            if (!string.IsNullOrEmpty(ButtonList.Trim(' '))) {
                string[] Buttons = ButtonList.Split(',');
                foreach (string buttonValue in Buttons) {
                    string buttonValueTrim = buttonValue.Trim();
                    result.Add(new ButtonMetadata() {
                        name = "button",
                        value = buttonValue,
                        isAdd = buttonValueTrim.Equals(ButtonAdd),
                        isClose = buttonValueTrim.Equals(ButtonClose),
                        isDelete = buttonValueTrim.Equals(ButtonDelete)
                    });
                }
            }
            return result;
        }
        //
        //====================================================================================================
        /// <summary>
        /// Return a bootstrap button bar
        /// </summary>
        /// <param name="LeftButtons"></param>
        /// <param name="RightButtons"></param>
        /// <returns></returns>
        public static string getButtonBar(string LeftButtons, string RightButtons) {
            if (string.IsNullOrWhiteSpace(LeftButtons + RightButtons)) {
                return "";
            } else if (string.IsNullOrWhiteSpace(RightButtons)) {
                return "<div class=\"border bg-white p-2\">" + LeftButtons + "</div>";
            } else {
                return "<div class=\"border bg-white p-2\">" + LeftButtons + "<div class=\"float-end\">" + RightButtons + "</div></div>";
            }
        }
        //
        //====================================================================================================
        /// <summary>
        /// returns a multipart form, required for file uploads
        /// </summary>
        /// <param name="cp"></param>
        /// <param name="innerHtml"></param>
        /// <param name="actionQueryString"></param>
        /// <param name="htmlName"></param>
        /// <param name="htmlClass"></param>
        /// <param name="htmlId"></param>
        /// <returns></returns>
        public static string formMultipart(CPBaseClass cp, string innerHtml, string actionQueryString = "", string htmlName = "", string htmlClass = "", string htmlId = "") {
            return formMultipart_start(cp, actionQueryString, htmlName, htmlClass, htmlId) + innerHtml + "</form>";
        }
        //
        //====================================================================================================
        /// <summary>
        /// Starts an HTML form for uploads, Should be closed with main_GetUploadFormEnd
        /// </summary>
        /// <param name="cp">The Contensive API object for the current request</param>
        /// <param name="actionQueryString">The form action query string; defaults to the current refresh query string</param>
        /// <param name="htmlName">Optional name attribute for the form</param>
        /// <param name="htmlClass">Optional class attribute for the form</param>
        /// <param name="htmlId">Optional id attribute for the form</param>
        /// <returns>The opening form tag</returns>
        public static string formMultipart_start(CPBaseClass cp, string actionQueryString = "", string htmlName = "", string htmlClass = "", string htmlId = "") {
            string result = "<form action=\"?" + (string.IsNullOrEmpty(actionQueryString ) ? cp.Doc.RefreshQueryString : actionQueryString) + "\" ENCTYPE=\"MULTIPART/FORM-DATA\" method=\"post\" style=\"display: inline;\"";
            if (!string.IsNullOrWhiteSpace(htmlName)) result += " name=\"" + htmlName + "\"";
            if (!string.IsNullOrWhiteSpace(htmlClass)) result += " class=\"" + htmlClass + "\"";
            if (!string.IsNullOrWhiteSpace(htmlId)) result += " id=\"" + htmlId + "\"";
            return result + ">";
        }
        //
        //====================================================================================================
        /// <summary>
        /// Title Bar
        /// </summary>
        /// <param name="Title">The title text</param>
        /// <param name="Description">The description text shown under the title</param>
        /// <returns>HTML for the title bar</returns>
        public static string getTitleBar(string Title, string Description) {
            string result =  Title;
            if (!string.IsNullOrEmpty(Description)) {
                return Title + HtmlController.div(Description);
            }
            return HtmlController.div(result, "ccAdminTitleBar");
        }
        //
        // ====================================================================================================
        //
        /// <summary>
        /// Returns a primary-styled submit button
        /// </summary>
        public static string getButtonPrimary(string buttonValue, string onclick = "", bool disabled = false, string htmlId = "", string htmlName = "button") {
            return HtmlController.getHtmlInputSubmit(buttonValue, htmlName, htmlId, onclick, disabled, "btn btn-primary me-1 btn-sm");
        }
        //
        // ====================================================================================================
        //
        /// <summary>
        /// Returns a danger-styled submit button
        /// </summary>
        public static string getButtonDanger(string buttonValue, string onclick = "", bool disabled = false, string htmlId = "") {
            return HtmlController.getHtmlInputSubmit(buttonValue, "button", htmlId, onclick, disabled, "btn btn-danger me-1 btn-sm");
        }
        //
        //====================================================================================================
        //
        /// <summary>
        /// Returns an HTML submit input with the given name, value, id, onclick, disabled state and class
        /// </summary>
        public static string getHtmlInputSubmit(string htmlValue, string htmlName = "button", string htmlId = "", string onClick = "", bool disabled = false, string htmlClass = "") {
            string attrList = "<input type=submit name=\"" + HtmlController.encodeHtml(htmlName) + "\"";
            attrList += (string.IsNullOrEmpty(htmlName)) ? "" : " name=\"" + htmlName + "\"";
            attrList += (string.IsNullOrEmpty(htmlValue)) ? "" : " value=\"" + htmlValue + "\"";
            attrList += (string.IsNullOrEmpty(htmlId)) ? "" : " id=\"" + htmlId + "\"";
            attrList += (string.IsNullOrEmpty(htmlClass)) ? "" : " class=\"" + htmlClass + "\"";
            attrList += (string.IsNullOrEmpty(onClick)) ? "" : " onclick=\"" + onClick + "\"";
            attrList += (!disabled) ? "" : " disabled";
            return attrList + ">";
        }
        //
        // ====================================================================================================
        /// <summary>
        /// convert html entities in a string
        /// </summary>
        /// <param name="Source"></param>
        /// <returns></returns>
        public static string encodeHtml(string Source) {
            return WebUtility.HtmlEncode(Source);
        }
        //
        //====================================================================================================
        //
        /// <summary>
        /// Wraps content in a styled panel table with the given width and padding
        /// </summary>
        public static string getPanel(string content, string stylePanel,  string width, int padding) {
            string ContentPanelWidth;
            string contentPanelWidthStyle;
            if (IsNumeric(width)) {
                ContentPanelWidth = (int.Parse(width) - 2).ToString();
                contentPanelWidthStyle = ContentPanelWidth + "px";
            } else {
                ContentPanelWidth = "100%";
                contentPanelWidthStyle = ContentPanelWidth;
            }
            //
            string s0 = ""
                + "<td style=\"padding:" + padding + "px;vertical-align:top\" class=\"" + stylePanel + "\">"
                + content
                + "</td>"
                + "";
            //
            string s1 = ""
                + "<tr>"
                + s0
                + "</tr>"
                + "";
            string s2 = ""
                + "<table style=\"width:" + contentPanelWidthStyle + ";border:0px;\" class=\"" + stylePanel + "\" cellspacing=\"0\">"
                + s1
                + "</table>"
                + "";
            string s3 = ""
                + "<td colspan=\"3\" width=\"" + ContentPanelWidth + "\" valign=\"top\" align=\"left\" class=\"" + stylePanel + "\">"
                + s2
                + "</td>"
                + "";
            string s4 = ""
                + "<tr>"
                + s3
                + "</tr>"
                + "";
            string result = ""
                + "<table border=\"0\" cellpadding=\"0\" cellspacing=\"0\" width=\"" + width + "\" class=\"" + stylePanel + "\">"
                + s4
                + "</table>"
                + "";
            return result;
        }
        //
        // ====================================================================================================
        /// <summary>
        /// create a table start tag
        /// </summary>
        /// <param name="cellpadding"></param>
        /// <param name="cellspacing"></param>
        /// <param name="border"></param>
        /// <param name="htmlClass"></param>
        /// <returns></returns>
        public static string tableStart(int cellpadding, int cellspacing, int border, string htmlClass = "") => "<table border=\"" + border + "\" cellpadding=\"" + cellpadding + "\" cellspacing=\"" + cellspacing + "\" class=\"" + htmlClass + "\" width=\"100%\">";
        //
        // ====================================================================================================
        /// <summary>
        /// return a row start (tr tag)
        /// </summary>
        /// <returns></returns>
        public static string tableRowStart() => "<tr>";
        //
        // ====================================================================================================
        /// <summary>
        /// create a td tag (without /td)
        /// </summary>
        /// <param name="Width"></param>
        /// <param name="ColSpan"></param>
        /// <param name="EvenRow"></param>
        /// <param name="Align"></param>
        /// <param name="BGColor"></param>
        /// <returns></returns>
        public static string tableCellStart(string Width = "", int ColSpan = 0, bool EvenRow = false, string Align = "", string BGColor = "") {
            string result = "";
            if (!string.IsNullOrEmpty(Width)) {
                result += " width=\"" + Width + "\"";
            }
            if (!string.IsNullOrEmpty(BGColor)) {
                result += " bgcolor=\"" + BGColor + "\"";
            } else if (EvenRow) {
                result += " class=\"ccPanelRowEven\"";
            } else {
                result += " class=\"ccPanelRowOdd\"";
            }
            if (ColSpan != 0) {
                result += " colspan=\"" + ColSpan + "\"";
            }
            if (!string.IsNullOrEmpty(Align)) {
                result += " align=\"" + Align + "\"";
            }
            return "<td" + result + ">";
        }
        //
        // ====================================================================================================
        /// <summary>
        /// create a table cell <td>content</td>
        /// </summary>
        /// <param name="Copy"></param>
        /// <param name="Width"></param>
        /// <param name="ColSpan"></param>
        /// <param name="EvenRow"></param>
        /// <param name="Align"></param>
        /// <param name="BGColor"></param>
        /// <returns></returns>
        public static string td(string Copy, string Width = "", int ColSpan = 0, bool EvenRow = false, string Align = "", string BGColor = "") {
            return tableCellStart(Width, ColSpan, EvenRow, Align, BGColor) + Copy + tableCellEnd;
        }
        ////
        //// ====================================================================================================
        ///// <summary>
        ///// create a <tr><td>content</td></tr>
        ///// </summary>
        ///// <param name="Cell"></param>
        ///// <param name="ColSpan"></param>
        ///// <param name="EvenRow"></param>
        ///// <returns></returns>
        //public static string tableRow(string Cell, int ColSpan = 0, bool EvenRow = false) {
        //    return tableRowStart() + td(Cell, "100%", ColSpan, EvenRow) + Constants.kmaEndTableRow;
        //}

        //====================================================================================================
        /// <summary>
        /// Determines if a string represents a numeric value
        /// </summary>
        /// <param name="value"></param>
        /// <returns></returns>
        private static bool IsNumeric(string value) {
            if (string.IsNullOrWhiteSpace(value)) return false;
            double temp;
            return double.TryParse(value, out temp);
        }
    }
    /// <summary>
    /// Describes a button to be rendered in a button bar
    /// </summary>
    public class ButtonMetadata {
        /// <summary>
        /// Name attribute of the button
        /// </summary>
        public string name = "button";
        /// <summary>
        /// Value (caption) of the button
        /// </summary>
        public string value = "";
        /// <summary>
        /// CSS classes applied to the button
        /// </summary>
        public string classList = "";
        /// <summary>
        /// True if the button is a delete button, shown only when delete is allowed
        /// </summary>
        public bool isDelete = false;
        /// <summary>
        /// True if the button is a close or cancel button
        /// </summary>
        public bool isClose = false;
        /// <summary>
        /// True if the button is an add button, shown only when add is allowed
        /// </summary>
        public bool isAdd = false;
    }
}
