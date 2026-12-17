namespace Contensive.Addons.ContactManager {




    /// <summary>
    /// Constants used across the Contact Manager
    /// </summary>
    public static class Constants {
        // 
        // 
        /// <summary>
        /// Version of the addon data format
        /// </summary>
        public const int Version = 1;
        //
        /// <summary>
        /// Unix line ending
        /// </summary>
        public const string unixNewLine = "\n";
        /// <summary>
        /// Classic Mac line ending
        /// </summary>
        public const string macNewLine = "\r";
        /// <summary>
        /// Windows line ending
        /// </summary>
        public const string windowsNewLine = "\r\n";
        /// <summary>
        /// Request name for the page number
        /// </summary>
        public const string RequestNamePageNumber = "PageNumber";
        /// <summary>
        /// Request name for the page size
        /// </summary>
        public const string RequestNamePageSize = "PageSize";
        /// <summary>
        /// Closing table tag
        /// </summary>
        public const string kmaEndTable = "</table >";
        /// <summary>
        /// Closing table cell tag
        /// </summary>
        public const string tableCellEnd = "</td>";
        /// <summary>
        /// Closing table row tag
        /// </summary>
        public const string kmaEndTableRow = "</tr>";
        //
        // -- CRM portal integration
        /// <summary>
        /// Guid of the CRM portal that hosts the Contact Manager
        /// </summary>
        public const string guidCRMPortal = "{ebf26a0a-e058-4933-a57c-baf7d46e6543}";
        /// <summary>
        /// Guid of the Contact Manager portal feature
        /// </summary>
        public const string guidPortalFeatureContactManager = "{375f0cd2-1dd7-442f-a8f6-2755d1880dd9}";
        //
        /// <summary>
        /// Guid of the Export CSV addon
        /// </summary>
        public const string addonGuidExportCSV = "{5C25F35D-A2A8-4791-B510-B1FFE0645004}";
        // 
        // -- sample
        /// <summary>
        /// Request name for an input value
        /// </summary>
        public const string rnInputValue = "inputValue";
        /// <summary>
        /// Request name for the member id
        /// </summary>
        public const string RequestNameMemberID = "memberId";
        /// <summary>
        /// Request name for the form id
        /// </summary>
        public const string RequestNameFormID = "formId";
        /// <summary>
        /// Request name for the detail sub-tab
        /// </summary>
        public const string RequestNameDetailSubtab = "subtab";
        // 
        /// <summary>
        /// Caption of the Search button
        /// </summary>
        public const string ButtonSearch = "Search";
        /// <summary>
        /// Caption of the Cancel button
        /// </summary>
        public const string ButtonCancel = "Cancel";
        /// <summary>
        /// Caption of the Cancel All button
        /// </summary>
        public const string ButtonCancelAll = "Cancel All";
        /// <summary>
        /// Caption of the New Search button
        /// </summary>
        public const string ButtonNewSearch = "New Search";
        /// <summary>
        /// Caption of the Apply button
        /// </summary>
        public const string ButtonApply = "Apply";
        /// <summary>
        /// Caption of the Save button
        /// </summary>
        public const string ButtonSave = "Save";
        /// <summary>
        /// Caption of the OK button
        /// </summary>
        public const string ButtonOK = "OK";
        // 
        /// <summary>
        /// An Long number
        /// </summary>
        public const int FieldTypeInteger = 1;     // An Long number
        /// <summary>
        /// A text field (up To 255 characters)
        /// </summary>
        public const int FieldTypeText = 2;     // A text field (up To 255 characters)
        /// <summary>
        /// A memo field (up To 8000 characters)
        /// </summary>
        public const int FieldTypeLongText = 3;     // A memo field (up To 8000 characters)
        /// <summary>
        /// A yes/no field
        /// </summary>
        public const int FieldTypeBoolean = 4;     // A yes/no field
        /// <summary>
        /// A Date field
        /// </summary>
        public const int FieldTypeDate = 5;     // A Date field
        /// <summary>
        /// A filename Of a file In the files directory.
        /// </summary>
        public const int FieldTypeFile = 6;     // A filename Of a file In the files directory.
        /// <summary>
        /// A lookup Is a FieldTypeInteger that indexes into another table
        /// </summary>
        public const int FieldTypeLookup = 7;     // A lookup Is a FieldTypeInteger that indexes into another table
        /// <summary>
        /// Creates a link To another section
        /// </summary>
        public const int FieldTypeRedirect = 8;     // creates a link To another section
        /// <summary>
        /// A Float that prints In dollars
        /// </summary>
        public const int FieldTypeCurrency = 9;     // A Float that prints In dollars
        /// <summary>
        /// Text saved In a file In the files area.
        /// </summary>
        public const int FieldTypeFileText = 10;     // Text saved In a file In the files area.
        /// <summary>
        /// A filename Of a file In the files directory.
        /// </summary>
        public const int FieldTypeFileImage = 11;     // A filename Of a file In the files directory.
        /// <summary>
        /// A float number
        /// </summary>
        public const int FieldTypeFloat = 12;     // A float number
        /// <summary>
        /// Long that automatically increments With the New record
        /// </summary>
        public const int FieldTypeAutoIdIncrement = 13;     // Long that automatically increments With the New record
        /// <summary>
        /// No database field - sets up a relationship through a Rule table To another table
        /// </summary>
        public const int FieldTypeManyToMany = 14;     // no database field - sets up a relationship through a Rule table To another table
        /// <summary>
        /// This ID Is a ccMembers record In a group defined by the MemberSelectGroupID field
        /// </summary>
        public const int FieldTypeMemberSelect = 15;     // This ID Is a ccMembers record In a group defined by the MemberSelectGroupID field
        /// <summary>
        /// A filename Of a CSS compatible file
        /// </summary>
        public const int FieldTypeFileCSS = 16;     // A filename Of a CSS compatible file
        /// <summary>
        /// The filename Of an XML compatible file
        /// </summary>
        public const int FieldTypeFileXML = 17;     // the filename Of an XML compatible file
        /// <summary>
        /// The filename Of a javascript compatible file
        /// </summary>
        public const int FieldTypeFileJavascript = 18;     // the filename Of a javascript compatible file
        /// <summary>
        /// Links used In href tags -- can go To pages Or resources
        /// </summary>
        public const int FieldTypeLink = 19;     // Links used In href tags -- can go To pages Or resources
        /// <summary>
        /// Links used In resources, link &lt;img Or &lt;Object. Should Not be pages
        /// </summary>
        public const int FieldTypeResourceLink = 20;     // Links used In resources, link <img Or <Object. Should Not be pages
        /// <summary>
        /// LongText field that expects HTML content
        /// </summary>
        public const int FieldTypeHTML = 21;     // LongText field that expects HTML content
        /// <summary>
        /// TextFile field that expects HTML content
        /// </summary>
        public const int FieldTypeFileHTML = 22;     // TextFile field that expects HTML content
        /// <summary>
        /// Highest field type value
        /// </summary>
        public const int FieldTypeMax = 22;             // 
                                                        // 
        /// <summary>
        /// Form id of the visit list report
        /// </summary>
        public const int ReportFormVisitList = 9999;
        // 

        // 
        // 
        // -- errors for resultErrList
        /// <summary>
        /// Error categories for a result error list
        /// </summary>
        public enum ResultErrorEnum {
            /// <summary>
            /// Error: permission
            /// </summary>
            errPermission = 50,
            /// <summary>
            /// Error: duplicate
            /// </summary>
            errDuplicate = 100,
            /// <summary>
            /// Error: verification
            /// </summary>
            errVerification = 110,
            /// <summary>
            /// Error: restriction
            /// </summary>
            errRestriction = 120,
            /// <summary>
            /// Error: input
            /// </summary>
            errInput = 200,
            /// <summary>
            /// Error: authentication
            /// </summary>
            errAuthentication = 300,
            /// <summary>
            /// Error: add
            /// </summary>
            errAdd = 400,
            /// <summary>
            /// Error: save
            /// </summary>
            errSave = 500,
            /// <summary>
            /// Error: delete
            /// </summary>
            errDelete = 600,
            /// <summary>
            /// Error: lookup
            /// </summary>
            errLookup = 700,
            /// <summary>
            /// Error: load
            /// </summary>
            errLoad = 710,
            /// <summary>
            /// Error: content
            /// </summary>
            errContent = 800,
            /// <summary>
            /// Error: miscellaneous
            /// </summary>
            errMiscellaneous = 900
        }
        // 
        // -- http errors
        /// <summary>
        /// HTTP status codes
        /// </summary>
        public enum HttpErrorEnum {
            /// <summary>
            /// HTTP status: bad request
            /// </summary>
            badRequest = 400,
            /// <summary>
            /// HTTP status: unauthorized
            /// </summary>
            unauthorized = 401,
            /// <summary>
            /// HTTP status: payment required
            /// </summary>
            paymentRequired = 402,
            /// <summary>
            /// HTTP status: forbidden
            /// </summary>
            forbidden = 403,
            /// <summary>
            /// HTTP status: not found
            /// </summary>
            notFound = 404,
            /// <summary>
            /// HTTP status: method not allowed
            /// </summary>
            methodNotAllowed = 405,
            /// <summary>
            /// HTTP status: not acceptable
            /// </summary>
            notAcceptable = 406,
            /// <summary>
            /// HTTP status: proxy authentication required
            /// </summary>
            proxyAuthenticationRequired = 407,
            /// <summary>
            /// HTTP status: request timeout
            /// </summary>
            requestTimeout = 408,
            /// <summary>
            /// HTTP status: conflict
            /// </summary>
            conflict = 409,
            /// <summary>
            /// HTTP status: gone
            /// </summary>
            gone = 410,
            /// <summary>
            /// HTTP status: length required
            /// </summary>
            lengthRequired = 411,
            /// <summary>
            /// HTTP status: precondition failed
            /// </summary>
            preconditionFailed = 412,
            /// <summary>
            /// HTTP status: payload too large
            /// </summary>
            payloadTooLarge = 413,
            /// <summary>
            /// HTTP status: url too long
            /// </summary>
            urlTooLong = 414,
            /// <summary>
            /// HTTP status: unsupported media type
            /// </summary>
            unsupportedMediaType = 415,
            /// <summary>
            /// HTTP status: range not satisfiable
            /// </summary>
            rangeNotSatisfiable = 416,
            /// <summary>
            /// HTTP status: expectation failed
            /// </summary>
            expectationFailed = 417,
            /// <summary>
            /// HTTP status: teapot
            /// </summary>
            teapot = 418,
            /// <summary>
            /// HTTP status: method failure
            /// </summary>
            methodFailure = 420,
            /// <summary>
            /// HTTP status: enhance your calm
            /// </summary>
            enhanceYourCalm = 420,
            /// <summary>
            /// HTTP status: misdirected request
            /// </summary>
            misdirectedRequest = 421,
            /// <summary>
            /// HTTP status: unprocessable entity
            /// </summary>
            unprocessableEntity = 422,
            /// <summary>
            /// HTTP status: locked
            /// </summary>
            locked = 423,
            /// <summary>
            /// HTTP status: failed dependency
            /// </summary>
            failedDependency = 424,
            /// <summary>
            /// HTTP status: upgrade required
            /// </summary>
            upgradeRequired = 426,
            /// <summary>
            /// HTTP status: precondition required
            /// </summary>
            preconditionRequired = 428,
            /// <summary>
            /// HTTP status: too many requests
            /// </summary>
            tooManyRequests = 429,
            /// <summary>
            /// HTTP status: request header fields too large
            /// </summary>
            requestHeaderFieldsTooLarge = 431,
            /// <summary>
            /// HTTP status: login timeout
            /// </summary>
            loginTimeout = 440,
            /// <summary>
            /// HTTP status: no response
            /// </summary>
            noResponse = 444,
            /// <summary>
            /// HTTP status: retry with
            /// </summary>
            retryWith = 449,
            /// <summary>
            /// HTTP status: redirect
            /// </summary>
            redirect = 451,
            /// <summary>
            /// HTTP status: unavailable for legal reasons
            /// </summary>
            unavailableForLegalReasons = 451,
            /// <summary>
            /// HTTP status: ssl certificate error
            /// </summary>
            sslCertificateError = 495,
            /// <summary>
            /// HTTP status: ssl certificate required
            /// </summary>
            sslCertificateRequired = 496,
            /// <summary>
            /// HTTP status: http request sent to secure port
            /// </summary>
            httpRequestSentToSecurePort = 497,
            /// <summary>
            /// HTTP status: invalid token
            /// </summary>
            invalidToken = 498,
            /// <summary>
            /// HTTP status: client closed request
            /// </summary>
            clientClosedRequest = 499,
            /// <summary>
            /// HTTP status: token required
            /// </summary>
            tokenRequired = 499,
            /// <summary>
            /// HTTP status: internal server error
            /// </summary>
            internalServerError = 500
        }
        // 
        // ========================================================================
        /// <summary>
    /// possible formid values
    /// </summary>
        public enum FormIdEnum {
            /// <summary>
            /// Unknown form
            /// </summary>
            FormUnknown = 0,
            /// <summary>
            /// Person detail form
            /// </summary>
            FormDetails = 1,
            /// <summary>
            /// Result list form
            /// </summary>
            FormList = 2,
            /// <summary>
            /// Search form
            /// </summary>
            FormSearch = 3
        }
        // 
        // ========================================================================
        /// <summary>
    /// options for the group tool
    /// </summary>
        public enum GroupToolActionEnum {
            /// <summary>
            /// No action
            /// </summary>
            nop = 0,
            /// <summary>
            /// Add the listed people to the group
            /// </summary>
            AddToGroup = 1,
            /// <summary>
            /// Remove the listed people from the group
            /// </summary>
            RemoveFromGroup = 2,
            /// <summary>
            /// Export the listed people
            /// </summary>
            ExportGroup = 3,
            /// <summary>
            /// Set the group email option for the listed people
            /// </summary>
            SetGroupEmail = 4
        }
    }
}