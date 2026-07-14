"""
webMethods Integration Register Builder
========================================
Generates a formatted Excel Integration Register (.xlsx) matching the
wm_register_final.xlsx template structure.

Requirements:
    pip install openpyxl

Usage:
    python build_wm_register.py

Output:
    wm_register_output.xlsx  (in the same directory)

Template sheets expected in the source workbook (wm_register.xlsx):
    - Integration Register   : main data sheet (16 columns)
    - Summary                : condensed 8-column view
    - Legend                 : pattern colour reference (untouched)
"""

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime


# ─────────────────────────────────────────────────────────────────────────────
# CONFIGURATION
# ─────────────────────────────────────────────────────────────────────────────

TEMPLATE_FILE = "wm_register.xlsx"     # Source template workbook
OUTPUT_FILE   = "wm_register_output.xlsx"

# Integration pattern → background fill colour (hex, no #)
PATTERN_COLORS = {
    "Publish-Subscribe": "E2F0D9",   # light green
    "Request-Response":  "DAEEF3",   # light blue
    "Fire-and-Forget":   "FCE4D6",   # light orange
    "Scheduler":         "EAD1DC",   # light pink
}

# Header row fill colour (dark navy)
HEADER_FILL_COLOR = "1F3864"

# Cell border style (light grey thin border on all sides)
THIN_BORDER = Border(
    left   = Side(style="thin", color="BFBFBF"),
    right  = Side(style="thin", color="BFBFBF"),
    top    = Side(style="thin", color="BFBFBF"),
    bottom = Side(style="thin", color="BFBFBF"),
)

# ─────────────────────────────────────────────────────────────────────────────
# INTEGRATION DATA
# ─────────────────────────────────────────────────────────────────────────────
# Each dict represents one integration row.
#
# Keys map to the 15 data columns of the Integration Register sheet:
#   id           → Interface ID                (col A)
#   pkg          → Source Package              (col B)
#   svc          → Source Service              (col C)
#   source_sys   → Source System               (col D)
#   fqn          → FQN (Top-Level Service)     (col E)
#   protocol     → Protocol(s)                 (col F)
#   pattern      → Integration Pattern         (col G)  ← drives row colour
#   pattern_desc → Pattern Description         (col H)
#   http_methods → HTTP Methods                (col I)
#   call_chain   → Internal Call Chain         (col J)
#   e2e          → End-to-End Flow Description (col K)
#   target_svc   → Target / End Service        (col L)
#   target_sys   → Target System               (col M)
#   target_ep    → Target Endpoint             (col N)
#   dep_pkgs     → Dependent Package(s)        (col O)
#   (col P is left blank – Token Count)
# ─────────────────────────────────────────────────────────────────────────────

INTEGRATIONS = [

    # ── INT-001 ───────────────────────────────────────────────────────────
    {
        "id":           "INT-001",
        "pkg":          "KsErpItemMasterMessaging",
        "svc":          "getAndPublishItemMasterById",
        "source_sys":   "External API Consumer (HTTP REST Client)",
        "fqn":          "KS.ERP:getAndPublishItemMasterById",
        "protocol":     "HTTP REST (inbound) / webMethods Broker (outbound)",
        "pattern":      "Publish-Subscribe",
        "pattern_desc": (
            "External caller submits an itemMasterId via REST; webMethods retrieves the "
            "Item Master record (KsErpItemMaster, currently mocked) and publishes a "
            "ShowItemMaster canonical document to the webMethods Broker for downstream subscribers."
        ),
        "http_methods": "GET / POST",
        "call_chain": (
            "getAndPublishItemMasterById → pub.flow:setCustomContextID "
            "→ KS.ERP:getItemMasterById (mocked SAP retrieval) "
            "→ KS.ERP:publishShowItemMaster → pub.publish:publish (KS.ERP:ShowItemMaster) "
            "→ KS.commons:logPipelineinAudit"
        ),
        "e2e": (
            "An external application sends a request with itemMasterId. webMethods sets a custom "
            "context ID for tracking, retrieves the item master record from KsErpItemMaster (SAP stub), "
            "maps it to the KS.ERP:ShowItemMaster canonical document, and publishes to the webMethods "
            "Broker. The Broker delivers the document to two concurrent subscribers: INT-002 (FTP write) "
            "and INT-003 (SAP slave HTTP call). Audit logging is performed after publishing."
        ),
        "target_svc": "pub.publish:publish → KS.ERP:ShowItemMaster Broker document",
        "target_sys": "webMethods Broker",
        "target_ep":  "Broker – KS.ERP:ShowItemMaster (guaranteed storage)",
        "dep_pkgs":   "KsErpItemMaster, KsErpCommon, KSCanonicals, KSCanonicalMessages",
    },

    # ── INT-002 ───────────────────────────────────────────────────────────
    {
        "id":           "INT-002",
        "pkg":          "KsErpItemMasterMessagingSub",
        "svc":          "receiveKsErpItemMasterMessaging",
        "source_sys":   "webMethods Broker (Trigger: KsErpItemMasterMessaging_1 – Condition 1)",
        "fqn":          "KS.ERP.services:receiveKsErpItemMasterMessaging",
        "protocol":     "webMethods Broker (inbound) / FTP (outbound)",
        "pattern":      "Publish-Subscribe",
        "pattern_desc": (
            "Broker subscriber (Condition 1 on the KsErpItemMasterMessaging_1 trigger). "
            "Receives the published ShowItemMaster document and writes Item Master data to an "
            "FTP server for downstream batch systems."
        ),
        "http_methods": "N/A – broker-triggered",
        "call_chain": (
            "Broker Trigger KsErpItemMasterMessaging_1 [Condition 1: KS.ERP:ShowItemMaster] "
            "→ receiveKsErpItemMasterMessaging → KS.ERP:isReachable (reachability check) "
            "→ KS.commons:logPipelineinAudit → Demo_CommonUtils.ftp:putFTPFiles"
        ),
        "e2e": (
            "Fires concurrently with INT-003 when INT-001 publishes a ShowItemMaster Broker document. "
            "Checks whether the ERP target is reachable, logs the pipeline to the audit service, then "
            "drops the Item Master file to the FTP server using Demo_CommonUtils.ftp:putFTPFiles. "
            "Errors are caught, logged, and re-thrown for retry."
        ),
        "target_svc": "Demo_CommonUtils.ftp:putFTPFiles",
        "target_sys": "FTP Server",
        "target_ep":  "FTP – Item Master file landing zone",
        "dep_pkgs":   "KsErpCommon",
    },

    # ── INT-003 ───────────────────────────────────────────────────────────
    {
        "id":           "INT-003",
        "pkg":          "KsErpItemSlaveMessagingSub",
        "svc":          "receiveKSSlaveMessageService",
        "source_sys":   "webMethods Broker (Trigger: KsErpItemMasterMessaging_1 – Condition 2)",
        "fqn":          "KS.SAP:receiveKSSlaveMessageService",
        "protocol":     "webMethods Broker (inbound) / HTTP (outbound to SAP Slave)",
        "pattern":      "Publish-Subscribe",
        "pattern_desc": (
            "Broker subscriber (Condition 2 on the same KsErpItemMasterMessaging_1 trigger). "
            "Receives the ShowItemMaster document, validates and formats numeric/date fields, "
            "then POSTs the payload to a downstream SAP slave system via HTTP."
        ),
        "http_methods": "N/A – broker-triggered; POST (outbound)",
        "call_chain": (
            "Broker Trigger KsErpItemMasterMessaging_1 [Condition 2: KS.ERP:ShowItemMaster] "
            "→ receiveKSSlaveMessageService → pub.date:getCurrentDateString (date formatting) "
            "→ field validation / numeric formatting → pub.client:http (SAP Slave endpoint)"
        ),
        "e2e": (
            "Fires concurrently with INT-002 from the same broker trigger. Retrieves the current date, "
            "applies numeric validations to item master fields, and POSTs the mapped Item Master data to "
            "the SAP slave system's HTTP endpoint. On failure, an exception is raised to trigger Broker "
            "retry. Operates independently of INT-002."
        ),
        "target_svc": "pub.client:http",
        "target_sys": "SAP (Slave / Downstream ERP System)",
        "target_ep":  "HTTP endpoint – SAP Slave system",
        "dep_pkgs":   "KsErpCommon",
    },

    # ── INT-004 ───────────────────────────────────────────────────────────
    {
        "id":           "INT-004",
        "pkg":          "ManExternalPhotoProcessingProvider",
        "svc":          "addManheimPhotos",
        "source_sys":   "Manheim (External Photo Application)",
        "fqn":          "ManExternalPhotoProcessingProvider.service:addManheimPhotos",
        "protocol":     "HTTP REST (inbound POST) / SAP RFC (outbound) / webMethods Broker (outbound)",
        "pattern":      "Publish-Subscribe",
        "pattern_desc": (
            "Manheim posts a batch of photo URLs with a material number. webMethods validates "
            "the material against SAP via RFC, verifies each photo URL is reachable, then publishes "
            "an externalPhoto Broker document for async processing by the Consumer."
        ),
        "http_methods": "POST",
        "call_chain": (
            "addManheimPhotos → validateMaterialNumber → ManExternalPhotoProcessingProvider.sap:getMaterail (SAP RFC) "
            "→ validatePhotoReferences → LOOP: manImageProcessor.Image.services:getExternalImage "
            "→ logAddManheimPhoto → LOOP: pub.publish:publish (externalPhoto doc) "
            "→ ManExternalProcessingConsumer.utl:emailItem (error notification)"
        ),
        "e2e": (
            "Manheim POSTs a materialNumber and an array of photo items (photoUrl, photoType, photoOrder). "
            "Step 1: validateMaterialNumber calls SAP RFC getMaterail via WmSAP adapter to confirm the "
            "material exists. Step 2: validatePhotoReferences loops over each photoUrl calling manImageProcessor "
            "to confirm accessibility (skipInvalidPhoto flag controls skip-on-error). Step 3: Each valid photo "
            "is logged via logAddManheimPhoto. Step 4: pub.publish:publish delivers the externalPhoto document "
            "to the Broker for INT-005 to forward to Photo Management System. On error, emailItem sends a notification."
        ),
        "target_svc": "pub.publish:publish → externalPhoto Broker document",
        "target_sys": "webMethods Broker",
        "target_ep":  "Broker – ManExternalPhotoProcessingTrigger.doc:externalPhoto (guaranteed)",
        "dep_pkgs":   "ManExternalPhotoProcessingConsumer",
    },

    # ── INT-005 ───────────────────────────────────────────────────────────
    {
        "id":           "INT-005",
        "pkg":          "ManExternalPhotoProcessingConsumer",
        "svc":          "_post / processPhoto / sendDataToPhotoManage",
        "source_sys":   "webMethods Broker (externalPhoto document from INT-004)",
        "fqn":          "ManExternalProcessingConsumer.service:_post",
        "protocol":     "webMethods Broker (inbound) / HTTP REST (outbound to Photo Management System)",
        "pattern":      "Request-Response",
        "pattern_desc": (
            "Receives the externalPhoto document published by INT-004, transforms the payload, "
            "and forwards it to the Photo Management System REST API; returns HTTP response status."
        ),
        "http_methods": "POST (outbound)",
        "call_chain": (
            "_post → processPhoto (maps externalPhoto: materialNumber, photoUrl, photoType, photoOrder → photoManagementRequest) "
            "→ sendDataToPhotoManage → pub.string:replace (token substitution) "
            "→ WmTransformationServices:StringToLong (photo ID conversion) "
            "→ pub.client:http (ManPhotoManagementSystem /service/FetchURL _post) "
            "→ pub.json:jsonStringToDocument → setResponse / setResponseCode"
        ),
        "e2e": (
            "The broker-delivered externalPhoto document is received and mapped: materialNumber is stripped "
            "of leading chars, photoUrl becomes SourceUrl, photoType populates PurposeItems, photoOrder maps "
            "to Sequence. sendDataToPhotoManage converts the photo order to Long, substitutes URL tokens, "
            "serialises the photoManagementRequest to JSON, and POSTs to ManPhotoManagementSystem REST. "
            "The JSON response is returned. On error, throwExceptionForRetry enables broker re-delivery."
        ),
        "target_svc": "pub.client:http → ManPhotoManagementSystem FetchURL endpoint",
        "target_sys": "Photo Management System (ManPhotoManagementSystem)",
        "target_ep":  "HTTP REST – ManPhotoManagementSystem /service/FetchURL (_post)",
        "dep_pkgs":   "ManExternalPhotoProcessingTrigger",
    },

    # ── INT-006 ───────────────────────────────────────────────────────────
    {
        "id":           "INT-006",
        "pkg":          "ManRegCustRealTimeProvider",
        "svc":          "registerCustomer",
        "source_sys":   "Online Registration Portal (External Web Application)",
        "fqn":          "ManRegCustRealTimeProvider.service:registerCustomer",
        "protocol":     "HTTP REST (inbound POST) / SAP RFC (outbound) / HTTP REST (outbound to VEDA)",
        "pattern":      "Request-Response",
        "pattern_desc": (
            "Top-level real-time customer registration endpoint. Orchestrates SAP customer registration "
            "(via RFC) and VEDA identity verification in a single synchronous call, returning an "
            "aggregated result to the portal."
        ),
        "http_methods": "POST",
        "call_chain": (
            "registerCustomer → FmInternet.Customer:checkValue (field validation) "
            "→ mapping services (SellerCategory, SellerCategoryName, SellerDetails, SellerRegions, "
            "SellerRoles, SellerPartners, Sellers) "
            "→ ManRegCustRealTimeConsumer.service:registerCustomer (SAP RFC + Broker publish) "
            "→ ManRegCustRealTimeConsumer.service:publishToSimulcast "
            "→ queryVeda → ManIdentityServices.VEDA.services:verifyIdentity "
            "→ pub.client:http (VEDA API) "
            "→ notifyByemail (error path) → FmSystem.Services:result"
        ),
        "e2e": (
            "Online portal POSTs a customer registration payload. webMethods: (1) validates mandatory fields; "
            "(2) maps seller attributes to canonical SAP input structures; "
            "(3) calls ManRegCustRealTimeConsumer.registerCustomer which invokes SAP RFC registerCustomerRealTime "
            "and publishes the result to the Broker; "
            "(4) calls queryVeda → ManIdentityServices:verifyIdentity which POSTs to the VEDA API; "
            "(5) aggregates both results and returns the combined response. On failure, notifyByemail sends an alert."
        ),
        "target_svc": "SAP RFC (registerCustomerRealTime) + VEDA HTTP REST API",
        "target_sys": "SAP ECC (customer creation) / VEDA Identity Service (identity verification)",
        "target_ep":  "SAP RFC – registerCustomerRealTime (WmSAP Adapter) / VEDA HTTP REST API endpoint",
        "dep_pkgs":   "ManRegCustRealTimeConsumer, ManIdentityServices",
    },

    # ── INT-007 ───────────────────────────────────────────────────────────
    {
        "id":           "INT-007",
        "pkg":          "ManRegCustRealTimeConsumer",
        "svc":          "registerCustomer",
        "source_sys":   "webMethods IS (called internally by ManRegCustRealTimeProvider – INT-006)",
        "fqn":          "ManRegCustRealTimeConsumer.service:registerCustomer",
        "protocol":     "SAP RFC via WmSAP Adapter (outbound) / webMethods Broker (outbound)",
        "pattern":      "Request-Response",
        "pattern_desc": (
            "Transforms mapped customer data into SAP RFC input format, calls the "
            "registerCustomerRealTime RFC function synchronously via WmSAP adapter, "
            "then publishes the SAP result to the Broker."
        ),
        "http_methods": "N/A – internal service",
        "call_chain": (
            "registerCustomer → pub.string:toUpper, numericFormat, pub.string:makeString (SAP field transforms) "
            "→ booleanStringToSapChar → build RFC tables (SELLERS, ROLES, REGIONS, PARTNERS, etc.) "
            "→ ManRegCustRealTimeConsumer.adapter.sap:registerCustomerRealTime (SAP RFC) "
            "→ pub.publish:publish (result to Broker) → FmSystem.Services:result"
        ),
        "e2e": (
            "Receives the mapped customer payload from INT-006. Applies SAP-required transformations: "
            "uppercase strings, numeric formatting, boolean-to-SAP-char conversion. Builds the RFC input "
            "tables for SELLERS, SELLERDETAILS, ROLES, REGIONS, PARTNERS. Invokes registerCustomerRealTime "
            "via WmSAP adapter (synchronous RFC). Publishes the SAP response to the Broker for audit/reporting. "
            "Returns the RFC result code back to INT-006."
        ),
        "target_svc": "ManRegCustRealTimeConsumer.adapter.sap:registerCustomerRealTime",
        "target_sys": "SAP ECC",
        "target_ep":  "SAP RFC – registerCustomerRealTime (WmSAP Adapter)",
        "dep_pkgs":   "",
    },

    # ── INT-008 ───────────────────────────────────────────────────────────
    {
        "id":           "INT-008",
        "pkg":          "ManRegCustRealTimeSAPConsumer",
        "svc":          "getEquifaxVerification",
        "source_sys":   "SAP ECC (inbound RFC: ZBAPI_EQUIFAX_CHECK_RFC via WmSAP Adapter Listener)",
        "fqn":          "ManRegCustRealTimeSAPConsumer.service:getEquifaxVerification",
        "protocol":     "SAP RFC via WmSAP Adapter Notification (inbound) / HTTP REST (outbound to VEDA)",
        "pattern":      "Request-Response",
        "pattern_desc": (
            "SAP initiates an inbound RFC (ZBAPI_EQUIFAX_CHECK_RFC, group ZFG07) which webMethods "
            "intercepts via the WmSAP AdapterRuntimeNotification listener (fmEquifaxRFC). "
            "webMethods calls VEDA for identity/Equifax verification and returns the result synchronously to SAP."
        ),
        "http_methods": "N/A – SAP RFC inbound",
        "call_chain": (
            "SAP ZBAPI_EQUIFAX_CHECK_RFC (group ZFG07) "
            "→ WmSAP Adapter Notification [listener: sap.Listners:Material; requestDoc: fmEquifaxRFCRequestDocument] "
            "→ getEquifaxVerification "
            "→ ManRegCustRealTimeProvider.service:queryVeda "
            "→ ManIdentityServices.VEDA.services:verifyIdentity "
            "→ pub.client:http (VEDA API) → FmSystem.Services:result "
            "→ fmEquifaxRFCReplyDocument [EQUIFAX_OUTPUT: GUID, OUTCOME, POINTS, URL] returned to SAP"
        ),
        "e2e": (
            "SAP calls ZBAPI_EQUIFAX_CHECK_RFC passing EQUIFAX_INPUT (GUID, last name, first name, DOB, "
            "country code, state code, licence number, card number). The WmSAP Adapter Notification listener "
            "(fmEquifaxRFC) routes to getEquifaxVerification. Delegates to queryVeda → ManIdentityServices:verifyIdentity "
            "which POSTs the VEDA HTTP request. VEDA returns outcome, points, URL, GUID. The result is mapped to "
            "fmEquifaxRFCReplyDocument (EQUIFAX_OUTPUT) and returned synchronously to SAP via the RFC reply."
        ),
        "target_svc": "ManIdentityServices.VEDA.services:verifyIdentity → pub.client:http (VEDA)",
        "target_sys": "VEDA Identity Service / Equifax (External)",
        "target_ep":  "VEDA HTTP REST API (identity/Equifax verification)",
        "dep_pkgs":   "ManRegCustRealTimeProvider, ManIdentityServices",
    },

    # ── INT-009 ───────────────────────────────────────────────────────────
    {
        "id":           "INT-009",
        "pkg":          "ManIdentityServices",
        "svc":          "verifyIdentity",
        "source_sys":   "webMethods IS (called internally by ManRegCustRealTimeProvider / ManRegCustRealTimeSAPConsumer)",
        "fqn":          "ManIdentityServices.VEDA.services:verifyIdentity",
        "protocol":     "HTTP REST / XML (outbound to VEDA)",
        "pattern":      "Request-Response",
        "pattern_desc": (
            "Constructs and dispatches an identity verification HTTP request to the VEDA API, "
            "parses the XML/JSON response, and returns structured identity verification results."
        ),
        "http_methods": "POST (outbound)",
        "call_chain": (
            "verifyIdentity → pub.date:getCurrentDateString "
            "→ FmUtilities.string:multiConcat ×N (build URL, headers, request body) "
            "→ pub.client:http (VEDA endpoint) "
            "→ pub.xml:xmlStringToXMLNode → pub.xml:xmlNodeToDocument / pub.json:jsonStringToDocument "
            "→ return identityOutput (status, GUID, outcome, points, URL)"
        ),
        "e2e": (
            "Accepts identityInput (name, DOB, address, licence number, card number). Constructs the full "
            "VEDA HTTP request using repeated multiConcat calls (URL path, HTTP headers, XML/JSON payload). "
            "Submits via pub.client:http. Parses both XML and JSON response paths. On success returns "
            "identityOutput with verification fields. On failure logs error and propagates exception to caller."
        ),
        "target_svc": "pub.client:http",
        "target_sys": "VEDA Identity Service (External)",
        "target_ep":  "VEDA HTTP REST API endpoint",
        "dep_pkgs":   "",
    },

    # ── INT-010 ───────────────────────────────────────────────────────────
    {
        "id":           "INT-010",
        "pkg":          "ManPhotoManagementSystem",
        "svc":          "FetchURL / _post",
        "source_sys":   "ManExternalPhotoProcessingConsumer (INT-005) / External HTTP Client",
        "fqn":          "ManPhotoManagementSystem.service.FetchURL:_post",
        "protocol":     "HTTP REST (inbound POST) / HTTP (outbound to external photo store)",
        "pattern":      "Request-Response",
        "pattern_desc": (
            "REST POST endpoint. Receives a list of SAP material numbers with associated photo URLs, "
            "fetches each image from the external photo store, and returns the retrieved photo data as JSON."
        ),
        "http_methods": "POST",
        "call_chain": (
            "_post (input: I_MATERIALS[MATNR]) → processURL → processPhoto "
            "→ LOOP per material: pub.string:replace (URL construction) "
            "→ pub.client:http (GET external photo) "
            "→ pub.json:jsonStringToDocument → pub.list:appendToDocumentList (accumulate O_PHOTO_URLS) "
            "→ setResponse2 / setResponseCode"
        ),
        "e2e": (
            "REST POST receives an array of material items (MATNR). processURL delegates to processPhoto "
            "which loops over each, constructs the photo fetch URL, GETs the image binary from the external "
            "photo store, parses the JSON response, and appends the photo URL record to O_PHOTO_URLS. "
            "The complete list is serialised to JSON and returned with HTTP 200. Errors return a JSON error "
            "payload with the appropriate HTTP status code."
        ),
        "target_svc": "pub.client:http (external photo store)",
        "target_sys": "External Photo Storage / Image Server",
        "target_ep":  "External HTTP – photo URL endpoint (image binary retrieval)",
        "dep_pkgs":   "",
    },

    # ── INT-011 ───────────────────────────────────────────────────────────
    {
        "id":           "INT-011",
        "pkg":          "ManPhotoManagementSystem",
        "svc":          "Barcode / _get",
        "source_sys":   "External Application (Barcode Scanner / Web Portal)",
        "fqn":          "ManPhotoManagementSystem.service.Barcode:_get",
        "protocol":     "HTTP REST (inbound GET) / SAP RFC via WmSAP Adapter (outbound)",
        "pattern":      "Request-Response",
        "pattern_desc": (
            "REST GET endpoint. Accepts a barcode and/or material number, calls SAP RFC "
            "ZPMS_GET_PHOTO_URL_RFC via WmSAP adapter to retrieve associated photo URL data, "
            "and returns the result as JSON."
        ),
        "http_methods": "GET",
        "call_chain": (
            "_get (input: materialNumber, barCode) → processBarcode "
            "→ ManPhotoManagementSystem.adapters.sap:getBarcodeData [SAP RFC ZPMS_GET_PHOTO_URL_RFC; inputs: I_BARCODE, I_MATNR] "
            "→ (success) pub.json:documentToJSONString → setResponse2 / setResponseCode "
            "| (error) ManPhotoManagementSystem.error:errorHandler → JSON error response"
        ),
        "e2e": (
            "A barcode scanner or portal sends GET ?materialNumber=&barCode=. processBarcode (stateless) "
            "calls the WmSAP adapter getBarcodeData (RFC inputs: I_BARCODE, I_MATNR). SAP returns item and "
            "photo URL data. On success the result is serialised to JSON with HTTP 200. On error, errorHandler "
            "formats a JSON error payload with the appropriate HTTP status code."
        ),
        "target_svc": "ManPhotoManagementSystem.adapters.sap:getBarcodeData",
        "target_sys": "SAP ECC",
        "target_ep":  "SAP RFC – ZPMS_GET_PHOTO_URL_RFC (WmSAP Adapter, inputs: I_BARCODE, I_MATNR)",
        "dep_pkgs":   "",
    },

    # ── INT-012 ───────────────────────────────────────────────────────────
    {
        "id":           "INT-012",
        "pkg":          "ManPhotoManagementSystem",
        "svc":          "PhotoNotify / _get",
        "source_sys":   "External Application (Photo Availability Notification Trigger)",
        "fqn":          "ManPhotoManagementSystem.service.PhotoNotify:_get",
        "protocol":     "HTTP REST (inbound GET) / webMethods Broker (outbound publish)",
        "pattern":      "Publish-Subscribe",
        "pattern_desc": (
            "REST GET endpoint. Receives a photo availability notification for a material number, "
            "publishes a getNotification Broker document for async SAP notification (INT-013), "
            "and immediately returns a JSON acknowledgement."
        ),
        "http_methods": "GET",
        "call_chain": (
            "_get (input: materialNumber) → processNotification "
            "→ pub.publish:publish (ManPhotoManagementSystem.document:getNotification) "
            "→ pub.json:documentToJSONString → setResponse2 / setResponseCode"
        ),
        "e2e": (
            "External system sends GET ?materialNumber=. processNotification publishes the getNotification "
            "Broker document (materialNumber) and immediately returns a JSON acknowledgement (fire-and-notify "
            "pattern). The Broker trigger sendPhotoNotification (INT-013) then asynchronously delivers the "
            "notification to SAP. The caller does not wait for SAP confirmation."
        ),
        "target_svc": "pub.publish:publish → ManPhotoManagementSystem.document:getNotification",
        "target_sys": "webMethods Broker",
        "target_ep":  "Broker – ManPhotoManagementSystem.document:getNotification (guaranteed storage)",
        "dep_pkgs":   "",
    },

    # ── INT-013 ───────────────────────────────────────────────────────────
    {
        "id":           "INT-013",
        "pkg":          "ManPhotoManagementSystem",
        "svc":          "processNotifyToSap",
        "source_sys":   "webMethods Broker (Trigger: sendPhotoNotification – getNotification document)",
        "fqn":          "ManPhotoManagementSystem.process:processNotifyToSap",
        "protocol":     "webMethods Broker (inbound) / SAP RFC via WmSAP Adapter (outbound)",
        "pattern":      "Publish-Subscribe",
        "pattern_desc": (
            "Broker subscriber triggered when a getNotification document is published (by INT-012). "
            "Calls SAP RFC to deliver the photo availability notification to SAP; retries on failure."
        ),
        "http_methods": "N/A – broker-triggered",
        "call_chain": (
            "Broker Trigger sendPhotoNotification [ManPhotoManagementSystem.document:getNotification, Condition 1] "
            "→ processNotifyToSap "
            "→ ManPhotoManagementSystem.adapters.sap:getPhotoNotification [SAP RFC; input: MATNR] "
            "→ (error) ManPhotoManagementSystem.error:errorHandler → pub.flow:throwExceptionForRetry"
        ),
        "e2e": (
            "Broker fires sendPhotoNotification when INT-012 publishes. processNotifyToSap calls the WmSAP adapter "
            "getPhotoNotification with MATNR (material number), which maps to an SAP RFC function. SAP acknowledges "
            "receipt of the photo availability notification (RETURN structure). On failure, errorHandler records the "
            "error and throwExceptionForRetry re-queues the Broker document for retry."
        ),
        "target_svc": "ManPhotoManagementSystem.adapters.sap:getPhotoNotification",
        "target_sys": "SAP ECC",
        "target_ep":  "SAP RFC – getPhotoNotification (WmSAP Adapter, input: MATNR)",
        "dep_pkgs":   "",
    },

    # ── INT-014 ───────────────────────────────────────────────────────────
    {
        "id":           "INT-014",
        "pkg":          "ManSapWebPlatformProvider",
        "svc":          "dataLoad",
        "source_sys":   "SAP ECC (inbound RFC Adapter Notification: ZWL_FULL_LOAD_RFC via WmSAP Adapter listener)",
        "fqn":          "manSapWebPlatformProvider.service:dataLoad",
        "protocol":     "SAP RFC via WmSAP Adapter Notification (inbound) / JDBC (outbound to 7 databases)",
        "pattern":      "Fire-and-Forget",
        "pattern_desc": (
            "SAP triggers a full master-data load via RFC (ZWL_FULL_LOAD_RFC). webMethods transforms "
            "~80 SAP entity types and bulk-loads data into 7 web-platform databases via JDBC adapters. "
            "No response is returned to SAP."
        ),
        "http_methods": "N/A – SAP RFC adapter notification",
        "call_chain": (
            "SAP ZWL_FULL_LOAD_RFC → WmSAP Adapter Notification [manSapWebPlatformProvider.adapters.sap:fullLoad] "
            "→ dataLoad → pub.art.transaction:startTransaction "
            "→ ~80 map services (Manufacture, Family, Series, GenBody, GenDelivery, GenDriveType, GenExtColour, "
            "GenFuelType, GenGearbox, GenYear, Items, ItemTexts, ItemImages, ItemOptions, ItemCategories, "
            "Sales, SaleItem, SaleItemFees, SaleItemHistory, SaleRoles, Sellers, SellerDetails, SellerRegions, "
            "SellerRoles, SellerCategory, SellerGroups, Groups, Regions, Plants, Countries, Roles, States, etc.) "
            "→ documentToXmlString → adapterDataLoad "
            "→ ManWebPlatformAdapter.jdbc:dataUpdateManheimAU / ManheimCacheAU / ManheimNZ / ManheimCacheNZ "
            "/ ToyotaAU / ToyotaPatAU / MercedesAU "
            "→ commitTransaction | (error) rollbackTransaction + emailErrorDump"
        ),
        "e2e": (
            "SAP triggers ZWL_FULL_LOAD_RFC passing the full master data snapshot. The WmSAP Adapter Notification "
            "listener (fullLoad) routes to dataLoad. A JDBC transaction is opened. Approximately 80 entity types "
            "are processed in sequence: each map service transforms the SAP structure to XML via documentToXmlString, "
            "then adapterDataLoad writes via JDBC to all 7 target databases. SaleItemHistory is handled separately "
            "by adapterDataLoad_saleItemHistory. On completion, commitTransaction finalises all writes. On any error, "
            "rollbackTransaction is called and emailErrorDump sends a diagnostic email. No reply is returned to SAP."
        ),
        "target_svc": (
            "ManWebPlatformAdapter.jdbc:dataUpdateManheimAU / ManheimCacheAU / ManheimNZ / "
            "ManheimCacheNZ / ToyotaAU / ToyotaPatAU / MercedesAU"
        ),
        "target_sys": "Web Platform Databases (Manheim AU/NZ, Toyota AU/Pat AU, Mercedes AU)",
        "target_ep":  "JDBC – ManheimAU, ManheimCacheAU, ManheimNZ, ManheimCacheNZ, ToyotaAU, ToyotaPatAU, MercedesAU",
        "dep_pkgs":   "",
    },
]


# ─────────────────────────────────────────────────────────────────────────────
# HELPER FUNCTIONS
# ─────────────────────────────────────────────────────────────────────────────

def apply_cell_style(cell, pattern: str, bold: bool = False) -> None:
    """Apply colour fill, font, border and alignment to a data cell."""
    color = PATTERN_COLORS.get(pattern, "FFFFFF")
    cell.fill      = PatternFill("solid", start_color=color)
    cell.font      = Font(name="Arial", size=9, bold=bold)
    cell.border    = THIN_BORDER
    cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)


def clear_data_rows(ws, start_row: int, end_row: int, num_cols: int) -> None:
    """Remove existing values and fills from old data rows."""
    for row in range(start_row, end_row + 1):
        for col in range(1, num_cols + 1):
            cell       = ws.cell(row=row, column=col)
            cell.value = None
            cell.fill  = PatternFill()


# ─────────────────────────────────────────────────────────────────────────────
# MAIN BUILD FUNCTION
# ─────────────────────────────────────────────────────────────────────────────

def build_register(template_path: str, output_path: str) -> None:

    wb    = load_workbook(template_path)
    ws_ir = wb["Integration Register"]
    ws_sum= wb["Summary"]

    # ── Clear stale rows ───────────────────────────────────────────────────
    clear_data_rows(ws_ir,  start_row=4, end_row=70, num_cols=16)
    clear_data_rows(ws_sum, start_row=3, end_row=40, num_cols=8)

    # ── Metadata banner (row 2) ────────────────────────────────────────────
    ws_ir["A2"] = (
        f"Generated: {datetime.now().strftime('%Y-%m-%d')}"
        f"   |   Total integrations: {len(INTEGRATIONS)}"
    )
    ws_ir["A2"].font = Font(name="Arial", size=9, italic=True)

    # ── Integration Register – data rows start at row 4 ───────────────────
    for i, rec in enumerate(INTEGRATIONS):
        row = i + 4

        # The 16 column values (col P left blank for Token Count)
        values = [
            rec["id"],           # A – Interface ID
            rec["pkg"],          # B – Source Package
            rec["svc"],          # C – Source Service
            rec["source_sys"],   # D – Source System
            rec["fqn"],          # E – FQN (Top-Level Service)
            rec["protocol"],     # F – Protocol(s)
            rec["pattern"],      # G – Integration Pattern
            rec["pattern_desc"], # H – Pattern Description
            rec["http_methods"], # I – HTTP Methods
            rec["call_chain"],   # J – Internal Call Chain
            rec["e2e"],          # K – End-to-End Flow Description
            rec["target_svc"],   # L – Target / End Service
            rec["target_sys"],   # M – Target System
            rec["target_ep"],    # N – Target Endpoint
            rec["dep_pkgs"],     # O – Dependent Package(s)
            "",                  # P – Token Count (blank)
        ]

        for col, value in enumerate(values, start=1):
            cell = ws_ir.cell(row=row, column=col, value=value)
            apply_cell_style(cell, rec["pattern"], bold=(col == 1))  # bold ID column

        ws_ir.row_dimensions[row].height = 100  # tall rows for wrapped text

    # ── Integration Register – column widths ──────────────────────────────
    # A    B    C    D    E    F    G    H    I    J    K    L    M    N    O    P
    col_widths = [10, 34, 36, 44, 52, 44, 24, 52, 20, 80, 90, 52, 36, 56, 40, 10]
    for col_idx, width in enumerate(col_widths, start=1):
        ws_ir.column_dimensions[get_column_letter(col_idx)].width = width

    # ── Summary sheet – data rows start at row 3 ──────────────────────────
    for i, rec in enumerate(INTEGRATIONS):
        row = i + 3

        summary_values = [
            rec["pkg"],         # A – Source Package
            rec["svc"],         # B – Source Service
            rec["source_sys"],  # C – Source System
            rec["pattern"],     # D – Integration Pattern
            rec["protocol"],    # E – Protocol(s)
            rec["target_svc"],  # F – Target / End Service
            rec["target_sys"],  # G – Target System
            rec["target_ep"],   # H – Target Endpoint
        ]

        for col, value in enumerate(summary_values, start=1):
            cell = ws_sum.cell(row=row, column=col, value=value)
            apply_cell_style(cell, rec["pattern"])

        ws_sum.row_dimensions[row].height = 50

    # ── Summary sheet – column widths ─────────────────────────────────────
    summary_widths = [34, 36, 44, 24, 44, 52, 36, 56]
    for col_idx, width in enumerate(summary_widths, start=1):
        ws_sum.column_dimensions[get_column_letter(col_idx)].width = width

    # ── Save ───────────────────────────────────────────────────────────────
    wb.save(output_path)
    print(f"✓ Saved '{output_path}'  ({len(INTEGRATIONS)} integrations)")


# ─────────────────────────────────────────────────────────────────────────────
# ENTRY POINT
# ─────────────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    build_register(TEMPLATE_FILE, OUTPUT_FILE)
