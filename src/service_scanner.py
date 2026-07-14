import re
from collections import defaultdict


class ServiceScanner:
    """
    Scans a virtual file system (dict of path -> content from TxtParser)
    and produces end-to-end integration rows for Excel output.

    Each row = one complete integration path from entry-point to leaf service.
    Pub/Sub publishers are expanded: one row per subscriber.
    """

    # ── Target system detection patterns (checked in order — first match wins) ─
    # Each entry: (list_of_keywords_to_find_in_combined_text, system_label)
    # Sources searched: INVOKE names, FQN chain, package names, URLs & JDBC
    # strings extracted from flow.xml / .properties / .config files.
    _SYSTEM_PATTERNS = [
        # Named cloud / SaaS — most specific first (domain keywords before short keywords)
        (["salesforce.com", "force.com", "sfdc"],                    "Salesforce"),
        (["servicenow.com", "service-now.com", "servicenow"],        "ServiceNow"),
        (["workday.com", "workday"],                                  "Workday"),
        (["dynamics.com", "dynamics365", "d365"],                    "MS Dynamics"),
        (["sharepoint.com", "sharepoint"],                           "SharePoint"),
        (["newrelic.com", "newrelic", "new_relic",
          "newrelicagent", "wxnewrelic"],                             "New Relic"),
        (["amazonaws.com", "aws.amazon.com"],                        "AWS"),
        (["blob.core.windows.net", ".azure.com",
          "microsoftonline.com", "azure"],                           "Azure"),
        # Google — all product domains resolve to Google
        (["googleapis.com", "google.com", "googlecloud.com",
          "gcloud", "bigquery", "firebase.io", "firebaseapp.com",
          "gemini", "generativelanguage"],                           "Google"),
        (["mongodb.com", "mongodb"],                                  "MongoDB"),
        (["elastic.co", "elasticsearch"],                            "Elasticsearch"),
        (["oracle.com"],                                             "Oracle"),
        (["sap.com", "hana.ondemand.com"],                           "SAP"),
        (["abb.com", "/abb/", "abbapi", "abb-"],                     "ABB"),
        (["maximo", "ibm.com/maximo"],                               "IBM Maximo"),
        (["ibm.com", "ibmcloud.com"],                                "IBM"),
        (["jdedwards", "jde.", "orchestrator.jde"],                  "JD Edwards"),
        (["peoplesoft", "hcm.us", "hcmcloud.us"],                   "PeopleSoft"),
        (["coupa.com", "coupahost.com"],                             "Coupa"),
        (["concur.com", "sap-concur"],                               "SAP Concur"),
        (["successfactors.com", "successfactors"],                   "SAP SuccessFactors"),
        (["ariba.com", "ariba"],                                     "SAP Ariba"),
        (["docusign.com", "docusign"],                               "DocuSign"),
        (["twilio.com", "twilio"],                                   "Twilio"),
        (["sendgrid.com", "sendgrid"],                               "SendGrid"),
        (["stripe.com", "stripe"],                                   "Stripe"),
        (["paypal.com", "paypal"],                                   "PayPal"),
        (["github.com", "github"],                                   "GitHub"),
        (["gitlab.com", "gitlab"],                                   "GitLab"),
        (["atlassian.com", "jira", "confluence"],                    "Atlassian"),
        (["slack.com", "slack"],                                     "Slack"),
        (["teams.microsoft.com", "msteams"],                         "MS Teams"),
        (["zendesk.com", "zendesk"],                                 "Zendesk"),
        (["hubspot.com", "hubspot"],                                 "HubSpot"),
        (["marketo.com", "marketo"],                                 "Marketo"),
        (["box.com", "box.net"],                                     "Box"),
        (["dropbox.com", "dropbox"],                                 "Dropbox"),
        (["okta.com", "okta"],                                       "Okta"),
        # Database — JDBC type strings are most reliable
        (["jdbc:oracle"],                                            "Oracle DB"),
        (["jdbc:mysql"],                                             "MySQL"),
        (["jdbc:sqlserver", "jdbc:jtds"],                            "SQL Server"),
        (["jdbc:postgresql"],                                        "PostgreSQL"),
        (["jdbc:db2"],                                               "IBM DB2"),
        # SAP — adapter services and package/FQN name keywords
        (["wmsap:", "pub.sap", "sap.adapter",
          "mansap", "sap.idoc", "sapwebplatform"],                   "SAP"),
        (["sap"],                                                    "SAP"),
        # Messaging middleware
        (["pub.wmq:", "ibm.mq", "mqseries", "wmq"],                 "IBM MQ"),
        (["pub.jms:", "activemq", "rabbitmq"],                       "Message Broker"),
        # Transport protocols
        (["sftp", "pub.client.sftp"],                                "SFTP Server"),
        (["pub.client.ftp:", "putftpfile", "getftpfile"],            "FTP Server"),
        (["pub.db.", "pub.jdbc.", "jdbc:"],                          "Database"),
        (["pub.client.smtp", "pub.mail", "smtp"],                    "Email Server"),
        (["pub.soap:", "pub.client.soap", "pub.soapenv"],            "SOAP Web Service"),
        (["pub.storage:"],                                           "Document Store"),
        (["pub.file:"],                                              "File System"),
        (["pub.client.http:", "pub.rest", "pub.apigateway"],         "HTTP/REST API"),
    ]

    # Hostname segments that carry no system identity — skip when deriving a name from a URL
    _GENERIC_HOST_PARTS = {
        "api", "apis", "www", "web", "app", "apps", "gateway", "gw",
        "services", "service", "svc", "integration", "integrations",
        "connect", "connector", "ws", "rest", "soap", "portal", "hub",
        "prod", "dev", "uat", "sit", "test", "staging", "sandbox",
        "internal", "external", "corp", "enterprise", "cloud",
        "host", "server", "proxy", "lb", "cdn", "edge",
    }

    # Common TLDs and country codes — not meaningful system names
    _TLD_SET = {
        "com", "net", "org", "io", "gov", "edu", "co", "au", "uk", "us",
        "nz", "ca", "de", "fr", "in", "sg", "jp", "cn", "eu", "info",
        "biz", "xyz", "tech", "app", "dev", "ai", "cloud", "online",
        "site", "store", "av", "local", "internal",
    }

    def _system_from_url(self, url: str) -> str:
        """
        Derive a meaningful target system name from an HTTP/HTTPS URL or bare hostname.

        1. Check the full URL against _SYSTEM_PATTERNS (known SaaS / product domains).
        2. Extract the hostname and check each dot-separated segment against patterns
           using substring matching (catches 'googleapis' → 'google', etc.).
        3. Fall back to title-casing the first non-generic, non-TLD hostname segment.
        """
        # Normalise: accept bare hostnames as well as full URLs
        if not re.match(r'https?://', url, re.IGNORECASE):
            url = "http://" + url
        low_url = url.lower()

        # Step 1: pattern match against the full lowercased URL
        for keywords, label in self._SYSTEM_PATTERNS:
            if any(kw in low_url for kw in keywords):
                return label

        # Step 2: parse hostname, check each segment with substring matching
        m = re.match(r'https?://([^/:?#]+)', low_url)
        if not m:
            return ""
        hostname = m.group(1)          # e.g. "api.googleapis.com"
        parts = hostname.split(".")

        for part in parts:
            part_norm = part.replace("-", "").replace("_", "")
            if part_norm in self._GENERIC_HOST_PARTS or len(part_norm) <= 2:
                continue
            # Check every keyword: does the segment contain the keyword or vice-versa?
            for keywords, label in self._SYSTEM_PATTERNS:
                for kw in keywords:
                    kw_norm = kw.replace(".", "").replace("-", "").replace("_", "")
                    if len(kw_norm) < 3:
                        continue
                    if kw_norm in part_norm or part_norm in kw_norm:
                        return label

        # Step 3: title-case the first meaningful, non-TLD segment
        for part in parts:
            part_clean = part.replace("-", " ").replace("_", " ").strip()
            low_part   = part_clean.lower().replace(" ", "")
            if low_part in self._GENERIC_HOST_PARTS:
                continue
            if low_part in self._TLD_SET:
                continue
            if len(low_part) <= 2:
                continue
            return part_clean.title()

        return ""

    # ── Protocol inference ────────────────────────────────────────────────────
    PROTOCOL_MAP = {
        "JMS/Broker": ["pub.publish:publish", "pub.broker", "publish:publish"],
        "FTP":        ["pub.client.ftp:", "putftpfiles", "getftpfiles", "demo_commonutils.ftp"],
        "SFTP":       ["sftp", "pub.client.sftp"],
        "HTTP/REST":  ["pub.client.http:", "pub.rest", "pub.apigateway"],
        "SOAP":       ["pub.soap:", "pub.client.soap", "pub.soapenv"],
        "JMS":        ["pub.jms:", "pub.wmq:"],
        "SAP Adapter":["sap"],
        "JDBC/DB":    ["pub.db.", "pub.jdbc"],
        "File/IO":    ["pub.file:", "pub.io:"],
        "Email":      ["pub.client.smtp", "pub.mail"],
        "Storage":    ["pub.storage:"],
    }

    def infer_protocols(self, ext_calls: list) -> list:
        found    = []
        combined = " ".join(ext_calls).lower()
        for proto, hints in self.PROTOCOL_MAP.items():
            if any(h.lower() in combined for h in hints):
                found.append(proto)
        return found if found else ["Internal"]

    # webMethods Broker publish service names (exact match against ext_calls)
    _BROKER_PUBLISH_CALLS = frozenset({
        "pub.publish:publish", "pub.broker:publish", "publish:publish",
    })
    # JMS / MQ outbound send calls — also treated as Pub-Sub publishers
    # because they send messages to a JMS topic/queue that a trigger subscribes to.
    _JMS_SEND_CALLS = frozenset({
        "pub.jms:send", "pub.jms:sendandwait", "pub.jms:publish",
        "pub.wmq:put", "pub.wmq:putmessage",
    })

    def infer_pattern(self, ext_calls, has_inputs, has_outputs, namespace, fqn) -> tuple:
        combined = " ".join(ext_calls + [namespace, fqn]).lower()
        lower_calls = {c.strip().lower() for c in ext_calls}

        # Pub-Sub: webMethods Broker publish OR JMS/MQ send to a topic/queue.
        # Uses exact ext_calls matching to avoid false positives from FQN/namespace substrings.
        if lower_calls & (self._BROKER_PUBLISH_CALLS | self._JMS_SEND_CALLS):
            return ("Publish-Subscribe",
                    "Publishes or subscribes to messages via a messaging broker (JMS/WMQ).")

        if any(x in combined for x in ["pub.client.ftp:", "sftp", "pub.file", "pub.storage"]):
            if not has_outputs:
                return ("Fire-and-Forget",
                        "Sends data to an external system (FTP/file/storage) without waiting for a response.")

        if any(x in combined for x in ["getfile", "getftp", "poll", "batch", "schedule"]):
            return ("Scheduler",
                    "Reads or polls data from a source on a schedule and processes it as a batch.")

        if has_inputs or has_outputs:
            return ("Request-Response",
                    "Synchronous call — caller sends a request and waits for a structured response.")

        return ("Request-Response",
                "Synchronous service — receives input and returns output to the caller.")

    # ── node.ndf helpers ──────────────────────────────────────────────────────
    def _val(self, content: str, name: str) -> str:
        m = re.search(rf'<value name="{re.escape(name)}">([^<]*)</value>', content)
        return m.group(1).strip() if m else ""

    @staticmethod
    def _extract_service_comment(content: str) -> str:
        """
        Extract the service-level node_comment from node.ndf content.

        In a webMethods node.ndf, field/parameter-level node_comment entries
        appear INSIDE the <record name="svc_sig"> block.  The service-level
        description is a top-level value that appears AFTER svc_sig closes.

        We strip the svc_sig block first so that re.search finds only the
        service-level node_comment, not an empty field-level one.
        """
        # Remove the entire svc_sig block (contains field-level node_comment values)
        stripped = re.sub(
            r'<record name="svc_sig"[^>]*>.*?</record>\s*</record>',
            '', content, count=1, flags=re.DOTALL
        )
        m = re.search(r'<value name="node_comment">([^<]+)</value>', stripped)
        return m.group(1).strip() if m else ""

    @staticmethod
    def _extract_sig_rec_ref(content: str, sig_name: str) -> str:
        """
        Extract the first rec_ref document-type FQN from a sig_in or sig_out block
        in a node.ndf file.  Used to determine the published document type for JMS
        senders that never call pub.publish:publish directly.

        Example: sig_in contains a field of type Record with
          <value name="rec_ref">Demo_PurchaseOrder.documents:purchaseOrder_In</value>
        """
        m = re.search(
            rf'<record name="{sig_name}"[^>]*>(.*?)</record>\s*</record>',
            content, re.DOTALL)
        if not m:
            m = re.search(rf'<record name="{sig_name}"[^>]*>(.*)', content, re.DOTALL)
        block = m.group(1) if m else ""
        ref = re.search(r'<value name="rec_ref">([^<]+)</value>', block)
        return ref.group(1).strip() if ref else ""

    @staticmethod
    def _extract_jms_destination(flow_content: str) -> str:
        """
        Extract the JMS destination name that pub.jms:send publishes to.

        In a webMethods flow.xml the destinationName is set via a MAPSET step:
          FIELD="/destinationName;1;0" ... <value name="xml">EmpOrder</value>
        """
        if not flow_content or "pub.jms:send" not in flow_content:
            return ""
        m = re.search(
            r'FIELD="/destinationName[^"]*"[^>]*>.*?<value name="xml">([^<]+)</value>',
            flow_content, re.DOTALL | re.IGNORECASE)
        return m.group(1).strip() if m else ""

    def _extract_fields(self, content: str, sig_name: str) -> list:
        m = re.search(
            rf'<record name="{sig_name}"[^>]*>(.*?)</record>\s*</record>\s*<record name="sig_',
            content, re.DOTALL)
        if not m:
            m = re.search(rf'<record name="{sig_name}"[^>]*>(.*)', content, re.DOTALL)
        block = m.group(1) if m else content

        names = re.findall(r'<value name="field_name">([^<]+)</value>', block)
        types = re.findall(r'<value name="field_type">([^<]+)</value>', block)
        dims  = re.findall(r'<value name="field_dim">([^<]+)</value>',  block)

        fields = []
        for i, n in enumerate(names):
            t   = types[i] if i < len(types) else "?"
            dim = dims[i]  if i < len(dims)  else "0"
            fields.append(f"{n} : {t}{'[]' if dim == '1' else ''}")
        return fields

    # webMethods REST API Framework naming convention: service name → HTTP method
    _REST_NAME_MAP = {
        "_get":    "GET",
        "_post":   "POST",
        "_put":    "PUT",
        "_delete": "DELETE",
        "_patch":  "PATCH",
        "_head":   "HEAD",
        "_options":"OPTIONS",
    }

    def _extract_http_methods(self, content: str, svc_name: str = "") -> list:
        """
        Extract HTTP methods from node.ndf / .dsp content, falling back to the
        webMethods REST API Framework naming convention (_get → GET, etc.).
        """
        primary   = {"GET", "POST", "PUT", "DELETE", "PATCH"}
        secondary = {"HEAD", "OPTIONS", "TRACE"}

        # 1. Explicit method declaration in node.ndf / .dsp
        #    Handles both:  <value>GET</value>
        #                   <value name="method">GET</value>
        methods = re.findall(
            r'<value(?:\s+name="[^"]*")?>\s*([A-Z]+)\s*</value>',
            content)
        found_primary = sorted(m for m in methods if m in primary)
        if found_primary:
            return found_primary
        found_secondary = sorted(set(m for m in methods if m in secondary))
        if found_secondary:
            return found_secondary

        # 2. webMethods REST naming convention: _get / _post / _put / _delete / _patch
        if svc_name:
            method = self._REST_NAME_MAP.get(svc_name.lower())
            if method:
                return [method]

        return []

    # ── Flow step description ─────────────────────────────────────────────────
    def _extract_flow_steps(self, flow_content: str) -> list[str]:
        """
        Extract ordered step names/comments from a flow.xml.
        Returns list of step description strings.
        """
        if not flow_content:
            return []

        steps = []
        pattern = re.compile(
            r'<(?:INVOKE|MAPINVOKE|SEQUENCE|BRANCH|LOOP|EXIT)[^>]+DISPLAYNAME="([^"]+)"'
            r'|<COMMENT\s+VALUE="([^"]+)"',
            re.IGNORECASE | re.DOTALL
        )
        for m in pattern.finditer(flow_content):
            text = (m.group(1) or m.group(2) or "").strip()
            if text:
                steps.append(text)
        return steps

    @staticmethod
    def _extract_flow_comments(flow_content: str) -> str:
        """
        Extract all <COMMENT>...</COMMENT> text blocks from a flow.xml and
        return them joined as a single string.  These are the free-text comments
        developers write inside the flow editor (service description, step notes, etc.)
        """
        if not flow_content:
            return ""
        parts = re.findall(r'<COMMENT>(.*?)</COMMENT>', flow_content,
                           re.DOTALL | re.IGNORECASE)
        return " ".join(p.strip() for p in parts if p.strip())

    # ── Comment-based source-system extraction ────────────────────────────────

    # Regex patterns that identify the SOURCE system from natural-language text.
    # Each pattern captures the system name in group 1.
    # Ordered from most-specific to least-specific.
    _SOURCE_COMMENT_PATTERNS = [
        r'\breceives?\s+(?:data|messages?|requests?|events?|payload)?\s*from\s+([A-Za-z][A-Za-z0-9_\-\.]{1,50})',
        r'\binbound\s+from\s+([A-Za-z][A-Za-z0-9_\-\.]{1,50})',
        r'\bdata\s+(?:is\s+)?(?:received|coming|sent)\s+from\s+([A-Za-z][A-Za-z0-9_\-\.]{1,50})',
        r'\brequest\s+from\s+([A-Za-z][A-Za-z0-9_\-\.]{1,50})',
        r'\btriggered\s+by\s+([A-Za-z][A-Za-z0-9_\-\.]{1,50})',
        r'\bcalled\s+(?:by|from)\s+([A-Za-z][A-Za-z0-9_\-\.]{1,50})',
        r'\bpublished\s+by\s+([A-Za-z][A-Za-z0-9_\-\.]{1,50})',
        r'\boriginate[sd]?\s+from\s+([A-Za-z][A-Za-z0-9_\-\.]{1,50})',
        r'\bsource\s*[:\-]\s*([A-Za-z][A-Za-z0-9_\-\.]{1,50})',
        r'\bfrom\s+([A-Za-z][A-Za-z0-9_\-\.]{1,50})\s+(?:system|application|platform|endpoint)',
    ]

    # Generic words that must not be treated as a system name
    _COMMENT_STOPWORDS = {
        "the", "this", "a", "an", "is", "are", "was", "were", "be", "been",
        "being", "have", "has", "had", "will", "would", "could", "should",
        "may", "might", "must", "can", "service", "services", "system",
        "systems", "application", "applications", "integration", "integrations",
        "server", "servers", "data", "message", "messages", "request",
        "requests", "response", "responses", "file", "files", "queue",
        "topic", "broker", "adapter", "connector", "webmethods", "internal",
        "external", "inbound", "outbound", "flow", "step", "process",
        "processing", "invoke", "call", "calling", "function", "method",
        "which", "where", "when", "what", "how", "that", "it", "its",
        "their", "our", "your", "and", "or", "not", "with", "for", "to",
    }

    @classmethod
    def _extract_source_from_text(cls, text: str) -> str:
        """
        Parse natural-language comment/description text and return the source
        system name found in it, or "" if none detected.

        Examples:
          "This Service receive data from EBMS and send to SAP" → "EBMS"
          "Inbound from Oracle EBS, transforms and forwards to middleware" → "Oracle EBS"
          "Triggered by Salesforce platform event" → "Salesforce"
        """
        if not text:
            return ""
        for pat in cls._SOURCE_COMMENT_PATTERNS:
            m = re.search(pat, text, re.IGNORECASE)
            if m:
                candidate = m.group(1).strip().rstrip(".,;")
                if (candidate.lower() not in cls._COMMENT_STOPWORDS
                        and len(candidate) >= 2):
                    return candidate
        return ""

    def _extract_published_doc(self, flow_content: str) -> str:
        """Extract the document type published by this service, if any."""
        if not flow_content:
            return ""
        # Only extract a published doc for true webMethods Broker publishes.
        # pub.jms:send / pub.wmq:put are outbound transports, not Broker publishes.
        broker_publish_present = any(
            kw in flow_content
            for kw in ("pub.publish:publish", "pub.broker:publish", "publish:publish")
        )
        if not broker_publish_present:
            return ""

        for pattern in [
            r'<value name="docType">\s*([^<]+)\s*</value>',
            r'docType[^=]*=\s*"([^"]+)"',
            r'"docType"\s*,\s*"([^"]+)"',
            # webMethods: published document type appears as a rec_ref in the pipeline
            r'<value name="rec_ref">([A-Za-z][A-Za-z0-9._]*:[A-Za-z][A-Za-z0-9._]*)</value>',
        ]:
            m = re.search(pattern, flow_content, re.IGNORECASE)
            if m:
                return m.group(1).strip()
        return "(published document)"

    # ── Path resolution ───────────────────────────────────────────────────────
    def _parse_service_path(self, vpath: str) -> tuple | None:
        parts = vpath.replace("\\", "/").split("/")
        if "ns" in parts:
            ns_idx = parts.index("ns")
            # The directory immediately BEFORE ns/ is the actual package folder name
            # (e.g. "KsErpItemMasterMessaging"), NOT the first namespace segment ("KS").
            package = parts[ns_idx - 1] if ns_idx > 0 else ""
            parts   = parts[ns_idx + 1:]   # segments after ns/
        else:
            package = ""
        parts = parts[:-1]  # drop filename (node.ndf)
        if len(parts) < 2:
            return None
        svc_name  = parts[-1]
        namespace = ".".join(parts[:-1])    # e.g. "KS.ERP"
        if not package:
            package = parts[0]              # fallback: first namespace segment
        return package, namespace, svc_name

    # ── Trigger / subscriber detection ───────────────────────────────────────
    def _build_trigger_map(self, virtual_files: dict) -> dict[str, dict]:
        """
        Find all trigger services and their subscribed document types.
        Returns: {trigger_fqn: {"subscribed_doc": str, "package": str, "service_name": str}}
        """
        trigger_map = {}

        for vpath, content in virtual_files.items():
            norm = vpath.replace("\\", "/")
            # Trigger node.ndf files live under a path containing "/trigger/" or "/triggers/"
            if "/trigger/" not in norm and "/triggers/" not in norm:
                continue
            if not norm.endswith("/node.ndf"):
                continue

            parsed = self._parse_service_path(vpath)
            if not parsed:
                continue
            package, namespace, svc_name = parsed
            fqn = f"{namespace}:{svc_name}"

            # Try to find subscribed document type from sibling/parent node.idf
            folder   = "/".join(norm.split("/")[:-1])
            idf_path = folder + "/node.idf"
            parent_idf_path = "/".join(norm.split("/")[:-2]) + "/node.idf"

            subscribed_doc = ""
            for idf_p in (idf_path, parent_idf_path):
                idf_content = virtual_files.get(idf_p, "")
                if idf_content:
                    for pat in [
                        r'<value name="(?:subscriptions|docType|adapterTypeName)">([^<]+)</value>',
                        r'(?:subscriptions|docType)\s*=\s*"([^"]+)"',
                    ]:
                        m = re.search(pat, idf_content, re.IGNORECASE)
                        if m:
                            subscribed_doc = m.group(1).strip()
                            break
                if subscribed_doc:
                    break

            # Also look inside the trigger node.ndf itself
            if not subscribed_doc:
                for pat in [
                    r'<value name="(?:subscriptions|docType|messageType)">([^<]+)</value>',
                ]:
                    m = re.search(pat, content, re.IGNORECASE)
                    if m:
                        subscribed_doc = m.group(1).strip()
                        break

            # For JMS triggers: extract the destination (topic/queue) name from the
            # <array name="destinations"> block.  This is the precise match key for
            # JMS publishers that call pub.jms:send to the same destination.
            jms_dest_m = re.search(
                r'<array name="destinations"[^>]*>.*?<value name="destination">([^<]+)</value>',
                content, re.DOTALL)
            jms_destination = jms_dest_m.group(1).strip() if jms_dest_m else ""

            # If no broker/docType-based subscribed_doc was found, use the JMS
            # destination name as the subscribed_doc for display purposes.
            if not subscribed_doc and jms_destination:
                subscribed_doc = f"JMS Topic: {jms_destination}"

            # Extract explicit subscriber service FQNs from trigger conditions
            # e.g. <value name="serviceName">KS.ERP.services:receiveKsErpItemMasterMessaging</value>
            # Also handles JMS routingRules which use the same field name.
            subscriber_services = re.findall(
                r'<value name="serviceName">([^<]+)</value>', content)

            trigger_map[fqn] = {
                "subscribed_doc":      subscribed_doc,
                "jms_destination":     jms_destination,
                "subscriber_services": subscriber_services,
                "package":             package,
                "namespace":           namespace,
                "service_name":        svc_name,
                "fqn":                 fqn,
            }

        return trigger_map

    def _find_subscriber_service(self, trigger_info: dict, services: dict) -> str | None:
        """
        Given a trigger, find the actual subscriber service it invokes.
        Priority 1: explicit serviceName values from trigger conditions.
        Priority 2: name-matching fallback.
        """
        # Priority 1: use explicit serviceName(s) from trigger conditions
        for svc_fqn in trigger_info.get("subscriber_services", []):
            svc_fqn = svc_fqn.strip()
            if svc_fqn in services:
                return svc_fqn

        # Priority 2: name-match within the same package (non-trigger namespace)
        pkg      = trigger_info["package"]
        svc_name = trigger_info["service_name"]
        for fqn, svc in services.items():
            if svc["package"] == pkg and svc["service_name"] == svc_name:
                if "trigger" not in svc["namespace"].lower():
                    return fqn

        # Fallback: any service with matching name in the same package
        for fqn, svc in services.items():
            if svc["package"] == pkg and svc["service_name"] == svc_name:
                return fqn

        return None

    # ── Call chain tracing ────────────────────────────────────────────────────
    def _trace_chain(self, fqn: str, services: dict, all_fqns: set,
                     visited: frozenset = frozenset(), depth: int = 0) -> list[str]:
        """Return ordered list of all FQNs in the call chain (DFS)."""
        if fqn in visited or depth > 15:
            return [fqn]
        visited = visited | {fqn}

        svc      = services.get(fqn)
        internal = [c for c in (svc.get("ext_calls", []) if svc else []) if c in all_fqns]

        result = [fqn]
        for callee in internal:
            result.extend(self._trace_chain(callee, services, all_fqns, visited, depth + 1))
        return result

    def _get_leaves(self, fqn: str, services: dict, all_fqns: set,
                    visited: frozenset = frozenset(), depth: int = 0) -> list[str]:
        """Return all leaf (terminal) services in the call chain."""
        if fqn in visited or depth > 15:
            return [fqn]
        visited  = visited | {fqn}
        svc      = services.get(fqn)
        internal = [c for c in (svc.get("ext_calls", []) if svc else []) if c in all_fqns]

        if not internal:
            return [fqn]

        leaves = []
        for callee in internal:
            leaves.extend(self._get_leaves(callee, services, all_fqns, visited, depth + 1))
        return leaves or [fqn]

    def _trace_chain_to(self, source: str, target: str, services: dict,
                        all_fqns: set, visited: frozenset = frozenset(),
                        depth: int = 0) -> list[str]:
        """
        Trace the path from source to a specific target leaf (DFS).
        Returns the path as a list, or [] if no path found.
        """
        if source == target:
            return [source]
        if source in visited or depth > 15:
            return []
        visited = visited | {source}
        svc = services.get(source)
        if not svc:
            return []
        for callee in svc.get("ext_calls", []):
            if callee not in all_fqns:
                continue
            result = self._trace_chain_to(callee, target, services, all_fqns, visited, depth + 1)
            if result:
                return [source] + result
        return []

    # ── Resource & description helpers ───────────────────────────────────────
    @staticmethod
    def _ext_system_label(ext_calls: list) -> str:
        """Infer a human-readable external system name from a list of service calls."""
        combined = " ".join(ext_calls).lower()
        if "sap" in combined:                        return "SAP"
        if "sftp" in combined:                       return "SFTP server"
        if "pub.client.ftp" in combined:             return "FTP server"
        if "pub.soap" in combined:                   return "SOAP web service"
        if "pub.client.http" in combined or \
           "pub.rest" in combined:                   return "HTTP/REST API"
        if "pub.jms" in combined or \
           "pub.wmq" in combined:                    return "message broker (JMS/WMQ)"
        if "pub.db" in combined or \
           "pub.jdbc" in combined:                   return "database"
        if "pub.client.smtp" in combined or \
           "pub.mail" in combined:                   return "email server"
        if "pub.file" in combined or \
           "pub.storage" in combined:                return "file / storage system"
        return ""

    # Domains used only as XML namespace / schema declarations — never real endpoints
    _XML_SCHEMA_HOSTS = {
        "www.w3.org", "www.xml.org", "schemas.xmlsoap.org",
        "schemas.microsoft.com", "schemas.openxmlformats.org",
        "www.openarchives.org", "dublincore.org",
        "xml.apache.org", "www.topografix.com",
    }

    @classmethod
    def _is_schema_url(cls, url: str) -> bool:
        """Return True if the URL is an XML namespace / schema declaration, not a real endpoint."""
        low = url.lower()
        for host in cls._XML_SCHEMA_HOSTS:
            if host in low:
                return True
        # Also skip bare xmlns-style paths like http://*/XMLSchema or http://*/namespace
        if re.search(r'https?://[^/]+/[^/]*(?:xmlschema|namespace|schema|xmlns)',
                     low, re.IGNORECASE):
            return True
        return False

    def _build_package_hints(self, virtual_files: dict) -> tuple:
        """
        Scan all virtual files to build two dicts per package:

        Returns (pkg_hints, pkg_endpoints):
          pkg_hints     – {pkg: combined_lowercase_text} for keyword-based system detection.
                          Includes: IDF doc-type names, adapter alias names, hostnames from
                          URLs, JDBC type strings, and .properties/.config content.
          pkg_endpoints – {pkg: [endpoint_str, ...]} for the Target Endpoint column.
                          Contains actual connection strings / URLs / adapter aliases.
                          XML namespace / schema URLs are excluded.
        """
        host_re    = re.compile(r'https?://([a-zA-Z0-9\-\.]+)',     re.IGNORECASE)
        full_url_re= re.compile(r'https?://[^\s"<>\[\]]{5,}',       re.IGNORECASE)
        jdbc_re    = re.compile(r'jdbc:[a-zA-Z0-9:@\-\._/\\]+',     re.IGNORECASE)
        alias_re   = re.compile(r'ADAPTERNAME="([^"]+)"',            re.IGNORECASE)
        # Property lines that likely contain connection info
        prop_ep_re = re.compile(
            r'(?:url|host|endpoint|destination|server|address|queue|topic)'
            r'\s*[=:]\s*([^\s#\r\n]{4,})', re.IGNORECASE)

        pkg_parts: dict     = defaultdict(list)   # for hints (keyword matching)
        pkg_ep: dict        = defaultdict(list)   # for endpoints (display)

        for vpath, content in virtual_files.items():
            segments  = vpath.split("/")
            if not segments:
                continue
            pkg_name  = segments[0]
            low_vpath = vpath.lower()

            # ── IDF files: document-type name hints ──────────────────────────
            if low_vpath.endswith(".idf"):
                idf_name = low_vpath.rsplit("/", 1)[-1].replace(".idf", "")
                pkg_parts[pkg_name].append(idf_name)

            # ── .properties / .config: connection info ───────────────────────
            elif low_vpath.endswith(".properties") or low_vpath.endswith(".config"):
                pkg_parts[pkg_name].append(content.lower())
                for m in jdbc_re.finditer(content):
                    pkg_parts[pkg_name].append(m.group(0).lower())
                    pkg_ep[pkg_name].append(m.group(0))
                for m in prop_ep_re.finditer(content):
                    val = m.group(1).strip()
                    pkg_ep[pkg_name].append(val)

            # ── flow.xml: URLs, JDBC strings, adapter aliases ─────────────────
            elif low_vpath.endswith("/flow.xml") or low_vpath == "flow.xml":
                for m in host_re.finditer(content):
                    pkg_parts[pkg_name].append(m.group(1).lower())
                for m in full_url_re.finditer(content):
                    url = m.group(0)
                    if not self._is_schema_url(url):          # skip XML namespace URLs
                        pkg_ep[pkg_name].append(url)
                for m in jdbc_re.finditer(content):
                    pkg_parts[pkg_name].append(m.group(0).lower())
                    pkg_ep[pkg_name].append(m.group(0))
                for m in alias_re.finditer(content):
                    alias = m.group(1)
                    pkg_parts[pkg_name].append(alias.lower())
                    pkg_ep[pkg_name].append(f"Adapter: {alias}")

        hints     = {k: " ".join(v) for k, v in pkg_parts.items()}
        endpoints = {k: list(dict.fromkeys(v)) for k, v in pkg_ep.items()}  # dedup, preserve order
        return hints, endpoints

    def _extract_target_endpoint(self, chain: list, services: dict,
                                 pkg_endpoints: dict,
                                 target_system: str = "") -> str:
        """
        Return the most specific endpoint connection string for the target of a chain.

        Priority:
          1. JDBC connection string  (most specific — includes host/port/DB name)
          2. Full HTTP/HTTPS URL     (XML namespace / schema URLs are excluded)
          3. Adapter alias name      (SAP RFC destination, JDBC pool name, etc.)
          4. Any other endpoint value from .properties / .config
          5. target_system label     (fallback when no concrete endpoint is found)
        """
        jdbc_vals, http_vals, adapter_vals, other_vals = [], [], [], []

        def _classify(ep: str) -> None:
            low = ep.lower()
            if low.startswith("jdbc:"):
                jdbc_vals.append(ep)
            elif low.startswith("http"):
                if not self._is_schema_url(ep):   # exclude XML namespace URLs
                    http_vals.append(ep)
            elif low.startswith("adapter:"):
                adapter_vals.append(ep)
            else:
                other_vals.append(ep)

        # From individual services in the chain
        for fqn in chain:
            svc = services.get(fqn)
            if not svc:
                continue
            for ep in svc.get("svc_endpoints", []):
                _classify(ep)
            for alias in svc.get("adapter_aliases", []):
                adapter_vals.append(f"Adapter: {alias}")

        # From package-level .properties / .config
        pkgs = {services[f]["package"] for f in chain if f in services}
        for pkg in pkgs:
            for ep in pkg_endpoints.get(pkg, []):
                _classify(ep)

        for bucket in (jdbc_vals, http_vals, adapter_vals, other_vals):
            if bucket:
                return bucket[0]

        # No concrete endpoint found — return the target system name as a label
        return target_system if target_system and target_system not in (
            "Internal / IS Pipeline", "webMethods IS"
        ) else ""

    # ── Rule-driven source system detection ──────────────────────────────────

    def _apply_source_rule(self, rule: str, pattern: str, fqn: str, package: str,
                           pkg_hints: dict, chain: list, services: dict,
                           overrides: dict) -> str:
        """
        Apply a single named source-system detection rule.
        Returns the detected system label, or "" if the rule did not match.

        Supported rule names (configure order/presence in config.ini):
          manual_override   – [source_systems] package → label mapping
          scheduler         – Scheduler pattern → "IS Scheduler"
          comment_parsing   – Extract system name from developer node_comment / flow comments
          http_methods      – Service exposes HTTP verbs → "External Application"
          sap_adapter       – Inbound SAP RFC/IDoc adapter alias → "SAP (inbound RFC / Adapter Notification)"
          keyword_patterns  – 40+ keyword patterns across FQN, package, JDBC, URLs, adapter aliases
        """
        if rule == "manual_override":
            if overrides:
                for pkg_key, label in overrides.items():
                    if pkg_key.lower() == package.lower():
                        return label

        elif rule == "scheduler":
            if pattern == "Scheduler":
                return "IS Scheduler"

        elif rule == "comment_parsing":
            if services and chain:
                comment_text = ""
                for f in chain:
                    svc = services.get(f)
                    if svc:
                        comment_text += " " + svc.get("description", "")
                        comment_text += " " + svc.get("flow_comments", "")
                return self._extract_source_from_text(comment_text)

        elif rule == "http_methods":
            if services:
                top_svc = services.get(fqn, {})
                http_m  = [m for m in top_svc.get("http_methods", [])
                           if m and m.upper() not in ("N/A", "")]
                if http_m:
                    return "External Application"

        elif rule == "sap_adapter":
            if services and chain:
                for f in chain:
                    svc = services.get(f)
                    if not svc:
                        continue
                    aliases = " ".join(svc.get("adapter_aliases", [])).lower()
                    if any(kw in aliases for kw in ["sap", "rfc", "idoc"]):
                        return "SAP (inbound RFC / Adapter Notification)"

        elif rule == "keyword_patterns":
            pkg_hints_text = pkg_hints.get(package, "") if pkg_hints else ""
            desc_text, alias_text, inputs_text = "", "", ""
            if services and chain:
                for f in chain:
                    svc = services.get(f)
                    if svc:
                        desc_text   += " " + svc.get("description", "").lower()
                        alias_text  += " " + " ".join(svc.get("adapter_aliases", [])).lower()
                        inputs_text += " " + " ".join(svc.get("inputs", [])).lower()
            combined = " ".join([
                fqn.lower(), package.lower(),
                pkg_hints_text, desc_text, alias_text, inputs_text,
            ])
            for keywords, label in self._SYSTEM_PATTERNS:
                if any(kw in combined for kw in keywords):
                    return label

        return ""

    def _infer_source_system(self, pattern: str, fqn: str, package: str,
                             pkg_hints: dict = None,
                             chain: list = None,
                             services: dict = None,
                             overrides: dict = None,
                             rules: list = None,
                             default: str = "webMethods IS") -> str:
        """
        Infer the source system by applying named rules in priority order.
        The rule list and default are driven by config.ini [detection_priority].
        First rule that returns a non-empty string wins.
        """
        if rules is None:
            rules = ["manual_override", "scheduler", "comment_parsing",
                     "http_methods", "sap_adapter", "keyword_patterns"]
        for rule in rules:
            result = self._apply_source_rule(
                rule, pattern, fqn, package, pkg_hints, chain, services, overrides)
            if result:
                return result
        return default

    # ── Rule-driven target system detection ───────────────────────────────────

    def _apply_target_rule(self, rule: str, ext_calls: list, chain: list,
                           services: dict, pkg_hints: dict) -> str:
        """
        Apply a single named target-system detection rule.
        Returns the detected system label, or "" if the rule did not match.

        Supported rule names:
          keyword_patterns  – 40+ keyword patterns across ext_calls, FQN chain,
                              package names, JDBC/URL hints, descriptions, adapter aliases
          url_endpoint      – Applied externally in scan() after endpoint extraction;
                              listed here so it appears in the config but is a no-op here.
        """
        if rule == "keyword_patterns":
            lower_calls    = " ".join(e.lower() for e in ext_calls)
            fqn_text       = " ".join(f.lower() for f in chain)
            pkg_names_text = ""
            pkg_hints_text = ""
            desc_text      = ""
            alias_text     = ""
            if services and chain:
                pkgs = {services[f]["package"] for f in chain if f in services}
                pkg_names_text = " ".join(p.lower() for p in pkgs)
                if pkg_hints:
                    pkg_hints_text = " ".join(pkg_hints.get(p, "") for p in pkgs)
                for f in chain:
                    svc = services.get(f)
                    if svc:
                        desc_text  += " " + svc.get("description", "").lower()
                        alias_text += " " + " ".join(svc.get("adapter_aliases", [])).lower()
            combined = " ".join([
                lower_calls, fqn_text, pkg_names_text,
                pkg_hints_text, desc_text, alias_text,
            ])
            for keywords, label in self._SYSTEM_PATTERNS:
                if any(kw in combined for kw in keywords):
                    return label
        # url_endpoint is handled in scan() after the endpoint is extracted
        return ""

    def _infer_target_system(self, ext_calls: list, chain: list = (),
                             services: dict = None,
                             pkg_hints: dict = None,
                             rules: list = None,
                             default: str = "Internal / IS Pipeline") -> str:
        """
        Infer the target system by applying named rules in priority order.
        The rule list and default are driven by config.ini [detection_priority].
        """
        if rules is None:
            rules = ["keyword_patterns"]
        for rule in rules:
            result = self._apply_target_rule(rule, ext_calls, chain, services, pkg_hints)
            if result:
                return result
        return default

    # Maps internal protocol key → human-readable outbound label
    _PROTO_OUTBOUND = {
        "FTP":         "FTP",
        "SFTP":        "SFTP",
        "HTTP/REST":   "HTTP REST",
        "SOAP":        "SOAP",
        "JMS/Broker":  "webMethods Broker",
        "JMS":         "JMS",
        "SAP Adapter": "SAP RFC via WmSAP Adapter",
        "JDBC/DB":     "JDBC",
        "File/IO":     "File System",
        "Email":       "SMTP",
        "Storage":     "Document Store",
    }

    def _build_directional_protocol(
            self,
            pattern: str,
            http_methods: list,
            publisher_outbound: list,
            subscriber_outbound: list = None,
            source_system: str = "",
            target_sys: str = "") -> str:
        """
        Build a human-readable, directional Protocol(s) string.

        For combined Pub/Sub rows (publisher + subscriber in one row):
          "{pub_inbound} (inbound {methods}) / webMethods Broker / {sub_outbound} (outbound)"

        For non-Pub/Sub rows:
          "{inbound} (inbound {methods}) / {outbound} (outbound to {target})"

        For Scheduler:
          "Scheduler (inbound) / {outbound} (outbound)"
        """
        def _outbound_label(proto: str, qualifier: str = "") -> str:
            label = self._PROTO_OUTBOUND.get(proto, proto)
            return f"{label} ({qualifier})" if qualifier else f"{label} (outbound)"

        # ── Determine inbound description ──────────────────────────────────
        methods_str = ""
        if http_methods and http_methods not in (["N/A"], [""]):
            methods_str = " " + " / ".join(
                m for m in http_methods if m and m != "N/A")

        if pattern == "Scheduler":
            inbound = "Scheduler (inbound)"
        elif source_system and any(
                kw in source_system.lower()
                for kw in ["sap rfc", "adapter notification", "inbound rfc"]):
            inbound = "SAP RFC via WmSAP Adapter Notification (inbound)"
        elif source_system and "sap" in source_system.lower() and not methods_str:
            inbound = "SAP RFC via WmSAP Adapter (inbound)"
        else:
            inbound = f"HTTP REST (inbound{methods_str})"

        # ── Outbound parts ─────────────────────────────────────────────────
        parts = [inbound]

        if subscriber_outbound is not None:
            # Pub/Sub row: inbound → Broker (routing) → subscriber outbound
            parts.append("webMethods Broker (outbound)")
            tgt_q = f"outbound to {target_sys}" if target_sys and target_sys not in (
                "Internal / IS Pipeline", "webMethods IS", "") else "outbound"
            for p in subscriber_outbound:
                if p not in ("Internal", "JMS/Broker"):
                    parts.append(_outbound_label(p, tgt_q))
        else:
            # Non-Pub/Sub: inbound → outbound service calls
            tgt_q = f"outbound to {target_sys}" if target_sys and target_sys not in (
                "Internal / IS Pipeline", "webMethods IS", "") else "outbound"
            for p in publisher_outbound:
                if p != "Internal":
                    parts.append(_outbound_label(p, tgt_q if p not in ("JMS/Broker",) else "outbound"))

        # Deduplicate preserving order
        seen, unique = set(), []
        for p in parts:
            if p not in seen:
                seen.add(p)
                unique.append(p)
        return "\n".join(unique)

    @staticmethod
    def _get_dep_packages(chain: list, services: dict) -> str:
        """
        Return a sorted, comma-separated list of all custom package names
        that appear in the call chain (based on the services dict).
        """
        packages: set[str] = set()
        for fqn in chain:
            svc = services.get(fqn)
            if svc:
                packages.add(svc["package"])
        return ", ".join(sorted(packages))

    @staticmethod
    def _short_name(fqn: str) -> str:
        """Return the service's short name (last segment after ':' or '.')."""
        if ":" in fqn:
            return fqn.split(":")[-1]
        return fqn.split(".")[-1]

    def _chain_display(self, chain: list, services: dict, all_fqns: set) -> str:
        """
        Convert a list of FQNs (plus optional broker-step strings like '[Broker → DocType]')
        into a display string using short service names.
        Internal services use short name only; unknowns get '(external pkg)' suffix.
        """
        parts = []
        for item in chain:
            if item.startswith("["):          # broker marker — keep as-is
                parts.append(item)
            elif item in all_fqns:
                svc = services.get(item)
                parts.append(svc["service_name"] if svc else self._short_name(item))
            else:
                parts.append(f"{self._short_name(item)} (external pkg)")
        return " → ".join(parts)

    def _build_e2e_pubsub(self, pub_fqn: str, pub_chain: list, pub_doc: str,
                           sub_fqn: str, sub_chain: list,
                           pub_ext: list, sub_ext: list,
                           target_sys: str, services: dict) -> str:
        """
        Build a structured PUBLISHER / BROKER ROUTING / SUBSCRIBER / TARGET SYSTEM
        narrative for a Pub/Sub integration row (mirrors the reference format).
        """
        pub_svc  = services.get(pub_fqn, {})
        sub_svc  = services.get(sub_fqn, {})
        pub_name = pub_svc.get("service_name", self._short_name(pub_fqn))
        sub_name = sub_svc.get("service_name", self._short_name(sub_fqn)) if sub_fqn else ""
        pub_pkg  = pub_svc.get("package", "")
        sub_pkg  = sub_svc.get("package", "External Package") if sub_svc else "External Package"

        parts = []

        # ── Publisher section ─────────────────────────────────────────────────
        pub_steps = pub_svc.get("flow_steps", [])
        pub_desc  = pub_svc.get("description", "")
        pub_ext_label = self._ext_system_label(pub_ext)

        line = f"PUBLISHER ({pub_pkg}): The '{pub_name}' service is triggered and "
        if pub_desc:
            line += pub_desc.rstrip(".") + ". "
        elif pub_steps:
            line += self._step_summary(pub_steps, 4) + ". "
        doc_ref = f"'{pub_doc}' " if pub_doc else ""
        line += (f"On success, it transforms the data to the {doc_ref}canonical format "
                 f"and publishes it asynchronously to the webMethods Broker.")
        parts.append(line)

        # ── Broker section ────────────────────────────────────────────────────
        parts.append(
            f"BROKER ROUTING: The trigger subscribes to '{pub_doc}' documents "
            f"and routes them to the subscriber service."
        )

        # ── Subscriber section ────────────────────────────────────────────────
        if sub_svc:
            sub_steps    = sub_svc.get("flow_steps", [])
            sub_desc     = sub_svc.get("description", "")
            ftp_calls    = [e for e in sub_ext if "ftp" in e.lower()]
            sap_calls    = [e for e in sub_ext if "sap" in e.lower()]

            sub_line = f"SUBSCRIBER ({sub_pkg}): The '{sub_name}' service receives the message. "
            if ftp_calls:
                ftp_fn = self._short_name(ftp_calls[-1])
                sub_line += (
                    "It verifies the target system is reachable, logs the pipeline for audit, "
                    f"and transfers the data as a file to the FTP server via '{ftp_fn}'."
                )
            elif sap_calls:
                sub_line += "It processes the data and delivers it to the SAP system via adapter."
            elif sub_desc:
                sub_line += sub_desc.rstrip(".") + "."
            elif sub_steps:
                sub_line += "Steps: " + self._step_summary(sub_steps, 5) + "."
            else:
                sub_line += f"Processes and routes the message to {target_sys}."
            parts.append(sub_line)
        else:
            parts.append(
                f"SUBSCRIBER (External Package): The '{sub_name}' service receives the message. "
                f"(Service defined in a separate package — processes and routes to {target_sys}.)"
            )

        parts.append(f"TARGET SYSTEM: {target_sys}")
        return "\n".join(parts)

    def _build_e2e_service(self, fqn: str, chain: list, ext_calls: list,
                            target_sys: str, services: dict, all_fqns: set) -> str:
        """
        Build a structured SOURCE / INTERNAL CHAIN / TARGET SYSTEM
        narrative for a non-Pub/Sub integration row.
        """
        svc      = services.get(fqn, {})
        name     = svc.get("service_name", self._short_name(fqn))
        pkg      = svc.get("package", "")
        steps    = svc.get("flow_steps", [])
        desc     = svc.get("description", "")

        ftp_calls  = [e for e in ext_calls if "ftp" in e.lower()]
        sap_calls  = [e for e in ext_calls if "sap" in e.lower()]
        http_calls = [e for e in ext_calls if "http" in e.lower() or "rest" in e.lower()]

        line = f"SOURCE ({pkg}): The '{name}' service is the top-level entry point. "
        if desc:
            line += desc.rstrip(".") + ". "
        elif steps:
            line += "Flow steps: " + self._step_summary(steps, 6) + ". "

        if ftp_calls:
            if any("get" in e.lower() for e in ftp_calls):
                line += "Retrieves file(s) from FTP server. "
            else:
                fn = self._short_name(ftp_calls[-1])
                line += f"Transfers processed data to FTP server via '{fn}'. "
        elif sap_calls:
            line += "Delivers data to SAP system via adapter connection. "
        elif http_calls:
            line += "Sends request to HTTP/REST endpoint. "

        parts = [line]

        if len(chain) > 1:
            chain_names = [
                services[f]["service_name"] if f in services else self._short_name(f)
                for f in chain
            ]
            parts.append("INTERNAL CHAIN: " + " → ".join(chain_names) + ".")

        parts.append(f"TARGET SYSTEM: {target_sys}")
        return "\n".join(parts)

    @staticmethod
    def _step_summary(steps: list, limit: int = 4) -> str:
        if not steps:
            return ""
        shown = steps[:limit]
        tail  = f" (+ {len(steps) - limit} more)" if len(steps) > limit else ""
        return ", ".join(shown) + tail

    @staticmethod
    def _pkg_from_fqn(fqn: str) -> str:
        """Extract package name (first segment) from a fully-qualified service name."""
        return fqn.split(".")[0] if "." in fqn else fqn.split(":")[0]

    @staticmethod
    def _is_builtin_pkg(pkg: str) -> bool:
        """Return True for built-in webMethods packages that should be excluded."""
        pl = pkg.lower()
        return (pl.startswith("wm") or
                pl.startswith("pub") or
                pl.startswith("com.wm") or
                pl in ("default", "wmroot", "wmpackage"))

    # Namespace segments that mark a service as infrastructure (not a top-level integration)
    _INFRA_NS_SEGMENTS = {
        "utils", "util", "utilities", "utility",
        "startup", "shutdown",
        "map", "maps", "mapping", "mappings",
        "helper", "helpers",
    }

    # svc_type values that mark a service as infrastructure
    _INFRA_SVC_TYPES = {"map", "startup", "shutdown"}

    @classmethod
    def _is_infrastructure_service(cls, namespace: str, svc_type: str) -> bool:
        """
        Return True for services that should be excluded as standalone integration rows.
        Covers:
          - Utility / helper services  (utils, util, utilities, helper namespaces)
          - Startup / shutdown services (startup, shutdown namespaces or svc_type)
          - Map / mapping services      (map, maps, mapping namespaces or svc_type=map)
        These services are still discovered and used for call-chain tracing — they are
        just not emitted as independent rows in the Excel register.
        """
        ns_segments = {s.lower() for s in namespace.split(".")}
        if ns_segments & cls._INFRA_NS_SEGMENTS:
            return True
        if svc_type.lower() in cls._INFRA_SVC_TYPES:
            return True
        return False

    def _collect_resources(self, chain: list, services: dict, all_fqns: set) -> str:
        """
        Return a sorted, comma-separated list of unique *custom* package names
        referenced across the call chain.
        Built-in webMethods packages (pub.*, wm*, Wm*, com.wm.*) are excluded.
        """
        packages: set[str] = set()

        for fqn in chain:
            svc = services.get(fqn)
            if not svc:
                continue

            for call in svc.get("ext_calls", []):
                pkg = self._pkg_from_fqn(call)
                if pkg and not self._is_builtin_pkg(pkg):
                    packages.add(pkg)

            # Package of a published document type
            pub_doc = svc.get("published_doc", "")
            if pub_doc:
                pkg = pub_doc.split(".")[0] if "." in pub_doc else self._pkg_from_fqn(fqn)
                if pkg and not self._is_builtin_pkg(pkg):
                    packages.add(pkg)

        return ", ".join(sorted(packages))

    def _build_narrative_description(self, source_fqn: str, full_chain: list,
                                     target_fqn: str, services: dict,
                                     protocols: list, pattern: str,
                                     published_doc: str = "") -> str:
        """
        Build a meaningful plain-English end-to-end narrative of the integration flow.

        Structure:
          1. Entry: how it is triggered and what data it receives
          2. Middle: what each intermediate service does / which system it calls
          3. Target: how the flow ends (subscriber, external system, return)
        """
        source_svc  = services.get(source_fqn, {})
        target_svc  = services.get(target_fqn, {}) if target_fqn and target_fqn != source_fqn else {}
        source_name = source_svc.get("service_name", source_fqn.split(":")[-1])
        target_name = target_svc.get("service_name", target_fqn.split(":")[-1] if target_fqn else "")

        proto_str = " / ".join(protocols) \
                    if protocols and protocols != ["Internal"] else "an internal trigger"

        src_comment = source_svc.get("description", "").strip()
        src_steps   = source_svc.get("flow_steps", [])
        src_inputs  = [f.split(":")[0].strip() for f in source_svc.get("inputs",  [])][:3]
        src_ext_sys = self._ext_system_label(source_svc.get("ext_calls", []))

        # ── 1. Entry sentence ────────────────────────────────────────────────
        sentences = []
        input_str = f"({', '.join(src_inputs)})" if src_inputs else ""

        if pattern == "Publish-Subscribe":
            doc_str = f"'{published_doc}' " if published_doc else ""
            entry = (f"'{source_name}' is triggered via {proto_str} {input_str}."
                     f" It processes the incoming data and publishes the {doc_str}"
                     f"document to the message broker for downstream consumption.")
        else:
            action = src_comment or self._step_summary(src_steps, 3) or \
                     (f"calls {src_ext_sys}" if src_ext_sys else "processes the request")
            entry = (f"'{source_name}' is triggered via {proto_str} {input_str}"
                     f" and {action}.")
        sentences.append(entry)

        # ── 2. Intermediate services ─────────────────────────────────────────
        middle_parts = []
        for fqn in full_chain[1:]:
            if fqn == target_fqn:
                break
            svc = services.get(fqn)
            if not svc:
                continue
            name    = svc["service_name"]
            comment = svc.get("description", "").strip()
            steps   = svc.get("flow_steps", [])
            ext_sys = self._ext_system_label(svc.get("ext_calls", []))

            action = comment or self._step_summary(steps, 3) or \
                     (f"calls {ext_sys}" if ext_sys else "performs processing")
            middle_parts.append(f"'{name}' {action}")

        if middle_parts:
            if len(middle_parts) == 1:
                sentences.append(f"It then routes through {middle_parts[0]}.")
            else:
                joined = "; then ".join(middle_parts)
                sentences.append(f"The flow passes through: {joined}.")

        # ── 3. Target / end sentence ─────────────────────────────────────────
        if target_svc and target_fqn != source_fqn:
            tgt_comment = target_svc.get("description", "").strip()
            tgt_steps   = target_svc.get("flow_steps", [])
            tgt_ext_sys = self._ext_system_label(target_svc.get("ext_calls", []))
            tgt_outputs = [f.split(":")[0].strip() for f in target_svc.get("outputs", [])][:2]

            if pattern == "Publish-Subscribe":
                action = tgt_comment or self._step_summary(tgt_steps, 3) or \
                         (f"delivers data to {tgt_ext_sys}" if tgt_ext_sys else
                          "processes the received document")
                sentences.append(
                    f"The subscribing service '{target_name}' receives the published"
                    f" document and {action}.")
            else:
                if tgt_ext_sys:
                    action = tgt_comment or self._step_summary(tgt_steps, 3) or "sends the data"
                    sentences.append(
                        f"Finally, '{target_name}' {action} and delivers the result"
                        f" to {tgt_ext_sys}.")
                elif tgt_comment:
                    sentences.append(f"Finally, '{target_name}' {tgt_comment}.")
                elif tgt_steps:
                    sentences.append(
                        f"Finally, '{target_name}' performs: {self._step_summary(tgt_steps, 3)}.")
                elif tgt_outputs:
                    sentences.append(
                        f"Finally, '{target_name}' returns {', '.join(tgt_outputs)}"
                        f" to complete the integration flow.")
                else:
                    sentences.append(
                        f"Finally, '{target_name}' completes the integration flow.")

        return " ".join(sentences)

    # ── Main scan → produces integration rows ─────────────────────────────────
    def scan(self, virtual_files: dict[str, str],
             source_system_overrides: dict = None,
             source_rules: list = None,
             target_rules: list = None,
             source_default: str = "webMethods IS",
             target_default: str = "Internal / IS Pipeline") -> list[dict]:
        """
        Scan all virtual files and return a list of end-to-end integration rows.

        Each row represents one complete integration path:
        - Non-Pub/Sub services: 1 row per top-level service
        - Pub/Sub publishers: N rows — one per subscriber
        """
        services    = {}
        invocations = defaultdict(list)
        flow_index  = {}

        # ── Pass 1: discover all services ────────────────────────────────────
        for vpath, content in virtual_files.items():
            if not vpath.endswith("/node.ndf") and vpath != "node.ndf":
                continue
            if 'name="svc_type"' not in content:
                continue

            parsed = self._parse_service_path(vpath)
            if not parsed:
                continue
            package, namespace, svc_name = parsed
            fqn = f"{namespace}:{svc_name}"

            flow_vpath   = "/".join(vpath.split("/")[:-1]) + "/flow.xml"
            flow_content = virtual_files.get(flow_vpath, "")
            if flow_content:
                flow_index[flow_vpath] = fqn

            ext_calls = list(set(
                re.findall(r'(?:INVOKE|MAPINVOKE)[^>]*SERVICE="([^"]+)"', flow_content)))

            # Adapter connection alias names (SAP RFC dest, JDBC pool name, etc.)
            adapter_aliases = list(set(
                re.findall(r'ADAPTERNAME="([^"]+)"', flow_content, re.IGNORECASE)))

            # Full HTTP URLs and JDBC strings embedded in flow steps
            svc_endpoints = list(set(
                re.findall(r'https?://[^\s"<>\[\]]{5,}', flow_content, re.IGNORECASE)
                + re.findall(r'jdbc:[a-zA-Z0-9:@\-\._/\\]+', flow_content, re.IGNORECASE)
            ))

            services[fqn] = {
                "fqn":             fqn,
                "package":         package,
                "namespace":       namespace,
                "service_name":    svc_name,
                "svc_type":        self._val(content, "svc_type"),
                "is_public":       self._val(content, "is_public"),
                "description":     self._extract_service_comment(content),
                "http_methods":    self._extract_http_methods(content, svc_name),
                "inputs":          self._extract_fields(content, "sig_in"),
                "outputs":         self._extract_fields(content, "sig_out"),
                "ext_calls":       ext_calls,
                "adapter_aliases": adapter_aliases,
                "svc_endpoints":   svc_endpoints,
                "flow_steps":      self._extract_flow_steps(flow_content),
                "flow_comments":   self._extract_flow_comments(flow_content),
                "jms_destination": self._extract_jms_destination(flow_content),
                "published_doc":   (
                    self._extract_published_doc(flow_content)
                    # JMS senders use pub.jms:send to a named topic/queue.
                    # Use the destination name as the published-doc label so that
                    # it matches the same destination extracted from the trigger.
                    or (f"JMS Topic: {self._extract_jms_destination(flow_content)}"
                        if self._extract_jms_destination(flow_content) else "")
                    # Last-resort fallback: input sig rec_ref (for edge cases where
                    # the MAPSET destination format is not recognised above).
                    or (self._extract_sig_rec_ref(content, "sig_in")
                        if any(c.strip().lower() in self._JMS_SEND_CALLS
                               for c in ext_calls)
                        else "")
                ),
                "called_by":       [],
            }

        # ── Pass 2: build call graph ──────────────────────────────────────────
        all_fqns = set(services.keys())
        for vpath, content in virtual_files.items():
            if not vpath.endswith("/flow.xml") and vpath != "flow.xml":
                continue
            caller = flow_index.get(vpath)
            if not caller:
                continue
            for callee in re.findall(r'(?:INVOKE|MAPINVOKE)[^>]*SERVICE="([^"]+)"', content):
                callee = callee.strip()
                if callee in all_fqns:
                    invocations[callee].append(caller)

        # ── Pass 2b: build package-level system hints and endpoints ──────────
        pkg_hints, pkg_endpoints = self._build_package_hints(virtual_files)

        # ── Pass 3: identify top-level services ───────────────────────────────
        top_level_services = {}
        for fqn, m in services.items():
            internal_callers = [c for c in invocations.get(fqn, []) if c in all_fqns and c != fqn]
            m["called_by"]   = internal_callers
            m["is_top_level"] = len(internal_callers) == 0

            if m["is_top_level"]:
                # Skip infrastructure services — they are used in call-chain tracing
                # but should not appear as standalone rows in the register.
                if self._is_infrastructure_service(m["namespace"], m["svc_type"]):
                    continue

                # Collect ext_calls from the full call chain so that pattern
                # detection works correctly when pub.publish:publish (or other
                # pattern-defining calls) are made by a delegated child service
                # rather than directly by the top-level service itself.
                chain_for_pattern = self._trace_chain(fqn, services, all_fqns)
                chain_ext_calls: list[str] = []
                for _cfqn in chain_for_pattern:
                    _cs = services.get(_cfqn)
                    if _cs:
                        chain_ext_calls.extend(_cs.get("ext_calls", []))

                protocols              = self.infer_protocols(chain_ext_calls)
                pattern, pattern_desc  = self.infer_pattern(
                    chain_ext_calls, bool(m["inputs"]), bool(m["outputs"]),
                    m["namespace"], fqn)
                m["protocols"]         = protocols
                m["pattern"]           = pattern
                m["pattern_desc"]      = pattern_desc
                m["calls_internal"]    = [c for c in m["ext_calls"] if c in all_fqns]
                m["calls_external"]    = [c for c in m["ext_calls"] if c not in all_fqns]
                top_level_services[fqn] = m

        # ── Pass 4: find triggers / subscribers ───────────────────────────────
        trigger_map = self._build_trigger_map(virtual_files)

        # Build publisher → subscribers mapping
        # Match by subscribed document type vs published document type
        pub_to_subscribers: dict[str, list[dict]] = defaultdict(list)

        for pub_fqn, pub_svc in top_level_services.items():
            is_pubsub = pub_svc.get("pattern") == "Publish-Subscribe"

            if not is_pubsub:
                continue

            # Resolve published_doc from the chain (publisher may delegate to a child service)
            published_doc = pub_svc.get("published_doc", "")
            if not published_doc or published_doc == "(published document)":
                pub_chain = self._trace_chain(pub_fqn, services, all_fqns)
                for _cfqn in pub_chain[1:]:
                    _cd = (services.get(_cfqn) or {}).get("published_doc", "")
                    if _cd and _cd != "(published document)":
                        published_doc = _cd
                        break

            # Also resolve jms_destination from the chain (in case a child service does the send)
            pub_jms_dest = pub_svc.get("jms_destination", "")
            if not pub_jms_dest:
                pub_chain_for_jms = self._trace_chain(pub_fqn, services, all_fqns)
                for _cfqn in pub_chain_for_jms[1:]:
                    _cd = (services.get(_cfqn) or {}).get("jms_destination", "")
                    if _cd:
                        pub_jms_dest = _cd
                        break

            for trig_fqn, trig_info in trigger_map.items():
                sub_doc = trig_info["subscribed_doc"]
                trig_jms_dest = trig_info.get("jms_destination", "")

                # Match priority:
                # 1. JMS destination name (most precise — EmpOrder == EmpOrder)
                # 2. Broker document type substring match
                # 3. Same-package fallback (least precise)
                matched = (
                    # JMS destination match: publisher sends to the exact topic the trigger subscribes to
                    (pub_jms_dest and trig_jms_dest and
                     pub_jms_dest.strip().lower() == trig_jms_dest.strip().lower()) or
                    # Broker doc-type match
                    (published_doc and sub_doc and (
                        published_doc.lower() in sub_doc.lower() or
                        sub_doc.lower() in published_doc.lower()
                    )) or
                    # Fallback: same package name suggests related pub/sub
                    (pub_svc["package"].replace("Pub", "") == trig_info["package"].replace("Sub", "")) or
                    (pub_svc["package"] == trig_info["package"])
                )
                if matched:
                    # Create one entry per subscriber service listed in the trigger conditions.
                    # A trigger can route to multiple services (multiple conditions).
                    explicit_known   = [s.strip() for s in trig_info.get("subscriber_services", [])
                                        if s.strip() in services]
                    explicit_unknown = [s.strip() for s in trig_info.get("subscriber_services", [])
                                        if s.strip() and s.strip() not in services]

                    if explicit_known:
                        for sub_svc_fqn in explicit_known:
                            sub_svc = services[sub_svc_fqn]
                            pub_to_subscribers[pub_fqn].append({
                                "trigger_fqn":    trig_fqn,
                                "subscriber_fqn": sub_svc_fqn,
                                "subscribed_doc": sub_doc,
                                "package":        sub_svc["package"],
                                "service_name":   sub_svc["service_name"],
                            })
                    elif explicit_unknown:
                        # Subscriber is in an external (unscanned) package — use its FQN as target
                        for sub_svc_fqn in explicit_unknown:
                            pkg = sub_svc_fqn.split(".")[0] if "." in sub_svc_fqn else ""
                            svc_name = sub_svc_fqn.split(":")[-1] if ":" in sub_svc_fqn else sub_svc_fqn
                            pub_to_subscribers[pub_fqn].append({
                                "trigger_fqn":    trig_fqn,
                                "subscriber_fqn": sub_svc_fqn,
                                "subscribed_doc": sub_doc,
                                "package":        pkg,
                                "service_name":   svc_name,
                            })
                    else:
                        # Fallback: name-matching
                        sub_svc_fqn = self._find_subscriber_service(trig_info, services)
                        pub_to_subscribers[pub_fqn].append({
                            "trigger_fqn":    trig_fqn,
                            "subscriber_fqn": sub_svc_fqn,
                            "subscribed_doc": sub_doc,
                            "package":        trig_info["package"],
                            "service_name":   trig_info["service_name"],
                        })

        # ── Pass 5: build integration rows ────────────────────────────────────

        # Collect all subscriber FQNs so they are NOT emitted as standalone rows.
        # A subscriber is already represented via its publisher's expanded rows.
        known_subscribers: set[str] = set()
        for subs in pub_to_subscribers.values():
            for sub in subs:
                # Add both subscriber_fqn and trigger_fqn as fallback
                if sub["subscriber_fqn"]:
                    known_subscribers.add(sub["subscriber_fqn"])
                if sub["trigger_fqn"]:
                    known_subscribers.add(sub["trigger_fqn"])

        # Build the set of ALL services reachable (as non-entry) from any top-level service.
        # This suppresses services that the call graph failed to exclude as non-top-level
        # (e.g. when a service is called by another top-level service but the INVOKE FQN
        # didn't match exactly — so invocations[] was empty and it appeared top-level).
        reachable_from_top: set[str] = set()
        for tfqn in top_level_services:
            for cfqn in self._trace_chain(tfqn, services, all_fqns)[1:]:
                reachable_from_top.add(cfqn)

        rows = []

        for fqn, svc in sorted(top_level_services.items(),
                                key=lambda x: (x[1]["package"], x[1]["service_name"])):

            # Skip subscriber services — represented via their publisher's rows
            if fqn in known_subscribers:
                continue

            # Skip services that are reachable (internally used) from another top-level service.
            # This prevents duplicate rows when the call graph has FQN-format gaps.
            if fqn in reachable_from_top:
                continue

            is_pubsub   = svc.get("pattern") == "Publish-Subscribe"
            subscribers = pub_to_subscribers.get(fqn, [])
            chain       = self._trace_chain(fqn, services, all_fqns)
            pattern     = svc["pattern"]
            # Collect published_doc from the chain — publisher may delegate to a child service
            pub_doc = svc.get("published_doc", "")
            if not pub_doc or pub_doc == "(published document)":
                for _cfqn in chain[1:]:
                    _cd = (services.get(_cfqn) or {}).get("published_doc", "")
                    if _cd and _cd != "(published document)":
                        pub_doc = _cd
                        break

            # Collect ext_calls across the publisher chain
            pub_ext: list[str] = []
            for _cfqn in chain:
                _cs = services.get(_cfqn)
                if _cs:
                    pub_ext.extend(_cs.get("ext_calls", []))

            # Common row fields (same for every row from this top-level service)
            _src_pkg = svc["package"]
            _src_svc = svc["service_name"]
            _src_fqn = fqn
            _http    = ", ".join(svc["http_methods"]) or "N/A"
            _audit   = svc.get("audit_level", "")
            _retry   = svc.get("retry_max", "")
            # Circuit breaker: convert raw value to Yes / No
            _cb_raw  = str(svc.get("cb_enabled", "")).lower()
            _cb      = "Yes" if _cb_raw == "true" else ("No" if _cb_raw == "false" else _cb_raw)
            # Source system — what external system triggers / owns this entry point
            _src_sys = self._infer_source_system(
                pattern, fqn, _src_pkg, pkg_hints, chain, services,
                source_system_overrides,
                rules=source_rules, default=source_default)

            def _make_row(display_chain: str, dep_pkgs: str, proto: str,
                          pdesc: str, e2e: str, target_svc: str, target_sys: str,
                          target_endpoint: str = "",
                          src_sys_override: str = "",
                          __pkg=_src_pkg, __svc=_src_svc, __fqn=_src_fqn,
                          __http=_http, __pat=pattern,
                          __src_sys=_src_sys) -> dict:
                return {
                    "Source Package":              __pkg,
                    "Source Service":              __svc,
                    "Source System":               src_sys_override or __src_sys,
                    "FQN (Top-Level Service)":     __fqn,
                    "Protocol(s)":                 proto,
                    "Integration Pattern":         __pat,
                    "Pattern Description":         pdesc,
                    "HTTP Methods":                __http,
                    "Internal Call Chain":         display_chain,
                    "End-to-End Flow Description": e2e,
                    "Target / End Service":        target_svc,
                    "Target System":               target_sys,
                    "Target Endpoint":             target_endpoint,
                    "Dependent Package(s)":        dep_pkgs,
                }

            if is_pubsub and subscribers:
                # ── Pub/Sub: one row per subscriber ──────────────────────────
                broker_step = f"[Broker → {pub_doc}]" if pub_doc else "[Broker]"

                for sub in subscribers:
                    sub_fqn   = sub["subscriber_fqn"] or sub["trigger_fqn"]
                    sub_svc   = services.get(sub_fqn)
                    sub_chain = self._trace_chain(sub_fqn, services, all_fqns) if sub_fqn else []

                    # Ext calls from subscriber chain
                    sub_ext: list[str] = []
                    for _sf in sub_chain:
                        _ss = services.get(_sf)
                        if _ss:
                            sub_ext.extend(_ss.get("ext_calls", []))

                    # Target system from subscriber ext calls (must come before protocol build)
                    target_sys = self._infer_target_system(
                        sub_ext, sub_chain, services, pkg_hints,
                        rules=target_rules, default=target_default)

                    # Protocol: directional string covering publisher inbound → Broker → subscriber outbound
                    sub_protos = [p for p in self.infer_protocols(sub_ext)
                                  if p not in ("Internal", "JMS/Broker")]
                    http_m = [m for m in svc.get("http_methods", []) if m and m != "N/A"]
                    proto_str = self._build_directional_protocol(
                        pattern, http_m,
                        publisher_outbound=[],
                        subscriber_outbound=sub_protos,
                        source_system=_src_sys,
                        target_sys=target_sys,
                    )

                    # Pattern description: specific publisher→trigger→subscriber narrative
                    trig_name = self._short_name(sub["trigger_fqn"])
                    sub_name  = self._short_name(sub_fqn)
                    pdesc = (
                        f"Publisher '{_src_svc}' retrieves and publishes the '{pub_doc}' "
                        f"canonical document to the Broker. "
                        f"Trigger '{trig_name}' subscribes to '{pub_doc}' "
                        f"and routes to '{sub_name}' for processing."
                    )

                    # Call chain: publisher (short names) + [Broker→DocType] + subscriber (short names)
                    pub_short = self._chain_display(chain, services, all_fqns)
                    if sub_chain:
                        sub_short = self._chain_display(sub_chain, services, all_fqns)
                        display_chain = f"{pub_short}\n  {broker_step}\n  → {sub_short}"
                    else:
                        display_chain = f"{pub_short}\n  {broker_step}\n  → {sub_name} (external pkg)"

                    # Dep packages: from both chains
                    fqn_chain = chain + sub_chain
                    dep_pkgs  = self._get_dep_packages(fqn_chain, services)

                    # E2E description
                    e2e = self._build_e2e_pubsub(
                        fqn, chain, pub_doc,
                        sub_fqn, sub_chain,
                        pub_ext, sub_ext,
                        target_sys, services)

                    # Target / End Service: full FQN of the subscriber service
                    target_svc = sub_fqn if sub_fqn else sub_name

                    # Target endpoint from subscriber chain
                    tgt_endpoint = self._extract_target_endpoint(
                        sub_chain, services, pkg_endpoints, target_sys)

                    # url_endpoint rule: derive target_sys from the actual URL endpoint
                    if ("url_endpoint" in (target_rules or ["url_endpoint"])
                            and tgt_endpoint
                            and re.match(r'https?://', tgt_endpoint, re.IGNORECASE)):
                        url_sys = self._system_from_url(tgt_endpoint)
                        if url_sys:
                            target_sys = url_sys

                    # Source system: use the publisher's inferred source (_src_sys) when
                    # a specific external system was identified (e.g. from a developer
                    # comment like "receive data from EBMS").  Only fall back to the
                    # "webMethods Broker" label when no specific source was found.
                    trig_short  = self._short_name(sub["trigger_fqn"])
                    doc_part    = f" \u2013 {pub_doc}" if pub_doc else ""
                    broker_label = f"webMethods Broker (Trigger: {trig_short}{doc_part})"
                    src_override = "" if _src_sys not in ("webMethods IS", "") \
                                   else broker_label

                    rows.append(_make_row(display_chain, dep_pkgs, proto_str,
                                          pdesc, e2e, target_svc, target_sys,
                                          tgt_endpoint,
                                          src_sys_override=src_override))

            else:
                # ── Non-Pub/Sub: always exactly ONE row ───────────────────────
                target_sys = self._infer_target_system(
                    pub_ext, chain, services, pkg_hints,
                    rules=target_rules, default=target_default)

                # Call chain using short service names
                display_chain = self._chain_display(chain, services, all_fqns)

                # Dep packages
                dep_pkgs = self._get_dep_packages(chain, services)

                # E2E description
                e2e = self._build_e2e_service(fqn, chain, pub_ext, target_sys, services, all_fqns)

                # Pattern description
                pdesc = svc["pattern_desc"]

                # Target / End Service = the top-level service's own FQN
                # (for Request-Response the entry point IS the target from the caller's view)
                target_svc = fqn

                # Directional protocol string
                # Use pub_ext (chain-wide ext_calls) so outbound protocols from
                # child/delegate services are included, not just the top-level service's own calls.
                http_m     = [m for m in svc.get("http_methods", []) if m and m != "N/A"]
                out_protos = [p for p in self.infer_protocols(pub_ext) if p != "Internal"]
                proto_str  = self._build_directional_protocol(
                    pattern, http_m,
                    publisher_outbound=out_protos,
                    subscriber_outbound=None,
                    source_system=_src_sys,
                    target_sys=target_sys,
                )

                # Target endpoint from the full chain
                tgt_endpoint = self._extract_target_endpoint(
                    chain, services, pkg_endpoints, target_sys)

                # url_endpoint rule: derive target_sys from the actual URL endpoint
                if ("url_endpoint" in (target_rules or ["url_endpoint"])
                        and tgt_endpoint
                        and re.match(r'https?://', tgt_endpoint, re.IGNORECASE)):
                    url_sys = self._system_from_url(tgt_endpoint)
                    if url_sys:
                        target_sys = url_sys

                rows.append(_make_row(display_chain, dep_pkgs, proto_str,
                                       pdesc, e2e, target_svc, target_sys,
                                       tgt_endpoint))

        return rows
