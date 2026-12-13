import pandas as pd
import uuid
import json
import os
import xml.etree.ElementTree as ET
import base64
import subprocess
import time

from pathlib import Path
from urllib.parse import urljoin, urlparse, urlencode, parse_qsl

from urllib.parse import urlparse
from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.responses import FileResponse
from fastapi.middleware.cors import CORSMiddleware


app = FastAPI()


# Allow React Vite frontend access
app.add_middleware(
    CORSMiddleware,
    allow_origins=[
        "*"
    ],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


DOWNLOAD_FOLDER = "downloads"

os.makedirs(DOWNLOAD_FOLDER, exist_ok=True)


# -----------------------------
# URL Parser
# -----------------------------

def build_url_object(raw_url):

    parsed = urlparse(str(raw_url))

    return {
        "raw": raw_url,
        "protocol": parsed.scheme,
        "host": parsed.hostname.split(".")
            if parsed.hostname else [],

        "path": parsed.path.strip("/").split("/")
            if parsed.path else [],

        "query": [
            {
                "key": k,
                "value": v
            }
            for k, v in [
                q.split("=", 1)
                for q in parsed.query.split("&")
                if "=" in q
            ]
        ] if parsed.query else []
    }



# -----------------------------
# Header Parser
# -----------------------------

def parse_headers(headers_raw):

    headers = []

    if pd.isna(headers_raw):
        return headers


    for header in str(headers_raw).split(","):

        if ":" in header:

            key, value = header.split(":", 1)

            headers.append({
                "key": key.strip(),
                "value": value.strip(),
                "type": "text"
            })


    return headers



# -----------------------------
# Excel -> Postman Converter
# -----------------------------

def convert_excel_to_postman_df(
        df,
        collection_name="Generated from Excel"
):

    collection = {

        "info": {
            "name": collection_name,
            "_postman_id": str(uuid.uuid4()),

            "schema":
            "https://schema.getpostman.com/json/collection/v2.1.0/collection.json"
        },

        "item": []
    }


    VALID_METHODS = {
        "GET",
        "POST",
        "PUT",
        "DELETE",
        "PATCH",
        "OPTIONS",
        "HEAD"
    }


    errors = []


    for index, row in df.iterrows():

        excel_row_number = index + 2


        test_name = str(
            row.get(
                "TestName",
                "Unnamed Request"
            )
        ).strip()


        method = str(
            row.get(
                "Method",
                "GET"
            )
        ).upper().strip()


        url = row.get(
            "URL",
            ""
        )


        headers = parse_headers(
            row.get("Headers")
        )


        payload = row.get(
            "Payload"
        )


        # Validation

        if method not in VALID_METHODS:

            errors.append(
                f"Row {excel_row_number} ({test_name}) - Invalid HTTP method '{method}'"
            )


        if pd.isna(url) or str(url).strip() == "":

            errors.append(
                f"Row {excel_row_number} ({test_name}) - URL cannot be blank"
            )


        if method in {
            "POST",
            "PUT",
            "PATCH"
        }:

            if pd.isna(payload) or str(payload).strip() == "":

                errors.append(
                    f"Row {excel_row_number} ({test_name}) - Payload required for {method}"
                )


        if any(
            f"Row {excel_row_number}" in error
            for error in errors
        ):
            continue



        request_item = {

            "name": test_name,

            "request": {

                "method": method,

                "header": headers,

                "url": build_url_object(url)
            }
        }



        if method in {
            "POST",
            "PUT",
            "PATCH"
        }:

            request_item["request"]["body"] = {

                "mode": "raw",

                "raw": str(payload),

                "options": {

                    "raw": {
                        "language": "json"
                    }
                }
            }



        collection["item"].append(
            request_item
        )



    if errors:

        return None, errors


    return collection, None

# -----------------------------
# Postman -> Excel
# -----------------------------

def headers_to_string(headers):
    """
    Convert Postman header array to:
    Content-Type: application/json, Authorization: Bearer xxx
    """
    if not headers:
        return ""

    return ", ".join(
        f"{h.get('key','')}: {h.get('value','')}"
        for h in headers
    )


def formdata_to_string(formdata):
    """
    Convert form-data list into readable string.
    """
    if not formdata:
        return "", ""

    values = []
    file_path = ""

    for item in formdata:

        if item.get("type") == "file":
            file_path = item.get("src", "")
            values.append(f"{item['key']}=<FILE>")

        else:
            values.append(f"{item['key']}={item.get('value','')}")

    return ", ".join(values), file_path


def build_raw_url(url):

    if isinstance(url, str):
        return url

    if isinstance(url, dict):

        if url.get("raw"):
            return url["raw"]

        protocol = url.get("protocol", "http")
        host = ".".join(url.get("host", []))
        path = "/".join(url.get("path", []))

        raw = f"{protocol}://{host}"

        if path:
            raw += "/" + path

        query = url.get("query", [])

        if query:
            q = "&".join(
                f"{x['key']}={x['value']}"
                for x in query
            )
            raw += "?" + q

        return raw

    return ""


def convert_postman_to_template(collection):

    rows = []

    items = collection.get("item", [])

    for item in items:

        request = item.get("request", {})

        body = request.get("body", {})

        body_type = ""
        payload = ""
        form_data = ""
        file_path = ""

        if body:

            mode = body.get("mode", "")

            body_type = mode

            if mode == "raw":

                payload = body.get("raw", "")

            elif mode == "formdata":

                form_data, file_path = formdata_to_string(
                    body.get("formdata", [])
                )

            elif mode == "urlencoded":

                form_data = ", ".join(
                    f"{x['key']}={x.get('value','')}"
                    for x in body.get("urlencoded", [])
                )

        rows.append({

            "TestName":
                item.get("name", ""),

            "Method":
                request.get("method", ""),

            "URL":
                build_raw_url(request.get("url")),

            "Headers":
                headers_to_string(
                    request.get("header", [])
                ),

            "BodyType":
                body_type,

            "Payload":
                payload,

            "FormData":
                form_data,

            "FilePath":
                file_path,

            "ExpectedStatus":
                "",

            "ExpectedResponseContains":
                "",

            "Skip?":
                "",

            "GlobalVariableJsonorXMLPath":
                "",

            "GlobalVariable":
                "",

            "JsonorXML":
                ""
        })

    return pd.DataFrame(rows)
# ==========================================
# XLSX TO JMETER CONVERTER
# ==========================================

def get_value(row, column, default=""):
    value = row.get(column, default)

    if pd.isna(value):
        return default

    return str(value).strip()


def parse_json_field(value, field_name):
    if not value:
        return {}

    try:
        result = json.loads(value)

        if not isinstance(result, dict):
            raise ValueError("Expected a JSON object")

        return result

    except Exception as exc:
        raise ValueError(
            f"Invalid {field_name}: {exc}"
        )





def resolve_authentication(row):

    auth_type = get_value(
        row, "AuthenticationType", "NONE"
    ).upper()

    username = get_value(row, "AuthUsername")
    password = get_value(row, "AuthPassword")
    auth_value = get_value(row, "AuthenticationValue")
    use_variable = get_value(row, "UseExtractedVariable")

    if auth_type == "NONE":
        return None

    elif auth_type == "BASIC":

        if not username or not password:
            raise ValueError(
                "Basic authentication requires username and password"
            )

        credentials = f"{username}:{password}"

        if "${" in credentials:
            encoded = f"${{__base64Encode({credentials})}}"
        else:
            encoded = base64.b64encode(
                credentials.encode("utf-8")
            ).decode("ascii")

        return "Authorization", f"Basic {encoded}"

    elif auth_type == "BEARER":

        token = use_variable or auth_value

        if not token:
            raise ValueError(
                "Bearer token missing. Configure AuthenticationValue "
                "or UseExtractedVariable."
            )

        if token.startswith("${") and token.endswith("}"):
            return "Authorization", f"Bearer {token}"

        if token.lower().startswith("bearer "):
            return "Authorization", token

        return "Authorization", f"Bearer {token}"

    elif auth_type == "API_KEY":

        if not auth_value:
            raise ValueError("API key is missing")

        return "x-api-key", auth_value

    else:
        raise ValueError(
            f"Unsupported authentication type: {auth_type}"
        )

# ==========================================
# XML HELPERS
# ==========================================

def add_element(parent, tag, attributes=None, text=None):

    element = ET.SubElement(
        parent,
        tag,
        attributes or {}
    )

    if text is not None:
        element.text = str(text)

    return element


def string_prop(parent, name, value):

    return add_element(
        parent,
        "stringProp",
        {"name": name},
        value
    )


def bool_prop(parent, name, value):

    return add_element(
        parent,
        "boolProp",
        {"name": name},
        str(value).lower()
    )


def int_prop(parent, name, value):

    return add_element(
        parent,
        "intProp",
        {"name": name},
        value
    )


def create_hash_tree(parent):

    return add_element(parent, "hashTree")


# ==========================================
# HEADER MANAGER
# ==========================================

def create_header_manager(parent, headers):

    manager = add_element(
        parent,
        "HeaderManager",
        {
            "guiclass": "HeaderPanel",
            "testclass": "HeaderManager",
            "testname": "HTTP Header Manager",
            "enabled": "true"
        }
    )

    collection = add_element(
        manager,
        "collectionProp",
        {"name": "HeaderManager.headers"}
    )

    for key, value in headers.items():

        header = add_element(
            collection,
            "elementProp",
            {
                "name": key,
                "elementType": "Header"
            }
        )

        string_prop(header, "Header.name", key)
        string_prop(header, "Header.value", value)

    create_hash_tree(parent)


# ==========================================
# RESPONSE ASSERTION
# ==========================================


def create_response_assertion(
    parent,
    expected_status,
    expected_contains=None,
    expected_not_contains=None
):

    def add_assertion(name, field, expected, test_type):

        assertion = add_element(
            parent,
            "ResponseAssertion",
            {
                "guiclass": "AssertionGui",
                "testclass": "ResponseAssertion",
                "testname": name,
                "enabled": "true"
            }
        )

        collection = add_element(
            assertion,
            "collectionProp",
            {"name": "Asserion.test_strings"}
        )

        add_element(
            collection,
            "stringProp",
            {"name": "0"},
            expected
        )

        string_prop(
            assertion,
            "Assertion.test_field",
            field
        )

        int_prop(
            assertion,
            "Assertion.test_type",
            test_type
        )

        bool_prop(
            assertion,
            "Assertion.assume_success",
            False
        )

        bool_prop(
            assertion,
            "Assertion.scope.variable",
            False
        )

        string_prop(
            assertion,
            "Assertion.scope",
            "all"
        )

        create_hash_tree(parent)

    if expected_status:

        add_assertion(
            "Expected Status Assertion",
            "Assertion.response_code",
            expected_status,
            8
        )

    if expected_contains:

        add_assertion(
            "Expected Response Contains",
            "Assertion.response_data",
            expected_contains,
            2
        )

    if expected_not_contains:

        add_assertion(
            "Expected Response Must Not Contain",
            "Assertion.response_data",
            expected_not_contains,
            6
        )
# ==========================================
# HTTP REQUEST SAMPLER
# ==========================================


def create_http_sampler(parent, row, base_url):

    method = get_value(row, "Method", "GET").upper()
    raw_url = get_value(row, "URL")

    if not raw_url:
        raise ValueError(
            f"URL missing for {get_value(row, 'TestName')}"
        )

    if raw_url.startswith(("http://", "https://")):
        full_url = raw_url
    else:
        full_url = urljoin(
            base_url.rstrip("/") + "/",
            raw_url.lstrip("/")
        )

    parsed = urlparse(full_url)

    path = parsed.path or "/"

    # Query parameters
    query_params = parse_json_field(
        get_value(row, "QueryParams", "{}"),
        "QueryParams"
    )

    existing_params = dict(parse_qsl(parsed.query))
    existing_params.update(query_params)

    if existing_params:
        path += "?" + urlencode(existing_params)

    # Headers
    headers = parse_json_field(
        get_value(row, "Headers", "{}"),
        "Headers"
    )

    # Authentication
    auth = resolve_authentication(row)

    if auth:
        existing_key = next(
            (
                key for key in headers
                if key.lower() == auth[0].lower()
            ),
            None
        )

        if existing_key:
            headers[existing_key] = auth[1]
        else:
            headers[auth[0]] = auth[1]

    # Content type
    content_type = get_value(row, "ContentType")

    if content_type and not any(
        key.lower() == "content-type"
        for key in headers
    ):
        headers["Content-Type"] = content_type

    # Per-request think time using a TestAction pause
    think_time = get_value(row, "ThinkTime", "0")

    if think_time:

        delay = int(float(think_time))

        if delay > 0:

            pause = add_element(
                parent,
                "TestAction",
                {
                    "guiclass": "TestActionGui",
                    "testclass": "TestAction",
                    "testname": "Think Time",
                    "enabled": "true"
                }
            )

            int_prop(
                pause,
                "ActionProcessor.action",
                1
            )

            int_prop(
                pause,
                "ActionProcessor.target",
                0
            )

            string_prop(
                pause,
                "ActionProcessor.duration",
                str(delay)
            )

            create_hash_tree(parent)

    # HTTP Sampler
    sampler = add_element(
        parent,
        "HTTPSamplerProxy",
        {
            "guiclass": "HttpTestSampleGui",
            "testclass": "HTTPSamplerProxy",
            "testname": get_value(
                row, "TestName", "API Request"
            ),
            "enabled": "true"
        }
    )

    string_prop(
        sampler,
        "HTTPSampler.domain",
        parsed.hostname or ""
    )

    string_prop(
        sampler,
        "HTTPSampler.port",
        str(parsed.port or "")
    )

    string_prop(
        sampler,
        "HTTPSampler.protocol",
        parsed.scheme or "https"
    )

    string_prop(
        sampler,
        "HTTPSampler.path",
        path
    )

    string_prop(
        sampler,
        "HTTPSampler.method",
        method
    )

    string_prop(
        sampler,
        "HTTPSampler.contentEncoding",
        "UTF-8"
    )

    bool_prop(sampler, "HTTPSampler.follow_redirects", True)
    bool_prop(sampler, "HTTPSampler.auto_redirects", False)
    bool_prop(sampler, "HTTPSampler.use_keepalive", True)
    bool_prop(sampler, "HTTPSampler.DO_MULTIPART_POST", False)

    payload = get_value(row, "Payload")

    body_methods = ("POST", "PUT", "PATCH", "DELETE")

    bool_prop(
        sampler,
        "HTTPSampler.postBodyRaw",
        bool(payload and method in body_methods)
    )

    timeout = get_value(row, "Timeout", "30000")

    string_prop(
        sampler,
        "HTTPSampler.connect_timeout",
        timeout
    )

    string_prop(
        sampler,
        "HTTPSampler.response_timeout",
        timeout
    )

    # HTTP Arguments
    arguments = add_element(
        sampler,
        "elementProp",
        {
            "name": "HTTPsampler.Arguments",
            "elementType": "Arguments"
        }
    )

    collection = add_element(
        arguments,
        "collectionProp",
        {"name": "Arguments.arguments"}
    )

    if payload and method in body_methods:

        argument = add_element(
            collection,
            "elementProp",
            {
                "name": "",
                "elementType": "HTTPArgument"
            }
        )

        bool_prop(
            argument,
            "HTTPArgument.always_encode",
            False
        )

        string_prop(
            argument,
            "Argument.value",
            payload
        )

        string_prop(
            argument,
            "Argument.metadata",
            "="
        )

        bool_prop(
            argument,
            "HTTPArgument.use_equals",
            True
        )

    # Create sampler hash tree
    sampler_tree = create_hash_tree(parent)

    # Header Manager
    if headers:
        create_header_manager(
            sampler_tree,
            headers
        )
 # Assertions
    create_response_assertion(
        sampler_tree,
        get_value(row, "ExpectedStatus"),
        get_value(row, "ExpectedResponseContains"),
        get_value(row, "ExpectedResponseNotContains")
    )

    # JSON Extractor
    extract_variable = get_value(
        row, "ExtractVariable"
    )

    extract_json_path = get_value(
        row, "ExtractJSONPath"
    )

    if extract_variable and extract_json_path:

        extractor = add_element(
            sampler_tree,
            "JSONPostProcessor",
            {
                "guiclass": "JSONPostProcessorGui",
                "testclass": "JSONPostProcessor",
                "testname": f"Extract {extract_variable}",
                "enabled": "true"
            }
        )

        string_prop(
            extractor,
            "JSONPostProcessor.referenceNames",
            extract_variable
        )

        string_prop(
            extractor,
            "JSONPostProcessor.jsonPathExprs",
            extract_json_path
        )

        string_prop(
            extractor,
            "JSONPostProcessor.match_numbers",
            "1"
        )

        string_prop(
            extractor,
            "JSONPostProcessor.defaultValues",
            "NOT_FOUND"
        )

        create_hash_tree(sampler_tree)


    # Add JSON Extractor for token correlation

    extract_variable = get_value(
        row, "ExtractVariable"
    )

    extract_json_path = get_value(
        row, "ExtractJSONPath"
    )

    if extract_variable and extract_json_path:

        extractor = add_element(
            sampler_tree,
            "JSONPostProcessor",
            {
                "guiclass": "JSONPostProcessorGui",
                "testclass": "JSONPostProcessor",
                "testname": f"Extract {extract_variable}",
                "enabled": "true"
            }
        )

        string_prop(
            extractor,
            "JSONPostProcessor.referenceNames",
            extract_variable
        )

        string_prop(
            extractor,
            "JSONPostProcessor.jsonPathExprs",
            extract_json_path
        )

        string_prop(
            extractor,
            "JSONPostProcessor.match_numbers",
            "1"
        )

        string_prop(
            extractor,
            "JSONPostProcessor.defaultValues",
            "NOT_FOUND"
        )

        create_hash_tree(sampler_tree)
# ==========================================
# JMX GENERATOR
# ==========================================


def generate_jmx(api_df, load_df):
    """Rebuild the reference-style tree from editable columns and XML settings.
    XML columns preserve JMeter-specific settings not represented by ordinary cells.
    """
    if len(load_df) != 1:
        raise ValueError('Load_Configuration requires exactly one row')
    load = load_df.iloc[0]
    def v(row, key, default=''):
        value = row.get(key, default)
        return default if pd.isna(value) else str(value)
    def flag(row,key,default='TRUE'):
        x=v(row,key,default).strip().upper()
        if x not in ('TRUE','FALSE','YES','NO','1','0'): raise ValueError('Invalid boolean: '+key)
        return 'true' if x in ('TRUE','YES','1') else 'false'
    def setp(node,key,value,tag='stringProp',optional=False):
        p=node.find(f"*[@name='{key}']")
        if p is None:
            if optional and value=='': return
            p=ET.SubElement(node,tag,{'name':key})
        p.text=str(value) if value!='' else None
    def parse(row,key):
        return ET.fromstring(v(row,key))
    def pair(tree,node,children=None):
        tree.append(node);tree.append(children if children is not None else ET.Element('hashTree'))
    def setheaders(node, mapping):
        c=node.find("collectionProp[@name='HeaderManager.headers']")
        if c is None: c=ET.SubElement(node,'collectionProp',{'name':'HeaderManager.headers'})
        c.clear();c.set('name','HeaderManager.headers')
        for k,value in mapping.items():
            h=ET.SubElement(c,'elementProp',{'name':'','elementType':'Header'})
            setp(h,'Header.name',k);setp(h,'Header.value',value)
    root=ET.Element('jmeterTestPlan',json.loads(v(load,'RootAttributes')))
    rt=ET.SubElement(root,'hashTree');plan=parse(load,'PlanXML');plan.set('testname',v(load,'TestPlanName'));pt=ET.Element('hashTree');pair(rt,plan,pt)
    tg=parse(load,'ThreadGroupXML');tg.set('testname',v(load,'ThreadGroupName'));gt=ET.Element('hashTree');pair(pt,tg,gt)
    for col,key,tag,minimum in [('Threads','num_threads','intProp',1),('RampUpPeriod','ramp_time','intProp',0),('Duration','duration','longProp',0)]:
        n=int(v(load,col));
        if n<minimum: raise ValueError('Invalid '+col)
        setp(tg,'ThreadGroup.'+key,n,tag)
    for col,key in [('Scheduler','scheduler'),('SameUserOnNextIteration','same_user_on_next_iteration')]:setp(tg,'ThreadGroup.'+key,flag(load,col),'boolProp')
    if flag(load,'Scheduler')=='true' and int(v(load,'Duration'))<1: raise ValueError('Duration must be positive')
    setp(tg,'ThreadGroup.delay',v(load,'StartupDelay'),optional=True)
    setp(tg,'ThreadGroup.on_sample_error',v(load,'OnSampleError'))
    loops=int(v(load,'LoopCount'))
    if loops==0 or loops < -1: raise ValueError('Invalid LoopCount')
    setp(tg.find("elementProp[@name='ThreadGroup.main_controller']"),'LoopController.loops',loops)
    for key in ['CookieManager','CacheManager','GlobalHeaderManager','AuthorizationManager']:
        node=parse(load,key+'XML');node.set('enabled',flag(load,key+'Enabled'))
        if key=='GlobalHeaderManager':
            h=json.loads(v(load,'GlobalHeaders','{}'));mode=v(load,'BasicHeaderMode','USERNAME_PASSWORD').strip().upper()
            if mode=='BASE64':
                encoded=v(load,'BasicHeaderBase64').strip();encoded=encoded[6:] if encoded.lower().startswith('basic ') else encoded
                if not encoded: raise ValueError('BasicHeaderBase64 is required')
                h['Authorization']='Basic '+encoded
            elif mode=='USERNAME_PASSWORD':
                u,p=v(load,'BasicHeaderUsername'),v(load,'BasicHeaderPassword')
                if not u.strip() or not p.strip(): raise ValueError('Enter BasicHeaderUsername (client ID) and BasicHeaderPassword (client secret) in Load_Configuration')
                if ':' in u: raise ValueError('BasicHeaderUsername must not contain a colon')
                if '${' in u or '${' in p: raise ValueError('USERNAME_PASSWORD requires literal credentials, not JMeter variables')
                h={k:value for k,value in h.items() if k.lower()!='authorization'}
                h['Authorization']='Basic '+base64.b64encode((u+':'+p).encode('utf-8')).decode('ascii')
            elif mode=='PROPERTY': h['Authorization']='Basic ${__P(basic_base64,REPLACE_ME)}'
            elif mode!='NONE': raise ValueError('Unknown BasicHeaderMode')
            setheaders(node,h)
        if key=='AuthorizationManager':
            a=node.find('.//elementProp')
            for col,k in [('AuthorizationUsername','username'),('AuthorizationPassword','password'),('AuthorizationManagerURL','url')]:setp(a,'Authorization.'+k,v(load,col))
        pair(gt,node)
    for _,row in api_df.sort_values('Sequence',kind='stable').iterrows():
        if not v(row,'TestName'): continue
        a=parse(row,'SamplerXML');b=parse(row,'ChildrenXML');a.set('testname',v(row,'TestName'));a.set('enabled',flag(row,'Enable'))
        u=urlparse(v(row,'URL'));method=v(row,'Method').upper()
        if u.scheme not in ('http','https') or not u.hostname: raise ValueError('Invalid URL for '+v(row,'TestName'))
        if method not in ('GET','POST','PUT','PATCH','DELETE','HEAD','OPTIONS'): raise ValueError('Invalid method')
        for k,value in [('domain',u.netloc.split(':')[0]),('protocol',u.scheme),('path',u.path+('?' + u.query if '?' in v(row,'URL') else '')),('method',method)]:setp(a,'HTTPSampler.'+k,value)
        setp(a,'HTTPSampler.port',str(u.port or ''),optional=True)
        for col,k in [('FollowRedirects','follow_redirects'),('UseKeepAlive','use_keepalive')]:setp(a,'HTTPSampler.'+k,flag(row,col),'boolProp')
        raw=v(row,'BodyType').upper()=='RAW';setp(a,'HTTPSampler.postBodyRaw',str(raw).lower(),'boolProp')
        if raw:
            args=ET.Element('elementProp',{'name':'HTTPsampler.Arguments','elementType':'Arguments'});c=ET.SubElement(args,'collectionProp',{'name':'Arguments.arguments'});arg=ET.SubElement(c,'elementProp',{'name':'','elementType':'HTTPArgument'});setp(arg,'HTTPArgument.always_encode','false','boolProp');setp(arg,'Argument.value',v(row,'Payload'));setp(arg,'Argument.metadata','=')
        else: args=parse(row,'ArgumentsXML')
        a.append(args)
        h=b.find('HeaderManager');mapping=json.loads(v(row,'Headers','{}') or '{}')
        if mapping:
            if h is None:
                h=ET.Element('HeaderManager',{'guiclass':'HeaderPanel','testclass':'HeaderManager','testname':'HTTP Header Manager','enabled':'true'});pair(b,h)
            setheaders(h,mapping)
        elif h is not None:
            i=list(b).index(h);b.remove(b[i+1]);b.remove(h)
        ex=b.find('JSONPostProcessor');var=v(row,'ExtractVariable');path=v(row,'ExtractJSONPath')
        if bool(var)!=bool(path):raise ValueError('Extractor requires variable and JSONPath')
        if var:
            if ex is None:
                ex=ET.Element('JSONPostProcessor',{'guiclass':'JSONPostProcessorGui','testclass':'JSONPostProcessor','testname':'JSON Extractor','enabled':'true'});pair(b,ex)
            for col,k in [('ExtractVariable','referenceNames'),('ExtractJSONPath','jsonPathExprs'),('ExtractMatchNumber','match_numbers'),('ExtractDefaultValue','defaultValues')]:setp(ex,'JSONPostProcessor.'+k,v(row,col),optional=True)
        elif ex is not None:
            i=list(b).index(ex);b.remove(b[i+1]);b.remove(ex)
        pair(gt,a,b)
    for key in ['ViewResultsTree','SummaryReport']:
        node=parse(load,key+'XML');node.set('enabled',flag(load,key+'Enabled'));pair(gt,node)
    ET.indent(root,space='  ')
    return ET.ElementTree(root)


# -----------------------------
# API Endpoint
# -----------------------------

@app.post("/convert")
async def convert_excel(

    file: UploadFile = File(...),

    collectionName: str = Form(
        "Generated from Excel"
    )
):


    # Read Excel uploaded from React

    df = pd.read_excel(
        file.file
    )


    collection, errors = convert_excel_to_postman_df(

        df,

        collectionName
    )


    if errors:

        return {
            "success": False,
            "errors": errors
        }



    file_name = "collection.json"


    file_path = os.path.join(
        DOWNLOAD_FOLDER,
        file_name
    )


    with open(
        file_path,
        "w"
    ) as f:

        json.dump(
            collection,
            f,
            indent=4
        )



    return {

        "success": True,

        "message": "Postman collection generated",

        "downloadUrl":
        "http://localhost:7979/download/collection.json"
    }

@app.post("/postman-to-template")
async def postman_to_template(file: UploadFile = File(...)):

    collection = json.load(file.file)

    df = convert_postman_to_template(collection)

    output_path = os.path.join(
        DOWNLOAD_FOLDER,
        "Template.xlsx"
    )

    df.to_excel(output_path, index=False)

    return {
        "success": True,
        "message": "Template generated successfully",
        "downloadUrl": "http://localhost:7979/download/Template.xlsx"
    }

# -----------------------------
# Download Endpoint
# -----------------------------

@app.get("/download/collection.json")
def download_collection():

    return FileResponse(

        path="downloads/collection.json",

        filename="collection.json",

        media_type="application/json"
    )
@app.get("/download/Template.xlsx")
def download_template():

    return FileResponse(
        path="downloads/Template.xlsx",
        filename="Template.xlsx",
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


# -----------------------------
# Health Check
# -----------------------------

@app.get("/")
def home():

    return {
        "status": "API Template to Postman Converter Running"
    }


# ==========================================
# XLSX TO JMX API ENDPOINT
# ==========================================


@app.post("/xlsx-to-jmx")
async def xlsx_to_jmx(file: UploadFile = File(...)):

    try:

        sheets = pd.read_excel(
            file.file,
            sheet_name=None,
            engine="openpyxl"
        )

        normalized_sheets = {
            str(name).strip(): df
            for name, df in sheets.items()
        }

        required_sheets = [
            "API_Test_Cases",
            "Load_Configuration"
        ]

        missing_sheets = [
            name for name in required_sheets
            if name not in normalized_sheets
        ]

        if missing_sheets:
            return {
                "success": False,
                "errors": [
                    f"Missing sheets: {missing_sheets}",
                    f"Available sheets: {list(sheets.keys())}"
                ]
            }

        api_df = normalized_sheets["API_Test_Cases"]

        load_df = normalized_sheets["Load_Configuration"]

        # Generate JMX
        jmx_tree = generate_jmx(
            api_df,
            load_df
        )

        file_name = (
            f"JMeter_Test_{uuid.uuid4().hex[:8]}.jmx"
        )

        file_path = os.path.join(
            DOWNLOAD_FOLDER,
            file_name
        )

        jmx_tree.write(
            file_path,
            encoding="UTF-8",
            xml_declaration=True
        )

        return {
            "success": True,
            "message": "JMeter JMX generated successfully",
            "fileName": file_name,
            "downloadUrl": (
                f"http://localhost:7979/download-jmx/{file_name}"
            )
        }

    except Exception as exc:

        print("JMX Conversion Error:", str(exc))

        return {
            "success": False,
            "errors": [str(exc)]
        }

# ==========================================
# DOWNLOAD JMX
# ==========================================

@app.get("/download-jmx/{file_name}")
def download_jmx(file_name: str):

    if os.path.basename(file_name) != file_name:
        raise HTTPException(
            status_code=400,
            detail="Invalid filename"
        )

    file_path = os.path.join(
        DOWNLOAD_FOLDER,
        file_name
    )

    if not os.path.isfile(file_path):
        raise HTTPException(
            status_code=404,
            detail="JMX file not found"
        )

    return FileResponse(
        file_path,
        filename=file_name,
        media_type="application/xml"
    )




if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=7979)
