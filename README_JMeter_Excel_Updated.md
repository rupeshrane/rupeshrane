# JMeter Excel-to-JMX converter — workbook filling guide

**Compatible workbook:** `JMeter_Excel_Template_Option1.xlsx`  
**Backend:** `final_converter_option1.py`  
**Target:** Apache JMeter 5.6.3 reference-style test plan

## 1. Before filling the workbook

Make a copy of the supplied template. Keep the two sheet names and all column headings unchanged. `API_Test_Cases` contains one row per HTTP request; `Load_Configuration` must contain exactly one configuration row below its headings. Use TRUE or FALSE for switches. Format credentials, headers, payloads and URLs as text. Do not enter real credentials into shared copies of the workbook.

All examples below are synthetic. No API execution is needed to convert a workbook.

## 2. Sheet: API_Test_Cases

| Column | Requirement | What to enter | Example |
|---|---|---|---|
| Sequence | Required | Numeric execution order; use unique integers | 1, 2, 3 |
| Enable | Fill | TRUE to run; FALSE to retain but disable | TRUE |
| TestName | Required | Request display name; blank names are skipped | Get access token |
| Method | Required | GET, POST, PUT, PATCH, DELETE, HEAD or OPTIONS | GET |
| URL | Required | Full HTTP or HTTPS URL, including any query string | https://api.example.invalid/items?limit=10 |
| Headers | Fill | JSON object with header names and string values; use `{}` for no local headers | `{"Accept":"application/json"}` |
| BodyType | Fill | RAW for a raw body; PARAMETERS for parameter-based requests or requests without a body | RAW |
| Payload | Conditional | Exact raw request body when BodyType is RAW; otherwise leave blank | `{"status":"draft"}` |
| ArgumentsXML | Required for non-RAW | Existing JMeter HTTP argument XML; retain or edit with JMeter knowledge | Copy matching template cell |
| ExtractVariable | Conditional | Name of variable to extract; blank for no extractor | access_token |
| ExtractJSONPath | Conditional | JSONPath; required when ExtractVariable is filled | $.access_token |
| ExtractMatchNumber | Optional | 1 for first match, 0 for random, -1 for all; blank preserves an empty setting | 1 |
| ExtractDefaultValue | Optional | Fallback if no match | NOT_FOUND |
| FollowRedirects | Fill | Whether to follow HTTP redirects | TRUE |
| UseKeepAlive | Fill | Whether to reuse HTTP connections | TRUE |
| SamplerXML | Required — preserve | Existing sampler XML skeleton | Copy matching template cell |
| ChildrenXML | Required — preserve | Existing sampler child hashTree XML | Copy matching template cell |

### Example request rows (readable fields only)

| Sequence | Enable | TestName | Method | URL | BodyType | Payload |
|---|---|---|---|---|---|---|
| 1 | TRUE | Get access token | GET | https://auth.example.invalid/oauth/token | PARAMETERS | |
| 2 | TRUE | Get items | GET | https://api.example.invalid/items | PARAMETERS | |
| 3 | FALSE | Update item | POST | https://api.example.invalid/items/123 | RAW | `{"status":"draft"}` |

For row 1, keep the token request's ArgumentsXML containing `grant_type=client_credentials`, set Headers to `{}`, ExtractVariable to `access_token`, ExtractJSONPath to `$.access_token`, and optionally set match number to 1 and default to NOT_FOUND. The global Basic header is inherited when enabled. The GET token method follows the reference template; other OAuth providers may require POST and form encoding.

For rows 2 and 3, use Headers such as:

```json
{"Authorization":"Bearer ${access_token}","Accept":"application/json","Content-Type":"application/json"}
```

Leave extraction columns blank unless a response value needs to be extracted. A blank local header object does not disable inherited global headers. For a new row, copy an appropriate existing row (token, GET or RAW), then edit the readable fields. Do not copy a token argument XML into an unrelated GET request. For a request without parameters, the ArgumentsXML should be an empty Arguments element, for example:

```xml
<elementProp name="HTTPsampler.Arguments" elementType="Arguments"><collectionProp name="Arguments.arguments"/></elementProp>
```

## 3. Sheet: Load_Configuration

| Column | Requirement | What to enter / meaning | Example |
|---|---|---|---|
| TestPlanName | Fill | JMeter test plan display name | Demo Test Plan |
| ThreadGroupName | Fill | Thread group display name | Demo Users |
| Threads | Required | Positive whole number of virtual users | 1 |
| RampUpPeriod | Required | Whole seconds, zero or greater | 1 |
| LoopCount | Required | Positive whole number or -1 for indefinite looping | 1 |
| Scheduler | Fill | TRUE to enable duration scheduling | FALSE |
| Duration | Required | Whole seconds, zero or greater; positive when Scheduler is TRUE | 0 |
| StartupDelay | Optional | Delay in seconds before starting | 0 |
| SameUserOnNextIteration | Fill | Retain same-user behavior between iterations | TRUE |
| OnSampleError | Fill | JMeter action on failure: continue, startnextloop, stopthread, stoptest, stoptestnow | continue |
| GlobalHeaders | Fill | JSON object of shared headers; Basic Authorization is generated automatically | `{}` |
| BasicHeaderMode | Required for Option 1 | Keep USERNAME_PASSWORD | USERNAME_PASSWORD |
| BasicHeaderBase64 | Leave blank | Not used in Option 1 | |
| BasicHeaderUsername | Required for Option 1 | Literal client ID; no colon or JMeter variable | dummy-client |
| BasicHeaderPassword | Required for Option 1 | Literal client secret; no JMeter variable | dummy-secret |
| AuthorizationUsername | Conditional | Separate HTTP Authorization Manager username, if needed | dummy-user |
| AuthorizationPassword | Conditional | Separate HTTP Authorization Manager password, if needed | dummy-password |
| AuthorizationManagerURL | Conditional | URL scope for separate HTTP Authorization Manager | https://api.example.invalid |
| PlanXML | Required — preserve | Original TestPlan XML skeleton | Keep unchanged |
| ThreadGroupXML | Required — preserve | Original ThreadGroup XML skeleton | Keep unchanged |
| RootAttributes | Required — preserve | JSON object of JMeter root attributes | Keep unchanged |
| CookieManagerEnabled | Fill | Enable HTTP Cookie Manager | TRUE |
| CookieManagerXML | Required — preserve | Cookie Manager configuration | Keep unchanged |
| CacheManagerEnabled | Fill | Enable HTTP Cache Manager | TRUE |
| CacheManagerXML | Required — preserve | Cache Manager configuration | Keep unchanged |
| GlobalHeaderManagerEnabled | Fill | Enable shared HTTP Header Manager; TRUE for Option 1 | TRUE |
| GlobalHeaderManagerXML | Required — preserve | Global Header Manager XML skeleton | Keep unchanged |
| AuthorizationManagerEnabled | Fill | Enable separate HTTP Authorization Manager only if required | FALSE |
| AuthorizationManagerXML | Required — preserve | Authorization Manager XML skeleton | Keep unchanged |
| ViewResultsTreeEnabled | Fill | Enable debugging listener; disable for load testing | TRUE |
| ViewResultsTreeXML | Required — preserve | Listener configuration | Keep unchanged |
| SummaryReportEnabled | Fill | Enable Summary Report listener | TRUE |
| SummaryReportXML | Required — preserve | Listener configuration | Keep unchanged |

The XML cells are parsed even when their corresponding components are disabled. Do not delete them. Cookie clearing, cache behavior and other settings not exposed as ordinary columns are stored in these XML cells. The Authorization Manager is separate from the Basic header; do not assume it needs the same credentials.

## 4. TRUE and FALSE — complete configuration guide

TRUE and FALSE are switches, not formulas. Enter TRUE to enable a feature and FALSE to disable it. The converter also accepts YES/NO and 1/0, but TRUE/FALSE is recommended for consistency. Do not leave switches blank: the current converter defaults missing values to TRUE.

### 4.1 API_Test_Cases switches

| Column | TRUE | FALSE | When to use |
|---|---|---|---|
| Enable | JMeter can execute the request | Request remains in JMX but is skipped | Disable unused or write requests during initial inspection |
| FollowRedirects | Follow HTTP redirects | Disable JMeter's Follow Redirects option | Usually TRUE; check inherited automatic redirect settings in SamplerXML if redirects must be disabled entirely |
| UseKeepAlive | Allow HTTP connection reuse | Disable keep-alive for the sampler | Usually TRUE for realistic persistent connections; FALSE for deliberate connection testing |

Example: enable the token and read-only requests, and disable the write request until authorized. Disabled rows still need valid URLs, methods, JSON and XML because the converter processes them.

| Sequence | TestName | Enable | Result |
|---|---|---|---|
| 1 | Get access token | TRUE | Eligible to run |
| 2 | Get items | TRUE | Eligible to run |
| 3 | Update item | FALSE | Skipped at runtime |

### 4.2 Load_Configuration switches

| Column | TRUE | FALSE | When to use |
|---|---|---|---|
| Scheduler | Enable time-based scheduling | Disable duration scheduling | TRUE for timed tests; FALSE for fixed-loop tests |
| SameUserOnNextIteration | Treat iterations as the same simulated user | Treat iterations as new simulated users | Choose based on session model; cookie/cache settings also affect retained state |
| CookieManagerEnabled | Enable cookie storage and handling | Disable this manager | TRUE for cookie-based sessions |
| CacheManagerEnabled | Simulate HTTP caching | Disable this manager | TRUE for browser-like caching; FALSE when deliberately measuring uncached requests |
| GlobalHeaderManagerEnabled | Enable shared headers, including generated Basic authorization | Disable shared header manager | TRUE is required for the Option 1 global Basic header to take effect |
| AuthorizationManagerEnabled | Enable separate HTTP Authorization Manager | Disable this manager | FALSE unless the target requires separate manager-based authentication |
| ViewResultsTreeEnabled | Enable detailed sample inspection | Disable this listener | TRUE for small debugging runs; FALSE for load tests to reduce overhead |
| SummaryReportEnabled | Enable aggregate summary listener | Disable this listener | TRUE for small GUI runs; consider FALSE for non-GUI load tests with JTL output |

Scheduler TRUE does not automatically change LoopCount. JMeter can stop when the configured loop count is exhausted or when the scheduled duration ends. Use LoopCount = -1 for a duration-driven test and a positive Duration. Avoid LoopCount = -1 with Scheduler FALSE unless an intentionally indefinite test is required.

### 4.3 Settings inside XML — not separate Excel columns

| Setting | Stored in | TRUE | FALSE |
|---|---|---|---|
| Cookie clearing (`CookieManager.clearEachIteration`) | CookieManagerXML | Clear managed cookies at the start of each iteration | Do not explicitly clear cookies at each iteration |
| Cache clearing (`clearEachIteration`) | CacheManagerXML | Clear cache at each iteration | Do not explicitly clear cache at each iteration |
| Cache expiration (`useExpires`) | CacheManagerXML | Use HTTP expiration/freshness information | Do not use expiration-based freshness handling |

Thread-group-controlled behavior can affect these settings. Disabling cache expiration does not disable the Cache Manager itself. These XML settings are preserved by the converter; adding new Excel columns with these names will not change them. Prefer editing these advanced options in JMeter or updating the corresponding XML with care.

### 4.4 Suggested test profiles

These are illustrative starting points, not production load targets. Use only an authorized test environment. No real API calls are needed to generate or inspect JMX.

| Field | Functional smoke test | Small timed performance test |
|---|---|---|
| Threads | 1 | 10 |
| RampUpPeriod | 1 | 10 |
| LoopCount | 1 | -1 |
| Scheduler | FALSE | TRUE |
| Duration | 0 | 60 |
| StartupDelay | 0 | 0 |
| SameUserOnNextIteration | TRUE | TRUE (if modeling returning users) |
| OnSampleError | stopthread | continue (if appropriate) |
| FollowRedirects | TRUE | TRUE |
| UseKeepAlive | TRUE | TRUE |
| CookieManagerEnabled | TRUE if needed | Match real user behavior |
| CacheManagerEnabled | FALSE for uncached debugging | Match real user behavior |
| GlobalHeaderManagerEnabled | TRUE for Option 1 | TRUE for Option 1 |
| AuthorizationManagerEnabled | FALSE unless required | FALSE unless required |
| ViewResultsTreeEnabled | TRUE | FALSE |
| SummaryReportEnabled | TRUE | FALSE if collecting JTL results |

Ramp-up should normally be shorter than duration if all configured users are expected to start. For performance tests, use JMeter non-GUI mode and collect a JTL results file; inspect results after execution. Do not run a load test simply to verify conversion.

### 4.5 Authentication switch interactions

- Option 1 requires BasicHeaderMode = USERNAME_PASSWORD and both literal credential fields populated, even if GlobalHeaderManagerEnabled is FALSE: the backend validates credentials before writing the disabled manager.
- GlobalHeaderManagerEnabled = FALSE prevents the generated shared Basic header from taking effect at runtime. It does not prevent credentials from being written into the JMX.
- AuthorizationManagerEnabled is independent of GlobalHeaderManagerEnabled. Turning off the separate Authorization Manager does not turn off the generated Basic header.
- If no automatic Basic authentication is required, the backend also supports BasicHeaderMode = NONE. Remove any unwanted Authorization entry from GlobalHeaders; NONE does not remove an existing entry.
- If the token request is disabled, downstream Bearer requests will not obtain a fresh token from it. Keep the token request enabled and before dependent requests when using token extraction.

## 5. Option 1 — automatic Basic authorization

Enter USERNAME_PASSWORD in BasicHeaderMode, your client ID in BasicHeaderUsername and your client secret in BasicHeaderPassword. Leave BasicHeaderBase64 blank and keep GlobalHeaderManagerEnabled TRUE.

The backend joins the two values with a colon, encodes the UTF-8 bytes using Base64, removes existing case-insensitive Authorization keys from GlobalHeaders and adds the Basic header. With dummy values `client_id` and `client_secret`, the output is:

```text
Authorization: Basic Y2xpZW50X2lkOmNsaWVudF9zZWNyZXQ=
```

The token request inherits this header. Subsequent API requests should explicitly set `Authorization: Bearer ${access_token}` in their own Headers JSON. The JSON Extractor captures the access token from the response at runtime; conversion itself does not obtain a token.

**Security:** Base64 is reversible, not encryption. Both filled Excel and generated JMX may contain secrets. Keep them local and access-controlled. The Basic header is global in this backend; requests without a local override may inherit it, including requests to other hosts. Review all destinations and header overrides before execution. Prefer scoping Basic authentication to the token request in a future backend revision.

## 6. Convert and inspect

1. Install dependencies: `pip install fastapi uvicorn pandas openpyxl python-multipart`.
2. Start the backend: `uvicorn final_converter_option1:app --host 127.0.0.1 --port 7979`.
3. In the React application, choose Excel-to-JMX, upload the filled workbook and download the generated file. The endpoint is POST `/xlsx-to-jmx` with multipart field `file`.
4. Open the JMX using File > Open in Apache JMeter. Inspect the thread group, request order, enabled states, headers, parameters, body and extractor before running.
5. For a permitted smoke test, use one thread and one loop, and disable write requests unless explicitly intended. For offline inspection, do not press Start. Example `.invalid` domains are intentionally nonfunctional.

### Pre-conversion checklist

- [ ] Both sheet names and all original column headings are unchanged.
- [ ] Load_Configuration contains exactly one data row.
- [ ] Sequence values are numeric and unique; every named request has a valid URL and method.
- [ ] TRUE/FALSE switches are explicitly populated, including disabled requests.
- [ ] Headers and GlobalHeaders contain valid JSON objects; XML skeleton cells are retained.
- [ ] BodyType and Payload/ArgumentsXML match the intended request.
- [ ] ExtractVariable and ExtractJSONPath are both populated or both blank.
- [ ] Token request precedes dependent requests; local Bearer headers override global Basic where required.
- [ ] Option 1 credentials are entered locally as text, never in a shared sample.
- [ ] Thread count, loop count, duration and listeners match the intended test profile.
- [ ] Review generated JMX without starting JMeter; verify every destination and authorization scope before any authorized execution.

## 7. Troubleshooting and current limitations

| Problem | What to check |
|---|---|
| Missing sheets | Exact sheet names and header row |
| Missing credentials | Fill both BasicHeaderUsername and BasicHeaderPassword |
| Invalid boolean | Use TRUE or FALSE |
| Invalid URL | Use a complete http:// or https:// URL |
| Invalid method | Use one of the seven supported HTTP methods |
| JSON parsing error | Use valid JSON objects with double quotes in Headers and GlobalHeaders |
| XML parsing error | Restore the matching XML cells from the template |
| Extractor requires variable and JSONPath | Fill both extraction fields or clear both |
| Token missing | Inspect token request authentication and JSONPath in an authorized test environment |
| Load stops before all users start | Check scheduler duration against ramp-up time |

This is a reference-style template, not a blank universal request builder. The current generate_jmx function relies on XML skeleton columns; it does not expose separate editable query-parameter, multipart, assertion, timeout or think-time columns. Non-RAW bodies are driven by ArgumentsXML. Empty Headers removes the local Header Manager; empty extraction fields remove the local JSON Extractor. The backend does not validate every possible JMeter setting. Keep the template XML consistent when adding rows. No live API, credential or JMeter execution was used to prepare this guide.

## 8. Additional implementation notes

The converter accepts any BodyType other than RAW as the XML-argument path; use PARAMETERS explicitly to avoid ambiguity. It does not automatically enforce unique sequence numbers or validate all error-action values. Missing Boolean cells default to TRUE. A disabled component still needs its XML skeleton. The README update is documentation only; the workbook and Python backend were not changed. No unit tests or live requests were run for this documentation revision.
