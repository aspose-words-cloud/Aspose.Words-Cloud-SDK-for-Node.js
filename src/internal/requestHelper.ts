/*
 * --------------------------------------------------------------------------------
 * <copyright company="Aspose" file="requestHelper.ts">
 *   Copyright (c) 2026 Aspose.Words for Cloud
 * </copyright>
 * <summary>
 *   Permission is hereby granted, free of charge, to any person obtaining a copy
 *  of this software and associated documentation files (the "Software"), to deal
 *  in the Software without restriction, including without limitation the rights
 *  to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
 *  copies of the Software, and to permit persons to whom the Software is
 *  furnished to do so, subject to the following conditions:
 * 
 *  The above copyright notice and this permission notice shall be included in all
 *  copies or substantial portions of the Software.
 * 
 *  THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
 *  IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
 *  FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
 *  AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
 *  LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
 *  OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
 *  SOFTWARE.
 * </summary>
 * --------------------------------------------------------------------------------
 */

import * as FormData from "form-data";
import * as http from "http";
import * as https from "https";
import { HttpsProxyAgent } from "https-proxy-agent";
import * as path from "path";
import { getProxyForUrl } from "proxy-from-env";
import * as querystring from "querystring";
import { randomUUID } from "crypto";
import { Readable } from "stream";
import { Configuration } from "./configuration";
import { ObjectSerializer } from "./objectSerializer";
import { Encryptor } from "../api";

/**
 * Get boundary for IncomingHttpHeaders
 */
export function getBoundary(headers: http.IncomingHttpHeaders): string {
    return parseContentType(headers["content-type"]);
}

/**
 * Get boundary for headers dictionary
 */
export function getPartBoundary(headers: {[key: string]: string}): string {
    return parseContentType(headers['content-type']);
}

/**
 * Get boundary value from content-type header
 */
function parseContentType(contentType: string) : string {
    if (!contentType) {
        throw new Error("Failed to parse content-type header.");
    }

    const boundaryPart = contentType
        .split(";")
        .map((part) => part.trim())
        .find((part) => part.toLowerCase().startsWith("boundary="));

    if (!boundaryPart) {
        throw new Error("Failed to parse content-type header.");
    }

    const boundary = boundaryPart.substring("boundary=".length).trim();
    if (boundary.length >= 2 && boundary.startsWith("\"") && boundary.endsWith("\"")) {
        return boundary.slice(1, -1);
    }

    return boundary;
}

/**
 * HTTP request options used by the SDK.
 */
export interface RequestOptions {
    /**
     * HTTP method.
     */
    method: string;

    /**
     * Request URL.
     */
    uri: string;

    /**
     * Query string parameters.
     */
    qs?: { [key: string]: any };

    /**
     * Request headers.
     */
    headers?: { [key: string]: any };

    /**
     * Raw request body.
     */
    body?: any;

    /**
     * URL-encoded form fields.
     */
    form?: { [key: string]: any };

    /**
     * multipart/form-data fields; a value is a field value or { value, options }.
     */
    formData?: { [key: string]: any };

    /**
     * Multipart body parts; each part is a set of part headers plus a body.
     */
    multipart?: Array<{ [key: string]: any }>;

    /**
     * Serialize the body as JSON and parse the response body as JSON.
     */
    json?: boolean;

    /**
     * Kept for compatibility; response bodies are always returned as Buffer unless json is set.
     */
    encoding?: null;

    /**
     * Request timeout in milliseconds.
     */
    timeout?: number;
}

/**
 * HTTP response with the buffered response body.
 */
export interface IncomingMessageWithBody extends http.IncomingMessage {
    /**
     * Response body: Buffer, or a parsed object when the request was sent with json set.
     */
    body: any;
}

/**
 * Invoke api method
 * @param requestOptions request parameters
 * @param confguration api configuration
 * @param notApplyAuthToRequest if setted to true, auth is not applied to request
 */
export async function invokeApiMethod(requestOptions: RequestOptions, confguration: Configuration, notApplyAuthToRequest?: boolean): Promise<IncomingMessageWithBody> {
    try {
        return await invokeApiMethodInternal(requestOptions, confguration, notApplyAuthToRequest);
    } catch (e) {
        if (e instanceof NeedRepeatException) {
            try {
                return await invokeApiMethodInternal(requestOptions, confguration, notApplyAuthToRequest);
            }
            catch(re) {
                if (re instanceof NeedRepeatException) {
                    throw new Error("Authorization failed")
                }

                throw re
            }
        }

        throw e;
    }
}

/**
 * Add parameter to query
 * @param url url
 * @param queryParameters queryParameters
 * @param parameterName parameterName
 * @param parameterValue parameterValue
 * @param data encryptor
 */
export async function addQueryParameterToUrl(url, queryParameters, parameterName, parameterValue, encryptor: Encryptor) : Promise<string> {
    if (parameterValue !== undefined) {
        if (parameterName === "password")
        {
            parameterName = "encryptedPassword";
            parameterValue = await encryptor.encrypt(parameterValue);
        }

        if (url.indexOf("{" + parameterName + "}") >= 0) {
            url = url.replace("{" + parameterName + "}", String(parameterValue));
        } else {
            queryParameters[parameterName] = String(parameterValue);
        }
    } else {
        url = url.replace("/{" + parameterName + "}", "");
    }

    return Promise.resolve(url);
}

/**
 * Invoke api method
 * @param requestOptions request parameters
 * @param confguration api configuration
 * @param notApplyAuthToRequest if setted to true, auth is not applied to request
 */
async function invokeApiMethodInternal(requestOptions: RequestOptions, confguration: Configuration, notApplyAuthToRequest?: boolean): Promise<IncomingMessageWithBody> {
    if (!requestOptions.headers) {
        requestOptions.headers = {};
    }

    requestOptions.timeout = 1000 * confguration.timeout;

    requestOptions.headers["x-aspose-client"] = "nodejs sdk";
    requestOptions.headers["x-aspose-client-version"] = "26.12";
    requestOptions.encoding = null;

    requestOptions.uri = encodeURI(requestOptions.uri.toString());

    const auth = confguration.authentication;
    if (!notApplyAuthToRequest) {
        try {
            await auth.applyToRequest(requestOptions, confguration);
        } catch (error) {
            throw new Error("Authorization failed")
        }
    }

    const response = await sendRequest(requestOptions, confguration.debugMode);
    if (response.statusCode >= 200 && response.statusCode <= 299) {
        return response;
    }

    if (response.statusCode === 401 && !notApplyAuthToRequest) {
        try {
            await auth.handle401response(confguration);
        } catch (error) {
            throw { message: "Error while getting token: " + error };
        }

        throw new NeedRepeatException();
    }

    let data;
    try {
        let bodyContent = response.body;
        if (bodyContent instanceof Buffer) {
            bodyContent = JSON.parse(bodyContent.toString("utf8"));
        }

        data = ObjectSerializer.deserialize(bodyContent, "WordsApiErrorResponse");
    } catch (error) {
        throw { message: "Error while parse server error: " + error };
    }

    throw { response, body: data };
}

/**
 * Proxy agents created for proxy URLs taken from the environment.
 */
const proxyAgents: { [proxyUrl: string]: http.Agent } = {};

/**
 * Get the agent for the proxy configured for the URL in HTTPS_PROXY, HTTP_PROXY and NO_PROXY.
 * @param url request URL
 */
function getProxyAgent(url: string): http.Agent {
    const proxyUrl = getProxyForUrl(url);
    if (!proxyUrl) {
        return undefined;
    }

    if (!proxyAgents[proxyUrl]) {
        proxyAgents[proxyUrl] = new HttpsProxyAgent(proxyUrl);
    }

    return proxyAgents[proxyUrl];
}

/**
 * Check whether a value is a readable stream.
 */
function isReadableStream(value: any): boolean {
    return value instanceof Readable || (value != null && typeof value.pipe === "function" && typeof value[Symbol.asyncIterator] === "function");
}

/**
 * Read a stream to the end.
 */
async function readStream(stream: Readable): Promise<Buffer> {
    const chunks = [];
    for await (const chunk of stream) {
        chunks.push(typeof chunk === "number" ? Buffer.from([chunk]) : Buffer.from(chunk));
    }

    return Buffer.concat(chunks);
}

/**
 * Convert a body value to a Buffer.
 */
async function toBuffer(value: any): Promise<Buffer> {
    if (value === undefined || value === null) {
        return Buffer.alloc(0);
    }

    if (Buffer.isBuffer(value)) {
        return value;
    }

    if (value instanceof Uint8Array) {
        return Buffer.from(value);
    }

    if (isReadableStream(value)) {
        return readStream(value);
    }

    return Buffer.from(String(value));
}

/**
 * Find the name of a header in a headers dictionary, ignoring case.
 */
function findHeaderName(headers: { [key: string]: any }, name: string): string {
    return Object.keys(headers).find((key) => key.toLowerCase() === name.toLowerCase());
}

/**
 * Set a header, replacing a header with the same name in any case.
 */
function setHeader(headers: { [key: string]: any }, name: string, value: any) {
    const existingName = findHeaderName(headers, name);
    if (existingName !== undefined) {
        delete headers[existingName];
    }

    headers[name] = value;
}

/**
 * Build a multipart body from parts that hold part headers and a body.
 */
async function buildMultipartBody(parts: Array<{ [key: string]: any }>, headers: { [key: string]: any }): Promise<Buffer> {
    let boundary: string = randomUUID();
    const contentTypeName = findHeaderName(headers, "content-type");
    const contentType = contentTypeName !== undefined ? String(headers[contentTypeName]) : "";
    if (contentType.indexOf("multipart") === -1) {
        setHeader(headers, "Content-Type", "multipart/related; boundary=" + boundary);
    } else if (contentType.indexOf("boundary") !== -1) {
        boundary = contentType.replace(/.*boundary=([^\s;]+).*/, "$1");
    } else {
        setHeader(headers, "Content-Type", contentType + "; boundary=" + boundary);
    }

    const chunks = [];
    for (const part of parts) {
        let preamble = "--" + boundary + "\r\n";
        for (const key of Object.keys(part)) {
            if (key !== "body") {
                preamble += key + ": " + part[key] + "\r\n";
            }
        }

        preamble += "\r\n";
        chunks.push(Buffer.from(preamble), await toBuffer(part.body), Buffer.from("\r\n"));
    }

    chunks.push(Buffer.from("--" + boundary + "--"));
    return Buffer.concat(chunks);
}

/**
 * Build a multipart/form-data body.
 */
async function buildFormDataBody(formData: { [key: string]: any }, headers: { [key: string]: any }): Promise<Buffer> {
    const form = new FormData();
    const appendValue = async (key: string, value: any) => {
        if (value != null && Object.prototype.hasOwnProperty.call(value, "value") && Object.prototype.hasOwnProperty.call(value, "options")) {
            const fieldValue = isReadableStream(value.value) ? await readStream(value.value) : value.value;
            form.append(key, fieldValue, value.options);
        } else if (isReadableStream(value)) {
            const filename = value.path ? path.basename(String(value.path)) : key;
            form.append(key, await readStream(value), { filename });
        } else {
            form.append(key, value);
        }
    };

    for (const key of Object.keys(formData)) {
        const value = formData[key];
        if (value instanceof Array) {
            for (const element of value) {
                await appendValue(key, element);
            }
        } else {
            await appendValue(key, value);
        }
    }

    setHeader(headers, "Content-Type", form.getHeaders()["content-type"]);
    return form.getBuffer();
}

/**
 * Build the request body and set the content headers for it.
 */
async function buildRequestBody(requestOptions: RequestOptions, headers: { [key: string]: any }): Promise<Buffer> {
    if (requestOptions.multipart) {
        return buildMultipartBody(requestOptions.multipart, headers);
    }

    if (requestOptions.formData) {
        return buildFormDataBody(requestOptions.formData, headers);
    }

    if (requestOptions.form) {
        setHeader(headers, "Content-Type", "application/x-www-form-urlencoded");
        return Buffer.from(querystring.stringify(requestOptions.form));
    }

    if (requestOptions.body === undefined || requestOptions.body === null) {
        return null;
    }

    if (requestOptions.json && !Buffer.isBuffer(requestOptions.body) && !isReadableStream(requestOptions.body) && typeof requestOptions.body === "object") {
        if (findHeaderName(headers, "content-type") === undefined) {
            setHeader(headers, "Content-Type", "application/json");
        }

        return Buffer.from(JSON.stringify(requestOptions.body));
    }

    return toBuffer(requestOptions.body);
}

/**
 * Check whether a content type holds text that can be written to the debug log.
 */
function isTextContent(contentType: any): boolean {
    const value = String(contentType || "").toLowerCase();
    return value.indexOf("json") !== -1 || value.indexOf("text/") !== -1 || value.indexOf("x-www-form-urlencoded") !== -1;
}

/**
 * Write a request or a response to the console in debug mode.
 */
function writeDebugLog(type: string, data: any) {
    const toLog = {};
    toLog[type] = data;
    console.log(JSON.stringify(toLog, undefined, 2));
}

/**
 * Get the text of a body for the debug log.
 */
function getDebugBody(body: Buffer, contentType: any): string {
    if (body === null || body.length === 0) {
        return undefined;
    }

    return isTextContent(contentType) ? body.toString("utf8") : "<" + body.length + " bytes>";
}

/**
 * Send an HTTP request and read the whole response body.
 * @param requestOptions request parameters
 * @param debugMode write requests and responses to the console
 */
async function sendRequest(requestOptions: RequestOptions, debugMode: boolean): Promise<IncomingMessageWithBody> {
    const headers = Object.assign({}, requestOptions.headers);
    const body = await buildRequestBody(requestOptions, headers);
    if (requestOptions.json && findHeaderName(headers, "accept") === undefined) {
        setHeader(headers, "Accept", "application/json");
    }

    if (body !== null) {
        setHeader(headers, "Content-Length", body.length);
    }

    let uri = requestOptions.uri.toString();
    const query = requestOptions.qs ? querystring.stringify(requestOptions.qs) : "";
    if (query) {
        uri += (uri.indexOf("?") === -1 ? "?" : "&") + query;
    }

    const url = new URL(uri);
    const transport = url.protocol === "http:" ? http : https;
    const method = (requestOptions.method || "GET").toUpperCase();

    if (debugMode) {
        writeDebugLog("request", {
            uri,
            method,
            headers,
            body: getDebugBody(body, headers[findHeaderName(headers, "content-type")]),
        });
    }

    const response = await new Promise<IncomingMessageWithBody>((resolve, reject) => {
        const httpRequest = transport.request(url, { method, headers, agent: getProxyAgent(uri) }, (incomingMessage) => {
            const chunks = [];
            incomingMessage.on("data", (chunk) => chunks.push(chunk));
            incomingMessage.on("error", reject);
            incomingMessage.on("end", () => {
                const result = incomingMessage as IncomingMessageWithBody;
                result.body = Buffer.concat(chunks);
                resolve(result);
            });
        });

        if (requestOptions.timeout) {
            httpRequest.setTimeout(requestOptions.timeout, () => {
                const error: any = new Error("ETIMEDOUT");
                error.code = "ETIMEDOUT";
                httpRequest.destroy(error);
            });
        }

        httpRequest.on("error", reject);
        httpRequest.end(body === null ? undefined : body);
    });

    if (debugMode) {
        writeDebugLog("response", {
            uri,
            statusCode: response.statusCode,
            headers: response.headers,
            body: getDebugBody(response.body, response.headers["content-type"]),
        });
    }

    if (requestOptions.json && response.body.length > 0) {
        const text = response.body.toString("utf8");
        try {
            response.body = JSON.parse(text);
        } catch (error) {
            response.body = text;
        }
    }

    return response;
}

/**
 * Parse multipart response body for given boundary
 */
export function parseMultipart(body: Buffer, boundary: string): any {
    const allParts = [];

    let partHeaders = [];
    let buffer = [];

    const UNKNOWN = 0;
    const PART_HEADERS = 1;
    const CONTENT = 4;
    const PART_END = 5;

    let state = UNKNOWN; 
	let lastline = '';

	for (let i = 0; i < body.length; i++) {
		const oneByte = body[i];
		const prevByte = i > 0 ? body[i-1] : null;
		const newLineDetected = ((oneByte === 0x0a) && (prevByte === 0x0d)) ? true : false;
		const newLineChar = ((oneByte === 0x0a) || (oneByte === 0x0d)) ? true : false;

		if(!newLineChar)
			lastline += String.fromCharCode(oneByte);

		if((UNKNOWN === state) && newLineDetected){
			if(("--"+boundary) === lastline){
				state = PART_HEADERS;
                lastline = '';
			};
		} else
        if((PART_HEADERS === state) && newLineDetected){
            if (lastline !== '') {
                partHeaders.push(lastline);
            }
            else {
                state = CONTENT;
            }
            lastline = '';
        } else  
		if(CONTENT === state){
			if(lastline.length > (boundary.length+4)) lastline='';
			if(((("--" + boundary) === lastline))){              
                const part = { 
                    headers: partHeaders.reduce((headers, header) => {
                        if (header.indexOf(':') !== -1) {
                            const [ key, value ] = header.split(/:\s+/)
                            headers[key.toLowerCase()] = value
                        }
                        return headers
                        }, {}),
                    body: Buffer.from(buffer.slice(0,buffer.length - lastline.length - 1))
                };

				allParts.push(part);

				buffer = []; lastline = ''; state = PART_END; partHeaders = [];
			} else {
				buffer.push(oneByte);
			}
			if(newLineDetected) lastline='';
		} else
		if(PART_END === state){
			if(newLineDetected)
				state = PART_HEADERS;
		}
	}
	return allParts;
}

/**
 * Parse multipart response body for batch part
 */
export function parseBatchParts(multipartBodyBuffer: Buffer, boundary: string, withStatus: boolean): any {
    const allParts = [];

    let partHeaders = [];
	let info = ''; 
    let buffer = [];

    const UNKNOWN = 0;
    const PART_HEADERS = 1;
    const STATUS = 2;
    const CONTENT_HEADERS = 3;
    const CONTENT = 4;
    const PART_END = 5;

    let state = UNKNOWN; 
	let lastline = '';

	for (let i = 0; i < multipartBodyBuffer.length; i++) {
		const oneByte = multipartBodyBuffer[i];
		const prevByte = i > 0 ? multipartBodyBuffer[i-1] : null;
		const newLineDetected = ((oneByte === 0x0a) && (prevByte === 0x0d)) ? true : false;
		const newLineChar = ((oneByte === 0x0a) || (oneByte === 0x0d)) ? true : false;

		if(!newLineChar)
			lastline += String.fromCharCode(oneByte);

		if((UNKNOWN === state) && newLineDetected){
			if(("--"+boundary) === lastline){
				state = PART_HEADERS;
                lastline = '';
			};
		} else
        if((PART_HEADERS === state) && newLineDetected){
            if(lastline === '') {
                state = withStatus ? STATUS : CONTENT;
            }
            lastline = '';
        } else  
		if((STATUS === state) && newLineDetected){
			info = lastline;
			lastline = '';
            state = CONTENT_HEADERS;
		} else
        if ((CONTENT_HEADERS === state) && newLineDetected) {
            if(lastline === '') {
                state = CONTENT;
            } else {
                partHeaders.push(lastline);
            }
            lastline = '';
        } else
		if(CONTENT === state){
			if(lastline.length > (boundary.length+4)) lastline='';
			if(((("--" + boundary) === lastline))){              
                const part = { 
                    code: withStatus ? parseInt(info, 10) : 0, 
                    headers: partHeaders.reduce((headers, header) => {
                        if (header.indexOf(':') !== -1) {
                            const [ key, value ] = header.split(/:\s+/)
                            headers[key.toLowerCase()] = value
                        }
                        return headers
                        }, {}),
                    body: Buffer.from(buffer.slice(0,buffer.length - lastline.length - 1))
                };

				allParts.push(part);

				buffer = []; lastline = ''; state = PART_END; partHeaders = []; info = '';
			} else {
				buffer.push(oneByte);
			}
			if(newLineDetected) lastline='';
		} else
		if(PART_END === state){
			if(newLineDetected)
				state = PART_HEADERS;
		}
	}
	return allParts;
}

/**
 * Get multipart part by name
 */
export function findMultipartElement(parts: any[], name: string): any {
    for (const part of parts) {
        const disp = part.headers['content-disposition'];
        const subs = disp.split(';');
        let subn = null;
        subs.forEach(element => {
            if (element.trim().startsWith("name=")) {
                subn = element.trim().substr(5).replace(new RegExp('"', 'g'), '');
            }
        });
        if (subn === name) {
            return part;
        }
    }

    return null;
}

/**
 * Get files collection from Response
 */
export function parseFilesCollection(response: Buffer, headers: http.IncomingHttpHeaders): Map<string, Buffer> {
    const result = new Map<string, Buffer>();
    if (headers["content-type"]?.startsWith("multipart/mixed")) {
        const boundary = getBoundary(headers);
        const parts = parseMultipart(response, boundary);
        for (const part of parts) {
            const disp = part.headers['content-disposition'];
            const subs = disp.split(';');
            let filename = null;
            subs.forEach(element => {
                if (element.trim().startsWith("filename=")) {
                    filename = element.trim().substr(9).replace(new RegExp('"', 'g'), '');
                }
            });
            result.set(filename, part.body);
        };
    }
    else {
        result.set("", response);
    }

    return result;
}

/**
 * Call job result endpoint.
 * @param configuration api configuration
 * @param jobId job id
 */
export async function callJobResult(configuration: Configuration, jobId: string): Promise<any[]> {
    const requestOptions: RequestOptions = {
        method: "GET",
        uri: configuration.getApiBaseUrl() + "/words/job",
        qs: { id: jobId },
        headers: {},
        encoding: null
    };

    const response = await invokeApiMethod(requestOptions, configuration);
    return parseMultipart(response.body, getBoundary(response.headers));
}

/**
 * Deserialize embedded HTTP response part.
 * @param request request model
 * @param part multipart part with embedded HTTP response
 */
export function deserializeHttpResponsePart<T>(request: { createResponse(_response: Buffer, _headers: http.IncomingHttpHeaders): any }, part: any): T {
    const parsedPart = parseHttpResponsePart(part.body);
    if (parsedPart.code < 200 || parsedPart.code > 299) {
        return null;
    }

    return request.createResponse(parsedPart.body, parsedPart.headers) as T;
}

/**
 * Parse embedded HTTP response part.
 * @param responseBody embedded HTTP response bytes
 */
export function parseHttpResponsePart(responseBody: Buffer): any {
    let info = "";
    let bodyStart = -1;
    const headers = {};

    const responseText = responseBody.toString("binary");
    const headersEnd = responseText.indexOf("\r\n\r\n");
    if (headersEnd >= 0) {
        bodyStart = headersEnd + 4;
    }

    const headText = bodyStart >= 0 ? responseText.substring(0, bodyStart - 4) : responseText;
    const headerLines = headText.split("\r\n");
    if (headerLines.length === 0) {
        throw new Error("Failed to parse HTTP response part.");
    }

    info = headerLines[0];
    const infoParts = info.split(" ");
    if (infoParts.length < 3 || !infoParts[0].startsWith("HTTP/")) {
        throw new Error("Failed to parse HTTP response part.");
    }

    for (const header of headerLines.slice(1)) {
        if (header.indexOf(":") !== -1) {
            const [ key, value ] = header.split(/:\s+/);
            headers[key.toLowerCase()] = value;
        }
    }

    return {
        code: parseInt(infoParts[1], 10),
        headers,
        body: bodyStart >= 0 ? responseBody.slice(bodyStart) : Buffer.alloc(0)
    };
}

/**
 * Exception, indicating necessity of request repeat
 */
class NeedRepeatException extends Error {
}
