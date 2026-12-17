import test from "node:test";
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { fileURLToPath } from "node:url";
import {
  authenticationSchemeCatalog,
  redactOutput,
  redactDiagnostic,
  isSafeGraphPaginationUrl,
  redactSensitive,
} from "../utils/redaction.js";
import { jsonTextResponse, toolErrorResponse } from "../graph/contracts.js";
import { AuditLogger, SecurityValidator } from "../utils/security-validator.js";
import { createUserFriendlyError } from "../graph/error-handler.js";

const canary = "fictional-sensitive-canary";
const base = "https://contoso.sharepoint.com/documents/report.xlsx";
for (const key of [
  "tempauth",
  "sig",
  "se",
  "token",
  "access_token",
  "code",
  "refresh_token",
  "%73ig",
]) {
  test(`removes signed query ${key} from every output boundary`, () => {
    const input = `${base}?public=also-private&${key}=${canary}#fragment-private`;
    for (const output of [
      redactOutput(input),
      jsonTextResponse({ nested: [{ url: input }] }).content[0].text,
      SecurityValidator.sanitizeForLogging({ url: input }),
      JSON.stringify(toolErrorResponse("upload_file", new Error(input))),
    ]) {
      assert.ok(!output.includes(canary));
      assert.ok(!output.includes("also-private"));
      assert.ok(!output.includes("fragment-private"));
      assert.ok(output.includes(base));
      assert.ok(output.includes("***"));
    }
  });
}
for (const key of [
  "@microsoft.graph.downloadUrl",
  "downloadUrl",
  "tempauth",
  "Authorization",
  "authorization",
  "Proxy-Authorization",
]) {
  test(`redacts sensitive field ${key} before JSON serialization`, () => {
    const output = jsonTextResponse({ nested: [{ [key]: canary }] }).content[0]
      .text;
    assert.ok(!output.includes(canary));
    assert.equal(JSON.parse(output).nested[0][key], "***");
    const text = `diagnostic ${JSON.stringify({ [key]: canary })}`;
    assert.ok(!redactOutput(text).includes(canary));
  });
}
// Match the token field family already supported by assignment diagnostics.
for (const key of [
  "token",
  "access_token",
  "refresh_token",
  "id_token",
  "custom_token",
  "sessionToken",
  "refresh-token",
  "REFRESH_TOKEN",
]) {
  test(`redacts token field ${key} across structured and textual boundaries`, () => {
    const input = {
      nested: [{ [key]: canary }],
      code: "InvalidAuthenticationToken",
    };
    const structured = jsonTextResponse(input).content[0].text;
    const serialized = redactOutput(JSON.stringify(input));
    const diagnostic = redactOutput(`diagnostic ${JSON.stringify(input)}`);
    const error = toolErrorResponse("upload_file", {
      error: {
        code: "InvalidAuthenticationToken",
        message: `diagnostic ${JSON.stringify(input)}`,
      },
    });

    assert.equal(JSON.parse(structured).nested[0][key], "***");
    assert.equal(JSON.parse(serialized).nested[0][key], "***");
    for (const output of [
      structured,
      serialized,
      diagnostic,
      JSON.stringify(error),
    ]) {
      assert.ok(!output.includes(canary));
      assert.ok(output.includes("***"));
      assert.ok(output.includes("InvalidAuthenticationToken"));
    }
    assert.equal(
      JSON.parse(error.content[1].text).error.code,
      "InvalidAuthenticationToken",
    );
    assert.equal(input.nested[0][key], canary);
  });
}
for (const input of [
  `Authorization: Basic ${canary}`,
  `Authorization: Bearer ${canary}==`,
  `Bearer ${canary}==`,
  `tempauth=${canary}`,
  `access_token=${canary}`,
  `code=${canary}`,
]) {
  test(`redacts diagnostic ${input.split(/[ :=]/)[0]}`, () => {
    assert.ok(!redactOutput(input).includes(canary));
  });
}
test("download URL fields retain only host and path even for unknown query names", () => {
  const input = {
    "@microsoft.graph.downloadUrl": `${base}?opaque=${canary}#private`,
    eTag: '"version-1"',
    cTag: '"content-1"',
  };
  const output = redactSensitive(input) as typeof input;
  assert.equal(output["@microsoft.graph.downloadUrl"], `${base}?***`);
  assert.equal(output.eTag, input.eTag);
  assert.equal(output.cTag, input.cTag);
  assert.equal(
    input["@microsoft.graph.downloadUrl"],
    `${base}?opaque=${canary}#private`,
  );
  assert.equal(
    redactOutput(JSON.stringify(input)),
    JSON.stringify(output, null, 2),
  );
});
test("redaction is idempotent and keeps ordinary metadata and unsigned URLs", () => {
  const input = {
    url: "https://example.com/documents/report.xlsx?view=1",
    size: 10,
    code: "NotFound",
    eTag: '"v1"',
    cTag: '"c1"',
  };
  assert.deepEqual(redactSensitive(input), input);
  const output = redactOutput(`${base}?sig=${canary}`);
  assert.equal(redactOutput(output), output);
});
test("does not serialize HTTP request internals from errors", () => {
  const error = Object.assign(new Error(`Bearer ${canary}==`), {
    config: { headers: { Authorization: canary } },
  });
  assert.ok(!JSON.stringify(redactSensitive(error)).includes(canary));
});

// Unknown commands stop before bootstrap: no identity, credentials or Graph call.
test("ods stderr masks sensitive command text before writing", () => {
  const cli = fileURLToPath(new URL("../cli.js", import.meta.url));
  for (const input of [
    `${base}?sig=${canary}`,
    `Authorization: Bearer ${canary}==`,
  ]) {
    const child = spawnSync(process.execPath, [cli, input], {
      encoding: "utf8",
      env: { MCP_TOOL_PROFILE: "core" },
    });
    assert.equal(child.status, 2);
    const envelope = JSON.parse(child.stdout);
    assert.equal(envelope.ok, false);
    assert.equal(envelope.error.code, "UNKNOWN_TOOL");
    assert.ok(!child.stdout.includes(canary));
    assert.ok(child.stdout.includes("***"));
    assert.ok(!child.stderr.includes(canary));
    assert.ok(child.stderr.includes("***"));
    if (input.startsWith("https:")) assert.ok(child.stderr.includes(base));
  }
});

function escapedDiagnostic(
  fields: Record<string, string>,
  layers: number,
): string {
  let body = JSON.stringify(fields);
  for (let layer = 0; layer < layers; layer++) {
    body = JSON.stringify({ body });
  }
  return `diagnostic ${body}`;
}

for (const layers of [1, 2]) {
  for (const key of [
    "access_token",
    "refresh_token",
    "id_token",
    "Authorization",
    "downloadUrl",
    "@microsoft.graph.downloadUrl",
    "tempauth",
  ]) {
    test(`redacts ${key} escaped in ${layers} JSON layers at every output boundary`, () => {
      const diagnostic = escapedDiagnostic(
        {
          [key]: canary,
          code: "InvalidAuthenticationToken",
          name: "report.txt",
        },
        layers,
      );
      const error = new Error(diagnostic);
      const envelope = jsonTextResponse({ diagnostic });
      const outputs = [
        redactOutput(diagnostic),
        JSON.stringify(redactSensitive({ diagnostic })),
        envelope.content[0].text,
        redactOutput(envelope.content[0].text),
        JSON.stringify(redactSensitive(error)),
        JSON.stringify(toolErrorResponse("upload_file", error)),
        createUserFriendlyError(error),
        SecurityValidator.sanitizeForLogging(diagnostic),
        SecurityValidator.sanitizeForLogging({ diagnostic }),
      ];
      for (const output of outputs) {
        assert.ok(!output.includes(canary));
        assert.ok(output.includes("***"));
        assert.ok(output.includes("InvalidAuthenticationToken"));
        assert.ok(output.includes("report.txt"));
      }
      // Every wrapper remains valid JSON with the original number of layers.
      let decoded = redactOutput(diagnostic).slice("diagnostic ".length);
      for (let layer = 0; layer < layers; layer++)
        decoded = JSON.parse(decoded).body;
      assert.equal(JSON.parse(decoded)[key], "***");
      assert.ok(diagnostic.includes(canary));
    });
  }

  for (const [label, value] of [
    ["bearer", `Bearer ${canary}==`],
    ["header", `Authorization: Basic ${canary}`],
    ["signed-url", `${base}?sig=${canary}`],
  ]) {
    test(`redacts escaped ${label} in ${layers} JSON layers and actual audit logs`, (t) => {
      const diagnostic = escapedDiagnostic(
        { message: value, code: "NotFound" },
        layers,
      );
      const consoleLog = t.mock.method(console, "log", () => {});
      AuditLogger.log("upload", "fictional-user", diagnostic, "failure", {
        diagnostic,
      });
      const outputs = [
        redactOutput(diagnostic),
        JSON.stringify(toolErrorResponse("upload_file", new Error(diagnostic))),
        JSON.stringify(AuditLogger.getRecentLogs(1)),
        JSON.stringify(consoleLog.mock.calls),
      ];
      for (const output of outputs) {
        assert.ok(!output.includes(canary));
        assert.ok(output.includes("NotFound"));
      }
      let decoded = redactOutput(diagnostic).slice("diagnostic ".length);
      for (let layer = 0; layer < layers; layer++)
        decoded = JSON.parse(decoded).body;
      assert.equal(JSON.parse(decoded).code, "NotFound");
      if (label === "signed-url") {
        assert.ok(redactOutput(diagnostic).includes(base));
      }
    });
  }

  test(`ods stderr redacts diagnostics with ${layers} escaped JSON layers`, () => {
    const diagnostic = escapedDiagnostic(
      { refresh_token: canary, id_token: canary },
      layers,
    );
    const child = spawnSync(
      process.execPath,
      [fileURLToPath(new URL("../cli.js", import.meta.url)), diagnostic],
      {
        encoding: "utf8",
        env: { MCP_TOOL_PROFILE: "core" },
      },
    );
    assert.equal(child.status, 2);
    const envelope = JSON.parse(child.stdout);
    assert.equal(envelope.ok, false);
    assert.equal(envelope.error.code, "UNKNOWN_TOOL");
    assert.ok(!child.stdout.includes(canary));
    assert.ok(child.stdout.includes("***"));
    assert.ok(!child.stderr.includes(canary));
    assert.ok(child.stderr.includes("***"));
  });
}

test("ordinary escaped JSON metadata is preserved verbatim", () => {
  const diagnostic = escapedDiagnostic(
    {
      name: "report.txt",
      code: "InvalidAuthenticationToken",
      eTag: '"version-1"',
      cTag: '"content-1"',
    },
    2,
  );
  assert.equal(redactOutput(diagnostic), diagnostic);
});

test("excessive escaped nesting fails closed", () => {
  assert.ok(
    !redactOutput(escapedDiagnostic({ refresh_token: canary }, 10)).includes(
      canary,
    ),
  );
});

for (const header of ["Authorization", "Proxy-Authorization"]) {
  for (const scheme of ["Basic", "Bearer"]) {
    for (const layers of [0, 1, 2]) {
      test(`redacts quoted ${header} ${scheme} through ${layers} JSON layers`, (t) => {
        const message = `${header}: "${scheme} ${canary}"`;
        const diagnostic =
          layers === 0
            ? message
            : escapedDiagnostic(
                { message, code: "NotFound", name: "report.txt" },
                layers,
              );
        const envelope = jsonTextResponse({ diagnostic, code: "NotFound" });
        const consoleLog = t.mock.method(console, "log", () => {});
        AuditLogger.log("upload", "fictional-user", diagnostic, "failure", {
          diagnostic,
        });
        const outputs = [
          redactOutput(diagnostic),
          envelope.content[0].text,
          redactOutput(envelope.content[0].text), // CLI's second pass
          JSON.stringify(
            toolErrorResponse("upload_file", new Error(diagnostic)),
          ),
          createUserFriendlyError(new Error(diagnostic)),
          SecurityValidator.sanitizeForLogging(diagnostic),
          SecurityValidator.sanitizeForLogging({ diagnostic }),
          JSON.stringify(AuditLogger.getRecentLogs(1)),
          JSON.stringify(consoleLog.mock.calls),
        ];
        for (const output of outputs) {
          assert.ok(!output.includes(canary));
          assert.ok(output.includes("***"));
        }
        assert.equal(JSON.parse(envelope.content[0].text).code, "NotFound");
        if (layers > 0) {
          let decoded = redactOutput(diagnostic).slice("diagnostic ".length);
          for (let layer = 0; layer < layers; layer++)
            decoded = JSON.parse(decoded).body;
          const fields = JSON.parse(decoded);
          assert.equal(fields.code, "NotFound");
          assert.equal(fields.name, "report.txt");
          assert.ok(!fields.message.includes(canary));
        }
        const child = spawnSync(
          process.execPath,
          [fileURLToPath(new URL("../cli.js", import.meta.url)), diagnostic],
          { encoding: "utf8", env: { MCP_TOOL_PROFILE: "core" } },
        );
        assert.equal(child.status, 2);
        const cliEnvelope = JSON.parse(child.stdout);
        assert.equal(cliEnvelope.ok, false);
        assert.equal(cliEnvelope.error.code, "UNKNOWN_TOOL");
        assert.ok(!child.stdout.includes(canary));
        assert.ok(child.stdout.includes("***"));
        assert.ok(!child.stderr.includes(canary));
        assert.ok(child.stderr.includes("***"));
      });
    }
    test(`quoted ${header} ${scheme} preserves adjacent JSON fields`, () => {
      const diagnostic = `diagnostic {${header}: "${scheme} ${canary}", "code":"NotFound", "name":"report.txt"}`;
      const output = redactOutput(diagnostic);
      assert.ok(!output.includes(canary));
      assert.ok(output.includes('"code":"NotFound"'));
      assert.ok(output.includes('"name":"report.txt"'));
    });
  }
}

// Full field policy × syntax × representation × case matrix. No real credentials.
const matrixKeys = [
  "access_token",
  "refresh_token",
  "id_token",
  "client_secret",
  "password",
  "token",
  "sig",
  "se",
  "code",
  "tempauth",
  "downloadUrl",
  "@microsoft.graph.downloadUrl",
  "Authorization",
  "Proxy-Authorization",
  "x-ms-access-token",
  "x-ms-custom-token",
];
const assignmentForms: Array<[string, (key: string) => string]> = [
  ["equals", (key) => `${key}=${canary}`],
  ["colon", (key) => `${key}: ${canary}`],
  ["json", (key) => JSON.stringify({ [key]: canary })],
  ["single-quotes", (key) => `{'${key}':'${canary}'}`],
  ["quoted-equals", (key) => `${key}="${canary}"`],
  ["single-quoted-equals", (key) => `${key}='${canary}'`],
  ["bearer", (key) => `${key}: Bearer ${canary}`],
  ["basic", (key) => `${key}: Basic ${canary}`],
  ["other-scheme", (key) => `${key}: FictionalScheme ${canary}`],
  ["query", (key) => `${base}?view=public&${key}=${canary}`],
];
function encodeDiagnostic(value: string, layers: number, raw: boolean): string {
  for (let layer = 0; layer < layers; layer++) {
    value = JSON.stringify(value);
    if (raw) value = value.slice(1, -1);
  }
  return value;
}
const representations: Array<[string, number, boolean]> = [
  ["plain", 0, false],
  ["json-1", 1, false],
  ["json-2", 2, false],
  ["raw-escape-1", 1, true],
  ["raw-escape-2", 2, true],
];
for (const field of matrixKeys) {
  for (const key of [field, field.toUpperCase()]) {
    test(`matrix structured field ${key}`, () => {
      const input = { nested: [{ [key]: canary }], name: "report.txt" };
      const output = JSON.parse(jsonTextResponse(input).content[0].text);
      assert.equal(output.nested[0][key], "***");
      assert.equal(output.name, "report.txt");
      assert.equal(input.nested[0][key], canary);
    });
    for (const [syntax, form] of assignmentForms) {
      for (const [representation, layers, raw] of representations) {
        test(`matrix ${key} / ${syntax} / ${representation}`, () => {
          const diagnostic = `diagnostic ${encodeDiagnostic(form(key), layers, raw)}`;
          const envelope = jsonTextResponse({
            diagnostic,
            eTag: '"v1"',
            cTag: '"c1"',
          });
          const outputs = [
            redactOutput(diagnostic),
            JSON.stringify(redactSensitive({ diagnostic })),
            envelope.content[0].text,
            redactOutput(envelope.content[0].text),
            JSON.stringify(
              toolErrorResponse("upload_file", new Error(diagnostic)),
            ),
            SecurityValidator.sanitizeForLogging(diagnostic),
            SecurityValidator.sanitizeForLogging({ diagnostic }),
          ];
          for (const [boundary, output] of outputs.entries()) {
            assert.ok(!output.includes(canary));
            const legacyJson =
              boundary === 5 &&
              syntax === "json" &&
              representation === "plain" &&
              /^(password|token|authorization)$/i.test(key);
            assert.ok(output.includes(legacyJson ? "[REDACTED]" : "***"));
          }
          const parsed = JSON.parse(envelope.content[0].text);
          assert.equal(parsed.eTag, '"v1"');
          assert.equal(parsed.cTag, '"c1"');
          if (syntax === "query") assert.ok(outputs[0].includes(base));
        });
      }
    }
  }
}

for (const layers of [0, 1, 2]) {
  test(`public metadata remains readable through ${layers} layers`, () => {
    const fields = {
      name: "report.txt",
      code: "InvalidAuthenticationToken",
      eTag: '"v1"',
      cTag: '"c1"',
      url: base,
    };
    const text = `diagnostic ${encodeDiagnostic(JSON.stringify(fields), layers, false)}`;
    assert.equal(redactOutput(text), text);
    const output = redactSensitive(fields);
    assert.deepEqual(output, fields);
  });
  test(`JWT and unknown SharePoint signing key through ${layers} layers`, () => {
    const fictionalJwt = [
      Buffer.from(JSON.stringify({ alg: "HS256", typ: "JWT" })).toString(
        "base64url",
      ),
      Buffer.from(JSON.stringify({ sub: "fictional-test" })).toString(
        "base64url",
      ),
      Buffer.from(["fictional", "signature"].join("-")).toString("base64url"),
    ].join(".");
    for (const input of [
      fictionalJwt,
      `unrecognized=${fictionalJwt}`,
      `${base}?opaque=${canary}#${canary}`,
      `https://example.com/file?opaque=${fictionalJwt}`,
      `https://example.com/${fictionalJwt}`,
      `downloadUrl=https://example.com/${fictionalJwt}?opaque=${canary}`,
    ]) {
      const text = `diagnostic ${encodeDiagnostic(input, layers, false)}`;
      for (const output of [
        redactOutput(text),
        jsonTextResponse({ text }).content[0].text,
        JSON.stringify(toolErrorResponse("upload_file", new Error(text))),
        SecurityValidator.sanitizeForLogging(text),
      ]) {
        assert.ok(!output.includes(canary));
        assert.ok(!output.includes(fictionalJwt));
        assert.ok(output.includes("***"));
        if (input.startsWith(base)) assert.ok(output.includes(base));
      }
    }
  });
}

test("known error codes stay public only in diagnostic fields", () => {
  for (const code of [
    "NotFound",
    "InvalidAuthenticationToken",
    "accessDenied",
    "ECONNRESET",
    "UnknownError",
  ]) {
    const input = { code, eTag: '"v1"' };
    assert.deepEqual(redactSensitive(input), input);
    assert.ok(
      redactOutput(`diagnostic ${JSON.stringify(input)}`).includes(code),
    );
    assert.ok(!redactOutput(`code=${code}`).includes(code));
    assert.ok(!redactOutput(`${base}?code=${code}`).includes(code));
  }
});

test("generic assignments preserve adjacent fields and quoted delimiters", () => {
  for (const key of matrixKeys) {
    for (const value of [
      canary,
      `${canary}, extra; & detail`,
      `prefix "${canary}" suffix`,
      `prefix '${canary}' suffix`,
    ]) {
      const text = `diagnostic {${JSON.stringify(key)}:${JSON.stringify(value)},"name":"report.txt","eTag":"v1","cTag":"c1","code":"NotFound"}`;
      const output = redactOutput(text).slice("diagnostic ".length);
      const parsed = JSON.parse(output);
      const isHeader = /^(?:(?:proxy-)?authorization|www-authenticate)$/i.test(
        key,
      );
      assert.equal(
        parsed[key],
        key === "code"
          ? "NotFound"
          : isHeader && value.startsWith("prefix ")
            ? "prefix ***"
            : "***",
      );
      assert.equal(parsed.name, "report.txt");
      assert.equal(parsed.eTag, "v1");
      assert.equal(parsed.cTag, "c1");
      assert.equal(parsed.code, "NotFound");
      assert.ok(!output.includes(canary));
    }
    const isHeader = /^(?:(?:proxy-)?authorization|www-authenticate)$/i.test(
      key,
    );
    const output = redactOutput(
      isHeader
        ? JSON.stringify({ [key]: canary, diagnostic: "eTag=v1 cTag=c1" })
        : `${key}=${canary} eTag=v1 cTag=c1`,
    );
    assert.ok(!output.includes(canary));
    assert.ok(output.includes("eTag=v1 cTag=c1"));
  }
});

test("CLI masks generic quoted assignments before bootstrap", () => {
  for (const key of [
    "access_token",
    "client_secret",
    "password",
    "x-ms-access-token",
  ]) {
    const diagnostic = `${key}="${canary}"`;
    const child = spawnSync(
      process.execPath,
      [fileURLToPath(new URL("../cli.js", import.meta.url)), diagnostic],
      { encoding: "utf8", env: { MCP_TOOL_PROFILE: "core" } },
    );
    assert.equal(child.status, 2);
    const envelope = JSON.parse(child.stdout);
    assert.equal(envelope.ok, false);
    assert.equal(envelope.error.code, "UNKNOWN_TOOL");
    assert.ok(!child.stdout.includes(canary));
    assert.ok(child.stdout.includes("***"));
    assert.ok(!child.stderr.includes(canary));
    assert.ok(child.stderr.includes("***"));
  }
});

test("compound scalar values keep quotes bound to their field", () => {
  for (const key of matrixKeys) {
    for (const value of [
      `Basic "${canary}"`,
      `FictionalScheme '${canary}'`,
      `prefix"${canary}"suffix`,
      `prefix'${canary}'suffix`,
    ]) {
      const diagnostic =
        /^(?:(?:proxy-)?authorization|www-authenticate)$/i.test(key)
          ? JSON.stringify({ [key]: value, diagnostic: "eTag=v1" })
          : `${key}=${value} eTag=v1`;
      const output = redactOutput(diagnostic);
      assert.ok(!output.includes(canary));
      assert.ok(output.includes("eTag=v1"));
    }
  }
});

test("field/value association survives whitespace around either separator", () => {
  for (const key of matrixKeys) {
    for (const delimiter of ["=", ":"]) {
      const input = `diagnostic ${JSON.stringify(key)} \r\n ${delimiter} \r\n "${canary}"`;
      assert.ok(!redactOutput(input).includes(canary));
      assert.ok(!jsonTextResponse({ input }).content[0].text.includes(canary));
    }
  }
});

const authenticationHeaders = [
  "Authorization",
  "Proxy-Authorization",
  "WWW-Authenticate",
];
const authenticationSchemes = [
  "Bearer",
  "Basic",
  "Digest",
  "NTLM",
  "Negotiate",
  "AWS4-HMAC-SHA256",
  "FictionalScheme",
];
const parameterCanaries = [
  "fictional-username-canary",
  "fictional-response-canary",
  "fictional-nonce-canary",
  "fictional-credential-canary",
  "fictional-signature-canary",
  "fictional-extra-canary",
];
// Every scheme gets parameters, including unknown names and mixed delimiters:
// no parameter-name allowlist can accidentally make this matrix pass.
function parameterizedHeader(scheme: string): string {
  return `${scheme} username="${parameterCanaries[0]}", response="${parameterCanaries[1]}", nonce="${parameterCanaries[2]}", Credential=${parameterCanaries[3]}, Signature=${parameterCanaries[4]}; opaque=${parameterCanaries[5]}`;
}
for (const header of authenticationHeaders) {
  for (const key of [header, header.toLowerCase()]) {
    for (const scheme of authenticationSchemes) {
      const value = parameterizedHeader(scheme);
      const line = `${key}: ${value}`;
      const formats: Array<[string, string]> = [
        ["line", line],
        [
          "json-field",
          JSON.stringify({
            [key]: value,
            code: "NotFound",
            name: "report.txt",
          }),
        ],
        [
          "json-message",
          `diagnostic ${JSON.stringify({ message: line, code: "NotFound", name: "report.txt" })}`,
        ],
        ["serialized-1", encodeDiagnostic(line, 1, false)],
        ["serialized-2", encodeDiagnostic(line, 2, false)],
        ["raw-escape-1", encodeDiagnostic(line, 1, true)],
        ["raw-escape-2", encodeDiagnostic(line, 2, true)],
      ];
      for (const [format, text] of formats) {
        test(`authentication header ${key} / ${scheme} / ${format}`, (t) => {
          const diagnostic =
            format === "json-field" ? text : `diagnostic ${text}`;
          const envelope = jsonTextResponse({
            diagnostic,
            eTag: '"v1"',
            cTag: '"c1"',
            code: "NotFound",
          });
          const consoleLog = t.mock.method(console, "log", () => {});
          AuditLogger.log("upload", "fictional-user", diagnostic, "failure", {
            diagnostic,
          });
          const outputs = [
            redactOutput(diagnostic),
            envelope.content[0].text,
            redactOutput(envelope.content[0].text),
            JSON.stringify(
              toolErrorResponse("upload_file", new Error(diagnostic)),
            ),
            createUserFriendlyError(new Error(diagnostic)),
            SecurityValidator.sanitizeForLogging(diagnostic),
            SecurityValidator.sanitizeForLogging({ diagnostic }),
            JSON.stringify(AuditLogger.getRecentLogs(1)),
            JSON.stringify(consoleLog.mock.calls),
          ];
          for (const [boundary, output] of outputs.entries()) {
            for (const sentinel of parameterCanaries)
              assert.ok(!output.includes(sentinel));
            const legacyJson =
              [5, 8].includes(boundary) &&
              format === "json-field" &&
              /^authorization$/i.test(key);
            assert.ok(
              output.includes(legacyJson ? "[REDACTED]" : `${scheme} ***`),
            );
            for (const parameter of [
              "username=",
              "response=",
              "nonce=",
              "Credential=",
              "Signature=",
              "opaque=",
            ]) {
              assert.ok(!output.includes(parameter));
            }
          }
          const parsed = JSON.parse(envelope.content[0].text);
          assert.equal(parsed.eTag, '"v1"');
          assert.equal(parsed.cTag, '"c1"');
          assert.equal(parsed.code, "NotFound");
          if (format === "json-field") {
            const fields = JSON.parse(outputs[0]);
            assert.equal(fields[key], `${scheme} ***`);
            assert.equal(fields.name, "report.txt");
            assert.equal(fields.code, "NotFound");
          }
          assert.equal(redactOutput(line), `${key}: ${scheme} ***`);
          assert.equal(
            redactOutput(`${key}: ${scheme} ***`),
            `${key}: ${scheme} ***`,
          );
          const structured = JSON.parse(
            jsonTextResponse({ [key]: value, eTag: '"v1"' }).content[0].text,
          );
          assert.equal(structured[key], `${scheme} ***`);
          assert.equal(structured.eTag, '"v1"');
        });
      }
      test(`CLI header ${key} / ${scheme} without bootstrap`, () => {
        const child = spawnSync(
          process.execPath,
          [fileURLToPath(new URL("../cli.js", import.meta.url)), line],
          { encoding: "utf8", env: { MCP_TOOL_PROFILE: "core" } },
        );
        assert.equal(child.status, 2);
        const envelope = JSON.parse(child.stdout);
        assert.equal(envelope.ok, false);
        assert.equal(envelope.error.code, "UNKNOWN_TOOL");
        for (const sentinel of parameterCanaries) {
          assert.ok(!child.stdout.includes(sentinel));
          assert.ok(!child.stderr.includes(sentinel));
        }
        assert.ok(child.stderr.includes(`${scheme} ***`));
      });
    }
  }
}

test("authentication line consumes every parameter through EOL, preserving following lines", () => {
  for (const header of authenticationHeaders) {
    const text = `${header}: ${parameterizedHeader("Digest")}\r\nname: report.txt`;
    const output = redactOutput(text);
    assert.equal(output, `${header}: Digest ***\r\nname: report.txt`);
  }
});

test("plain authentication lines never resume after a quoted component", () => {
  for (const header of authenticationHeaders) {
    for (const text of [
      `${header}: "Digest" username="${parameterCanaries[0]}", response="${parameterCanaries[1]}"`,
      `${header}: 'Digest' nonce='${parameterCanaries[2]}'`,
      `${header}: "Basic ${parameterCanaries[0]}" extra=${parameterCanaries[1]}`,
    ]) {
      const output = redactOutput(text);
      for (const sentinel of parameterCanaries)
        assert.ok(!output.includes(sentinel));
      assert.ok(output.includes("***"));
    }
  }
});

const standaloneValueForms: Array<[string, string]> = [
  ["bare", canary],
  ["double-quoted", JSON.stringify(canary)],
  ["single-quoted", `'${canary}'`],
  ["parameters", `username="${canary}", nonce='${canary}', response=${canary}`],
];
for (const originalScheme of authenticationSchemes) {
  for (const scheme of [originalScheme, originalScheme.toLowerCase()]) {
    for (const prefix of [
      "",
      ...authenticationHeaders.map((header) => `${header}: `),
    ]) {
      for (const [form, credential] of standaloneValueForms) {
        for (const [representation, layers, raw] of representations) {
          test(`standalone scheme ${scheme} / ${prefix || "none"} / ${form} / ${representation}`, (t) => {
            const line = `${prefix}${scheme} ${credential}`;
            const diagnostic = `diagnostic ${encodeDiagnostic(line, layers, raw)}`;
            const envelope = jsonTextResponse({
              diagnostic,
              eTag: '"v1"',
              cTag: '"c1"',
              code: "NotFound",
              url: base,
            });
            const consoleLog = t.mock.method(console, "log", () => {});
            AuditLogger.log("upload", "fictional-user", diagnostic, "failure", {
              diagnostic,
            });
            for (const output of [
              redactOutput(line),
              redactOutput(diagnostic),
              envelope.content[0].text,
              redactOutput(envelope.content[0].text),
              JSON.stringify(
                toolErrorResponse("upload_file", new Error(diagnostic)),
              ),
              createUserFriendlyError(new Error(diagnostic)),
              SecurityValidator.sanitizeForLogging(diagnostic),
              SecurityValidator.sanitizeForLogging({ diagnostic }),
              JSON.stringify(AuditLogger.getRecentLogs(1)),
              JSON.stringify(consoleLog.mock.calls),
            ]) {
              assert.ok(!output.includes(canary));
              assert.ok(output.includes(`${scheme} ***`));
            }
            const fields = JSON.parse(envelope.content[0].text);
            assert.equal(fields.eTag, '"v1"');
            assert.equal(fields.cTag, '"c1"');
            assert.equal(fields.code, "NotFound");
            assert.equal(fields.url, base);
            assert.equal(redactOutput(line), `${prefix}${scheme} ***`);
          });
        }
      }
    }
  }
  for (const [form, credential] of standaloneValueForms.slice(0, 3)) {
    test(`CLI standalone ${originalScheme} / ${form} without bootstrap`, () => {
      const child = spawnSync(
        process.execPath,
        [
          fileURLToPath(new URL("../cli.js", import.meta.url)),
          `${originalScheme} ${credential}`,
        ],
        { encoding: "utf8", env: { MCP_TOOL_PROFILE: "core" } },
      );
      assert.equal(child.status, 2);
      const envelope = JSON.parse(child.stdout);
      assert.equal(envelope.ok, false);
      assert.equal(envelope.error.code, "UNKNOWN_TOOL");
      assert.ok(!child.stdout.includes(canary));
      assert.ok(!child.stderr.includes(canary));
      assert.ok(child.stderr.includes(`${originalScheme} ***`));
    });
  }
}

test("standalone authentication preserves outer JSON metadata and public diagnostics", () => {
  const input = {
    message: `Bearer "${canary}"`,
    code: "InvalidAuthenticationToken",
    eTag: '"v1"',
    cTag: '"c1"',
    url: base,
  };
  for (const layers of [0, 1, 2]) {
    const encoded = encodeDiagnostic(JSON.stringify(input), layers, false);
    const output = redactOutput(`diagnostic ${encoded}`);
    assert.ok(!output.includes(canary));
    assert.ok(output.includes("InvalidAuthenticationToken"));
    assert.ok(output.includes(base));
    assert.ok(output.includes("Bearer ***"));
  }
  assert.equal(redactOutput("code: NotFound"), "code: NotFound");
  assert.equal(
    redactOutput("Authentication Error: expired"),
    "Authentication Error: expired",
  );
});

// Round 8: a credential belongs to its scheme, irrespective of following prose.
const proseSchemes = [...authenticationSchemes, "Token"];
const proseCredentialForms: Array<[string, string]> = [
  ["bare", canary],
  ["padded-token68", `${canary}==`],
  ["double-quoted", JSON.stringify(canary)],
  ["single-quoted", `'${canary}'`],
];
for (const scheme of proseSchemes) {
  for (const [form, credential] of proseCredentialForms) {
    for (const suffix of [" expired", ", expired", "! expired"]) {
      for (const [representation, layers, raw] of representations) {
        test(`credential before prose ${scheme} / ${form} / ${suffix} / ${representation}`, (t) => {
          const line = `${scheme} ${credential}${suffix}`;
          const metadata = {
            message: line,
            name: "Monthly Report.xlsx",
            code: "InvalidAuthenticationToken",
            eTag: '"v1"',
            cTag: '"c1"',
            url: base,
          };
          const diagnostic = `diagnostic ${encodeDiagnostic(JSON.stringify(metadata), layers, raw)}`;
          const envelope = jsonTextResponse({ ...metadata, diagnostic });
          const consoleLog = t.mock.method(console, "log", () => {});
          AuditLogger.log("upload", "fictional-user", diagnostic, "failure", {
            diagnostic,
          });
          for (const output of [
            redactOutput(line),
            redactOutput(diagnostic),
            envelope.content[0].text,
            redactOutput(envelope.content[0].text),
            JSON.stringify(
              toolErrorResponse("upload_file", new Error(diagnostic)),
            ),
            createUserFriendlyError(new Error(diagnostic)),
            SecurityValidator.sanitizeForLogging(diagnostic),
            SecurityValidator.sanitizeForLogging({ diagnostic }),
            JSON.stringify(AuditLogger.getRecentLogs(1)),
            JSON.stringify(consoleLog.mock.calls),
          ]) {
            assert.ok(!output.includes(canary));
            assert.ok(output.includes(`${scheme} ***${suffix}`));
          }
          const fields = JSON.parse(envelope.content[0].text);
          assert.deepEqual(fields, {
            ...metadata,
            message: `${scheme} ***${suffix}`,
            diagnostic: redactOutput(diagnostic),
          });
          assert.equal(redactOutput(line), `${scheme} ***${suffix}`);
          assert.equal(
            redactOutput(redactOutput(line)),
            `${scheme} ***${suffix}`,
          );
          // Decode preserved envelopes, proving commas/quotes/braces still delimit metadata.
          let recovered = redactOutput(diagnostic).slice("diagnostic ".length);
          for (let layer = 0; layer < layers; layer++) {
            recovered = JSON.parse(raw ? '"' + recovered + '"' : recovered);
          }
          assert.deepEqual(JSON.parse(recovered), {
            ...metadata,
            message: `${scheme} ***${suffix}`,
          });
        });
      }
    }
  }
  for (const [representation, layers, raw] of representations) {
    test(`CLI credential before prose ${scheme} / ${representation}`, () => {
      const diagnostic = encodeDiagnostic(
        `${scheme} ${canary} expired`,
        layers,
        raw,
      );
      const child = spawnSync(
        process.execPath,
        [fileURLToPath(new URL("../cli.js", import.meta.url)), diagnostic],
        {
          encoding: "utf8",
          env: { MCP_TOOL_PROFILE: "core" },
        },
      );
      assert.equal(child.status, 2);
      const envelope = JSON.parse(child.stdout);
      assert.equal(envelope.ok, false);
      assert.equal(envelope.error.code, "UNKNOWN_TOOL");
      assert.ok(!child.stdout.includes(canary));
      assert.ok(!child.stderr.includes(canary));
      assert.ok(child.stderr.includes(`${scheme} *** expired`));
    });
  }
}

test("review example and successive authentication credentials retain their suffixes", () => {
  const diagnostic = "Bearer fictional-sensitive-canary expired";
  assert.equal(redactOutput(diagnostic), "Bearer *** expired");
  assert.equal(
    redactOutput(
      `Bearer ${canary} expired; Basic '${canary}' invalid; refresh_token=fictional-followup-canary`,
    ),
    "Bearer *** expired; Basic *** invalid; refresh_token=***",
  );
});

test("unknown schemes require authentication headers; ordinary multiword metadata survives", () => {
  const ordinary = {
    name: "Monthly Report.xlsx",
    message: "Monthly Report.xlsx expired",
    code: "NotFound",
    eTag: '"v1"',
    cTag: '"c1"',
    url: base,
  };
  assert.deepEqual(redactSensitive(ordinary), ordinary);
  assert.deepEqual(
    JSON.parse(redactOutput(JSON.stringify(ordinary))),
    ordinary,
  );
  for (const header of authenticationHeaders) {
    for (const [name, layers, raw] of representations) {
      const input = {
        ...ordinary,
        [header]: `UnregisteredAuth ${canary} expired`,
      };
      const text = encodeDiagnostic(JSON.stringify(input), layers, raw);
      const output = redactOutput(text);
      assert.ok(!output.includes(canary), name);
      assert.ok(output.includes("UnregisteredAuth ***"), name);
      assert.ok(output.includes(ordinary.name), name);
    }
  }
});

// Round 9: the production catalogue, not a second list of scheme names, owns coverage.
for (const registeredScheme of authenticationSchemeCatalog) {
  for (const scheme of new Set([
    registeredScheme,
    registeredScheme.toLowerCase(),
  ])) {
    for (const [form, credential] of proseCredentialForms) {
      for (const suffix of ["", " expired"]) {
        for (const [representation, layers, raw] of representations) {
          test(`catalogue credential ${scheme} / ${form} / ${suffix || "end"} / ${representation}`, (t) => {
            const line = `${scheme} ${credential}${suffix}`;
            const metadata = {
              message: line,
              name: "Monthly Report.xlsx",
              code: "NotFound",
              eTag: '"v1"',
              cTag: '"c1"',
              url: base,
            };
            const diagnostic = `diagnostic ${encodeDiagnostic(JSON.stringify(metadata), layers, raw)}`;
            const envelope = jsonTextResponse({ ...metadata, diagnostic });
            const consoleLog = t.mock.method(console, "log", () => {});
            AuditLogger.log("upload", "fictional-user", diagnostic, "failure", {
              diagnostic,
            });
            for (const output of [
              redactOutput(line),
              redactOutput(diagnostic),
              envelope.content[0].text,
              redactOutput(envelope.content[0].text),
              JSON.stringify(
                toolErrorResponse("upload_file", new Error(diagnostic)),
              ),
              createUserFriendlyError(new Error(diagnostic)),
              SecurityValidator.sanitizeForLogging(diagnostic),
              SecurityValidator.sanitizeForLogging({ diagnostic }),
              JSON.stringify(AuditLogger.getRecentLogs(1)),
              JSON.stringify(consoleLog.mock.calls),
            ]) {
              assert.ok(!output.includes(canary));
              assert.ok(output.includes(`${scheme} ***${suffix}`));
            }
            assert.equal(redactOutput(line), `${scheme} ***${suffix}`);
            assert.equal(
              redactOutput(redactOutput(line)),
              `${scheme} ***${suffix}`,
            );
            assert.deepEqual(JSON.parse(envelope.content[0].text), {
              ...metadata,
              message: `${scheme} ***${suffix}`,
              diagnostic: redactOutput(diagnostic),
            });
            let recovered = redactOutput(diagnostic).slice(
              "diagnostic ".length,
            );
            for (let layer = 0; layer < layers; layer++)
              recovered = JSON.parse(raw ? '"' + recovered + '"' : recovered);
            assert.deepEqual(JSON.parse(recovered), {
              ...metadata,
              message: `${scheme} ***${suffix}`,
            });
          });
        }
      }
    }
    for (const suffix of ["", " expired"]) {
      for (const [representation, layers, raw] of representations) {
        test(`CLI catalogue credential ${scheme} / ${suffix || "end"} / ${representation}`, () => {
          const diagnostic = encodeDiagnostic(
            `${scheme} ${canary}${suffix}`,
            layers,
            raw,
          );
          const child = spawnSync(
            process.execPath,
            [fileURLToPath(new URL("../cli.js", import.meta.url)), diagnostic],
            { encoding: "utf8", env: { MCP_TOOL_PROFILE: "core" } },
          );
          assert.equal(child.status, 2);
          const envelope = JSON.parse(child.stdout);
          assert.equal(envelope.ok, false);
          assert.equal(envelope.error.code, "UNKNOWN_TOOL");
          assert.ok(!child.stdout.includes(canary));
          assert.ok(!child.stderr.includes(canary));
          assert.ok(child.stderr.includes(`${scheme} ***${suffix}`));
        });
      }
    }
  }
}

test("round 9 literal review example: standalone DPoP", () => {
  const output = redactOutput("DPoP fictional-sensitive-canary expired");
  assert.ok(!output.includes(canary));
  assert.equal(output, "DPoP *** expired");
});

test("round 9 literal review example: MCP DPoP", () => {
  const output = jsonTextResponse({
    message: "DPoP fictional-sensitive-canary expired",
  });
  assert.ok(!JSON.stringify(output).includes(canary));
  assert.deepEqual(JSON.parse(output.content[0].text), {
    message: "DPoP *** expired",
  });
});

test("round 9 literal review example: textual JSON DPoP", () => {
  const output = redactOutput(
    'diagnostic {"message":"DPoP fictional-sensitive-canary expired"}',
  );
  assert.ok(!output.includes(canary));
  assert.equal(output, 'diagnostic {"message":"DPoP *** expired"}');
});

test("expanded catalogue preserves ordinary file names and unknown header schemes", () => {
  for (const name of [
    "Monthly Report.xlsx",
    "Quarterly Summary.xlsx",
    "Annual Budget.csv",
  ]) {
    const metadata = {
      name,
      message: `${name} expired`,
      code: "NotFound",
      eTag: '"v1"',
      cTag: '"c1"',
      url: base,
    };
    assert.deepEqual(redactSensitive(metadata), metadata);
    for (const header of authenticationHeaders) {
      const result = JSON.parse(
        jsonTextResponse({
          ...metadata,
          [header]: `UnregisteredAuth ${canary} expired`,
        }).content[0].text,
      );
      assert.deepEqual(result, {
        ...metadata,
        [header]: "UnregisteredAuth ***",
      });
    }
  }
});

// Round 10: delimiters before a registered scheme never change credential policy.
const assignmentContexts: Array<[string, string, string]> = [];
for (const separator of ["=", "= ", ":", ": "]) {
  for (const quote of ["", '"', "'"]) {
    assignmentContexts.push([
      `auth${separator}${quote}`,
      `auth${separator}${quote}`,
      quote,
    ]);
  }
}
const punctuationContexts: Array<[string, string, string]> = [
  ["parenthesis", "(", ")"],
  ["bracket", "[", "]"],
  ["brace", "{", "}"],
  ["comma", ",", ""],
  ["semicolon", ";", ""],
];
for (const registeredScheme of authenticationSchemeCatalog) {
  for (const scheme of new Set([
    registeredScheme,
    registeredScheme.toLowerCase(),
  ])) {
    for (const [context, before, after] of [
      ...assignmentContexts,
      ...punctuationContexts,
    ]) {
      for (const suffix of ["", " expired"]) {
        for (const [representation, layers, raw] of representations) {
          test(`delimited catalogue credential ${scheme} / ${context} / ${suffix || "end"} / ${representation}`, (t) => {
            const message = `${before}${scheme} ${canary}${suffix}${after}`;
            const masked = `${before}${scheme} ***${suffix}${after}`;
            const metadata = {
              message,
              name: "Monthly Report.xlsx",
              code: "NotFound",
              eTag: '"v1"',
              cTag: '"c1"',
              url: base,
            };
            const diagnostic = `diagnostic ${encodeDiagnostic(JSON.stringify(metadata), layers, raw)}`;
            const envelope = jsonTextResponse({ ...metadata, diagnostic });
            const consoleLog = t.mock.method(console, "log", () => {});
            AuditLogger.log("upload", "fictional-user", diagnostic, "failure", {
              diagnostic,
            });
            for (const output of [
              redactOutput(message),
              redactOutput(diagnostic),
              envelope.content[0].text,
              redactOutput(envelope.content[0].text),
              JSON.stringify(
                toolErrorResponse("upload_file", new Error(diagnostic)),
              ),
              createUserFriendlyError(new Error(diagnostic)),
              SecurityValidator.sanitizeForLogging(diagnostic),
              SecurityValidator.sanitizeForLogging({ diagnostic }),
              JSON.stringify(AuditLogger.getRecentLogs(1)),
              JSON.stringify(consoleLog.mock.calls),
            ]) {
              assert.ok(!output.includes(canary));
              assert.ok(output.includes(`${scheme} ***${suffix}`));
            }
            assert.equal(redactOutput(message), masked);
            assert.equal(redactOutput(redactOutput(message)), masked);
            assert.equal(
              redactOutput(redactOutput(diagnostic)),
              redactOutput(diagnostic),
            );
            assert.deepEqual(JSON.parse(envelope.content[0].text), {
              ...metadata,
              message: masked,
              diagnostic: redactOutput(diagnostic),
            });
            let recovered = redactOutput(diagnostic).slice(
              "diagnostic ".length,
            );
            for (let layer = 0; layer < layers; layer++)
              recovered = JSON.parse(raw ? '"' + recovered + '"' : recovered);
            assert.deepEqual(JSON.parse(recovered), {
              ...metadata,
              message: masked,
            });
          });
        }
      }
    }
  }
}

test("round 10 literal review examples after equals", () => {
  const direct = redactOutput("auth=Bearer fictional-sensitive-canary expired");
  const mcp = jsonTextResponse({
    message: "auth=Bearer fictional-sensitive-canary expired",
  });
  const json = redactOutput(
    'diagnostic {"message":"auth=Bearer fictional-sensitive-canary expired"}',
  );
  for (const output of [direct, JSON.stringify(mcp), json])
    assert.ok(!output.includes(canary));
  assert.equal(direct, "auth=Bearer *** expired");
  assert.deepEqual(JSON.parse(mcp.content[0].text), { message: direct });
  assert.equal(json, 'diagnostic {"message":"auth=Bearer *** expired"}');
});

test("round 10 ordinary assignments preserve public file names and diagnostics", () => {
  for (const name of [
    "Monthly Report.xlsx",
    "Quarterly Summary.xlsx",
    "Annual Budget.csv",
  ]) {
    for (const [, before, after] of [
      ...assignmentContexts,
      ...punctuationContexts,
    ]) {
      const input = {
        message: `${before}${name}${after}`,
        name,
        code: "NotFound",
        eTag: '"v1"',
        cTag: '"c1"',
        url: base,
      };
      assert.deepEqual(redactSensitive(input), input);
      assert.deepEqual(JSON.parse(redactOutput(JSON.stringify(input))), input);
    }
  }
});

const paginationFieldNames = [
  "nextPageToken",
  "@odata.nextLink",
  "@odata.deltaLink",
];
for (const field of paginationFieldNames) {
  for (const cursorQuery of [
    "$skiptoken=fictional-page-cursor%2B%2F%3D&$top=10",
    "$skip=10&$top=10",
    `$deltatoken=${["fictional", "delta", "cursor"].join("-")}%3D`,
    "$skiptoken=fictional.cursor.value",
  ]) {
    for (const version of ["v1.0", "beta"]) {
      test(`round 11 operational cursor ${field} / ${cursorQuery} / ${version}`, () => {
        const collection = cursorQuery.startsWith("$deltatoken")
          ? "delta"
          : "children";
        const cursor = `https://graph.microsoft.com/${version}/me/drive/root/${collection}?${cursorQuery}`;
        const input = {
          pagination: { [field]: cursor, hasMore: true },
          name: "Monthly Report.xlsx",
          eTag: '"v1"',
          cTag: '"c1"',
        };
        assert.deepEqual(redactSensitive(input), input);
        const mcp = jsonTextResponse(input).content[0].text;
        assert.deepEqual(JSON.parse(mcp), input);
        assert.deepEqual(JSON.parse(redactOutput(mcp)), input);
        assert.equal(redactOutput(redactOutput(mcp)), redactOutput(mcp));
        for (const [, layers, raw] of representations) {
          const diagnostic = `diagnostic ${encodeDiagnostic(JSON.stringify(input), layers, raw)}`;
          const output = redactOutput(diagnostic);
          assert.ok(output.includes(cursor));
          let recovered = output.slice("diagnostic ".length);
          for (let layer = 0; layer < layers; layer++)
            recovered = JSON.parse(raw ? '"' + recovered + '"' : recovered);
          assert.deepEqual(JSON.parse(recovered), input);
        }
      });
    }
  }
  for (const unsafe of [
    `https://graph.microsoft.com/v1.0/me/drive/root/children?$skiptoken=public&access_token=${canary}`,
    `https://graph.microsoft.com/v1.0/me/drive/root/children?$skiptoken=public&sig=${canary}`,
    `https://graph.microsoft.com/v1.0/me/drive/root/children?$skiptoken=public&X-Amz-Signature=${canary}`,
    `https://graph.microsoft.com/v1.0/me/drive/root/children?$skiptoken=public&tempauth=${canary}`,
    `https://graph.microsoft.com/v1.0/me/drive/root/children?$skiptoken=public&unknown=${canary}`,
    `https://graph.microsoft.com/v1.0/me/drive/root/children?$skiptoken=${encodeURIComponent(`Bearer ${canary}`)}`,
    `https://graph.microsoft.com/v1.0/me/drive/root/children?$skiptoken=public#${canary}`,
    `https://graph.microsoft.com.evil.example/v1.0/me/drive/root/children?$skiptoken=${canary}`,
    `http://graph.microsoft.com/v1.0/me/drive/root/children?$skiptoken=${canary}`,
    `https://graph.microsoft.com:444/v1.0/me/drive/root/children?$skiptoken=${canary}`,
    `https://fictional-user@graph.microsoft.com/v1.0/me/drive/root/children?$skiptoken=${canary}`,
    `https://graph.microsoft.com/v1.0/other?$skiptoken=${canary}`,
    `Bearer ${canary} expired`,
    `DPoP ${canary} expired`,
  ]) {
    test(`round 11 unsafe pagination ${field} / ${unsafe}`, () => {
      const input = { pagination: { [field]: unsafe }, code: "NotFound" };
      const mcp = jsonTextResponse(input).content[0].text;
      assert.ok(!redactOutput(`${field}=${unsafe}`).includes(canary));
      for (const output of [
        JSON.stringify(redactSensitive(input)),
        mcp,
        redactOutput(mcp),
        redactOutput(`diagnostic ${JSON.stringify(input)}`),
      ]) {
        assert.ok(!output.includes(canary));
        assert.ok(output.includes("NotFound"));
      }
      for (const [, layers, raw] of representations)
        assert.ok(
          !redactOutput(
            `diagnostic ${encodeDiagnostic(JSON.stringify(input), layers, raw)}`,
          ).includes(canary),
        );
    });
  }
}

test("pagination exceptions never release other token fields or signed URLs", () => {
  const cursor =
    "https://graph.microsoft.com/v1.0/me/drive/root/children?$skiptoken=fictional-page-cursor";
  for (const key of [
    "access_token",
    "refresh_token",
    "id_token",
    "my_nextPageToken",
    "NextPageToken",
  ]) {
    const output = JSON.parse(
      jsonTextResponse({ [key]: cursor }).content[0].text,
    );
    assert.ok(!output[key].includes("fictional-page-cursor"));
  }
  assert.ok(
    !redactOutput(
      `https://example.com/file?X-Amz-Signature=${canary}`,
    ).includes(canary),
  );
});

// Round 13: functional identifiers and cursors have separate diagnostic policies.
test("round 13 SharePoint IDs survive MCP and CLI while a JOSE JWT is masked", () => {
  const ids = {
    siteId: `example.sharepoint.com,${"0".repeat(8)}-0000-0000-0000-000000000001,11111111-1111-1111-1111-111111111111`,
    driveId: "b!" + "FICTIONAL".repeat(4),
    itemId: "01" + "FICTIONAL".repeat(3),
    listId: "00000000-0000-0000-0000-000000000001",
  };
  for (const output of [
    jsonTextResponse(ids).content[0].text,
    redactOutput(jsonTextResponse(ids).content[0].text),
  ])
    assert.deepEqual(JSON.parse(output), ids);
  const jwt = [
    JSON.stringify({ alg: "HS256" }),
    JSON.stringify({ sub: "fictional" }),
    ["fictional", "signature"].join("-"),
  ]
    .map((part) => Buffer.from(part).toString("base64url"))
    .join(".");
  for (const key of ["siteId", "driveId", "itemId", "message"]) {
    const output = redactOutput(
      jsonTextResponse({ [key]: jwt }).content[0].text,
    );
    assert.ok(!output.includes(jwt));
    assert.equal(JSON.parse(output)[key], "***");
  }
});

for (const field of paginationFieldNames) {
  for (const parameter of ["$skiptoken", "$deltatoken", "$searchtoken"]) {
    for (const key of [
      "client_secret",
      "password",
      "access_token",
      "refresh_token",
      "id_token",
      "sig",
      "code",
      "key",
      "api_key",
      "X-Amz-Signature",
      "Authorization",
    ]) {
      for (const separator of ["=", ":"]) {
        test(`round 13 private cursor ${field} / ${parameter} / ${key} / ${separator}`, () => {
          const sentinel = ["FICTIONAL", "TEST", "VALUE"].join("_");
          for (const representation of representations) {
            const [, layers, raw] = representation;
            const embedded = encodeDiagnostic(
              JSON.stringify({ [key]: sentinel }),
              layers,
              raw,
            );
            for (const production of [
              `${key}${separator}${sentinel}`,
              embedded,
            ]) {
              for (const encodings of [1, 2]) {
                let encoded = production;
                for (let i = 0; i < encodings; i++)
                  encoded = encodeURIComponent(encoded);
                const cursor = `https://graph.microsoft.com/v1.0/me/drive/root/children?$skip=1&${parameter}=${encoded}`;
                const input = {
                  [field]: cursor,
                  eTag: '"v1"',
                  code: "NotFound",
                };
                const mcp = jsonTextResponse(input).content[0].text;
                for (const output of [
                  mcp,
                  redactOutput(mcp),
                  redactOutput(`diagnostic ${JSON.stringify(input)}`),
                  SecurityValidator.sanitizeForLogging(input),
                  JSON.stringify(
                    toolErrorResponse(
                      "list_files",
                      new Error(JSON.stringify(input)),
                    ),
                  ),
                ]) {
                  assert.ok(!output.includes(sentinel));
                  assert.ok(!output.includes(encoded));
                  assert.ok(output.includes("NotFound"));
                }
              }
            }
          }
        });
      }
    }
  }
  test(`round 13 cursor omitted from log and error ${field}`, (t) => {
    const cursor =
      "https://graph.microsoft.com/v1.0/me/drive/root/children?$skiptoken=" +
      ["fictional", "cursor"].join("-");
    const input = { [field]: cursor };
    assert.equal(
      JSON.parse(redactOutput(jsonTextResponse(input).content[0].text))[field],
      cursor,
    );
    const log = t.mock.method(console, "log", () => {});
    AuditLogger.log("list", "fictional-user", cursor, "failure", input);
    for (const message of [
      cursor,
      JSON.stringify(input),
      encodeDiagnostic(JSON.stringify(input), 2, true),
    ]) {
      for (const output of [
        SecurityValidator.sanitizeForLogging(message),
        SecurityValidator.sanitizeForLogging(input),
        createUserFriendlyError(new Error(message)),
        JSON.stringify(toolErrorResponse("list_files", new Error(message))),
        JSON.stringify(redactSensitive(new Error(message))),
        JSON.stringify(AuditLogger.getRecentLogs(1)),
        JSON.stringify(log.mock.calls),
      ]) {
        assert.ok(!output.includes(cursor));
        assert.ok(!output.includes(["fictional", "cursor"].join("-")));
      }
    }
  });
}

test("round 13 CLI stderr omits continuation cursors before bootstrap", () => {
  const cursor =
    "https://graph.microsoft.com/v1.0/me/drive/root/children?$skiptoken=" +
    ["fictional", "cursor"].join("-");
  const cli = fileURLToPath(new URL("../cli.js", import.meta.url));
  for (const argument of [cursor, JSON.stringify({ nextPageToken: cursor })]) {
    const child = spawnSync(process.execPath, [cli, argument], {
      encoding: "utf8",
      env: { PATH: process.env.PATH, MCP_TOOL_PROFILE: "core" },
    });
    assert.equal(child.status, 2);
    const envelope = JSON.parse(child.stdout);
    assert.equal(envelope.ok, false);
    assert.equal(envelope.error.code, "UNKNOWN_TOOL");
    assert.ok(!child.stdout.includes(cursor));
    assert.ok(!child.stdout.includes(["fictional", "cursor"].join("-")));
    assert.ok(!child.stderr.includes(cursor));
    assert.ok(!child.stderr.includes(["fictional", "cursor"].join("-")));
    assert.ok(child.stderr.includes("Unknown tool"));
  }
});

// Round 14: URL authorities are never a public credential transport.
const urlUser = ["FICTIONAL", "TEST", "USER"].join("_");
const urlPassword = ["FICTIONAL", "TEST", "PASSWORD"].join("_");
const percentLiteral = (value: string) =>
  Array.from(
    value,
    (char) => "%" + char.charCodeAt(0).toString(16).toUpperCase(),
  ).join("");
const userinfoForms = [
  ["literal", `${urlUser}:${urlPassword}`],
  ["percent", `${percentLiteral(urlUser)}:${percentLiteral(urlPassword)}`],
  ["password-percent", `${urlUser}:${percentLiteral(urlPassword)}`],
  ["user-percent", `${percentLiteral(urlUser)}:${urlPassword}`],
  ["user-only", percentLiteral(urlUser)],
  ["password-only", `:${percentLiteral(urlPassword)}`],
];
for (const host of [
  "contoso.sharepoint.com",
  "example.com",
  "graph.microsoft.com",
]) {
  for (const [form, userinfo] of userinfoForms) {
    test(`round 14 userinfo ${host} / ${form}`, () => {
      for (const query of [
        "",
        `?sig=${["fictional", "signature"].join("-")}`,
      ]) {
        const url = `https://${userinfo}@${host}/report.xlsx${query}`;
        const input = {
          url,
          nested: [{ url }],
          downloadUrl: url,
          eTag: '"v1"',
          code: "NotFound",
        };
        const mcp = jsonTextResponse(input).content[0].text;
        const outputs = [
          redactOutput(url),
          JSON.stringify(redactSensitive(input)),
          mcp,
          redactOutput(mcp),
        ];
        for (const [, layers, raw] of representations) {
          const diagnostic = `diagnostic ${encodeDiagnostic(JSON.stringify(input), layers, raw)}`;
          outputs.push(
            redactOutput(diagnostic),
            redactDiagnostic(diagnostic),
            SecurityValidator.sanitizeForLogging(diagnostic),
            createUserFriendlyError(new Error(diagnostic)),
            JSON.stringify(
              toolErrorResponse("download_file", new Error(diagnostic)),
            ),
          );
        }
        for (const output of outputs) {
          for (const secret of [
            urlUser,
            urlPassword,
            percentLiteral(urlUser),
            percentLiteral(urlPassword),
          ])
            assert.ok(!output.includes(secret));
          assert.ok(output.includes(`https://${host}/report.xlsx`));
          assert.ok(output.includes("***"));
        }
        assert.equal(JSON.parse(mcp).eTag, '"v1"');
        assert.equal(JSON.parse(mcp).code, "NotFound");
        assert.equal(redactOutput(redactOutput(url)), redactOutput(url));
      }
    });
    for (const field of paginationFieldNames) {
      for (const parameter of ["$skiptoken", "$deltatoken", "$searchtoken"]) {
        test(`round 14 userinfo cursor ${host} / ${form} / ${field} / ${parameter}`, () => {
          const inner = `https://${userinfo}@${host}/report.xlsx`;
          for (const layers of [1, 2]) {
            let encoded = inner;
            for (let i = 0; i < layers; i++)
              encoded = encodeURIComponent(encoded);
            const cursor = `https://graph.microsoft.com/v1.0/me/drive/root/children?$skip=1&${parameter}=${encoded}`;
            assert.equal(isSafeGraphPaginationUrl(cursor), false);
            const input = { [field]: cursor, code: "NotFound" };
            const mcp = jsonTextResponse(input).content[0].text;
            const outputs = [
              mcp,
              redactOutput(mcp),
              redactDiagnostic(input),
              SecurityValidator.sanitizeForLogging(input),
              createUserFriendlyError(new Error(cursor)),
              JSON.stringify(
                toolErrorResponse(
                  "list_files",
                  new Error(JSON.stringify(input)),
                ),
              ),
            ];
            for (const [, depth, raw] of representations) {
              const message = encodeDiagnostic(
                JSON.stringify(input),
                depth,
                raw,
              );
              outputs.push(
                redactOutput(message),
                redactDiagnostic(message),
                SecurityValidator.sanitizeForLogging(message),
                createUserFriendlyError(new Error(message)),
                JSON.stringify(
                  toolErrorResponse("list_files", new Error(message)),
                ),
              );
            }
            for (const output of outputs) {
              for (const secret of [
                urlUser,
                urlPassword,
                percentLiteral(urlUser),
                percentLiteral(urlPassword),
                encoded,
              ])
                assert.ok(!output.includes(secret));
            }
          }
        });
      }
    }
  }
}

for (const version of ["v1.0", "beta"]) {
  test(`round 14 site search query is collection-specific / ${version}`, () => {
    const opaque = ["fictional", "page", "cursor"].join("-");
    for (const search of ["*", "finance", "Finance%20Area"]) {
      const suffix = `?search=${search}&$top=1&$skiptoken=${opaque}`;
      const cursor = `https://graph.microsoft.com/${version}/sites${suffix}`;
      assert.equal(
        isSafeGraphPaginationUrl(cursor, "/sites?search=" + search),
        version === "v1.0",
      );
      assert.equal(isSafeGraphPaginationUrl(cursor), true);
      for (const field of paginationFieldNames) {
        const mcp = jsonTextResponse({ [field]: cursor }).content[0].text;
        assert.equal(JSON.parse(redactOutput(mcp))[field], cursor);
        for (const output of [
          redactDiagnostic({ [field]: cursor }),
          SecurityValidator.sanitizeForLogging({ [field]: cursor }),
          createUserFriendlyError(new Error(cursor)),
        ])
          assert.ok(!output.includes(opaque));
      }
      for (const path of [
        "me/drive/root/children",
        "drives/fictional/root/children",
        "sites/fictional/lists",
      ]) {
        assert.equal(
          isSafeGraphPaginationUrl(
            `https://graph.microsoft.com/${version}/${path}${suffix}`,
          ),
          false,
        );
      }
      for (const key of ["unknown", "access_token", "sig", "code", "api_key"]) {
        const unsafe =
          cursor + `&${key}=` + ["FICTIONAL", "TEST", "VALUE"].join("_");
        assert.equal(isSafeGraphPaginationUrl(unsafe), false);
        assert.ok(
          !redactOutput(
            jsonTextResponse({ nextPageToken: unsafe }).content[0].text,
          ).includes(opaque),
        );
      }
    }
  });
}
