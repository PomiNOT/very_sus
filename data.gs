function getTestData() {
  return {
    preds: [
      "Account exists",
      "Account is active",
      "Account is inactive",
      "Account locked",
      "Password expired",
      "Rate limit exceeded"
    ],
    fields: [
      {
        fieldName: "Username",
        values: [
          "Existing (exact)",
          "Existing (different case)",
          "Existing with leading/trailing spaces",
          "Nonexistent",
          "Empty",
          "Null",
          "Too long (>64)",
          "Unicode normalized equivalent",
          "SQL injection string"
        ]
      },
      {
        fieldName: "Password",
        values: [
          "Correct",
          "Incorrect",
          "Empty",
          "Null",
          "Too short (<8)",
          "Too long (>128)",
          "Leading/trailing spaces",
          "Correct (Unicode)",
          "Incorrect (Unicode)"
        ]
      }
    ],
    returns: [
      "Return TRUE",
      "Return FALSE"
    ],
    exceptions: [
      "None"
    ],
    logs: [
      "AUTH_SUCCESS user=<id>",
      "AUTH_FAILED reason=bad_password user=<id>",
      "AUTH_FAILED reason=user_not_found",
      "AUTH_INPUT_INVALID field=username",
      "AUTH_INPUT_INVALID field=password",
      "AUTH_INPUT_INVALID field=password reason=length",
      "AUTH_INPUT_INVALID field=username reason=length",
      "AUTH_DENIED reason=locked user=<id>",
      "AUTH_DENIED reason=password_expired user=<id>",
      "AUTH_DENIED reason=rate_limited user=<id>",
      "AUTH_DENIED reason=inactive user=<id>",
      "AUTH_FAILED reason=bad_credentials"
    ],
    cases: [
      {
        id: "UC0001",
        preds: ["Account exists", "Account is active"],
        values: [
          { fieldName: "Username", value: "Existing (exact)" },
          { fieldName: "Password", value: "Correct" }
        ],
        returns: ["Return TRUE"],
        exceptions: ["None"],
        logs: ["AUTH_SUCCESS user=<id>"]
      },
      {
        id: "UC0002",
        preds: ["Account exists", "Account is active"],
        values: [
          { fieldName: "Username", value: "Existing (exact)" },
          { fieldName: "Password", value: "Incorrect" }
        ],
        returns: ["Return FALSE"],
        exceptions: ["None"],
        logs: ["AUTH_FAILED reason=bad_password user=<id>"]
      }
    ]
  };
}
