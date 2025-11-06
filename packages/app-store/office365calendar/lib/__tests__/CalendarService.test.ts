import { expect, test, describe, vi, beforeEach } from "vitest";
import "vitest-fetch-mock";

import { handleErrorsJson } from "@calcom/lib/errors";
import logger from "@calcom/lib/logger";

import Office365CalendarService from "../CalendarService";

vi.mock("@calcom/lib/errors", () => ({
  handleErrorsJson: vi.fn(),
  handleErrorsRaw: vi.fn(),
}));

vi.mock("../../_utils/oauth/OAuthManager", () => ({
  OAuthManager: vi.fn().mockImplementation(() => ({
    requestRaw: vi.fn(),
  })),
}));

vi.mock("../../_utils/oauth/getTokenObjectFromCredential", () => ({
  getTokenObjectFromCredential: vi.fn().mockReturnValue({
    access_token: "mock_access_token",
    refresh_token: "mock_refresh_token",
  }),
}));

vi.mock("../../_utils/oauth/oAuthManagerHelper", () => ({
  oAuthManagerHelper: {
    credentialSyncVariables: {},
    invalidateCredential: vi.fn(),
    markTokenAsExpired: vi.fn(),
    updateTokenObject: vi.fn(),
  },
}));

vi.mock("../getOfficeAppKeys", () => ({
  getOfficeAppKeys: vi.fn().mockResolvedValue({
    client_id: "mock_client_id",
    client_secret: "mock_client_secret",
  }),
}));

function createMockCredential() {
  return {
    id: 1,
    type: "office365_calendar",
    key: {
      access_token: "mock_access_token",
      refresh_token: "mock_refresh_token",
      expiry_date: Date.now() + 3600000,
    },
    userId: 1,
    appId: "office365calendar",
    invalid: false,
    user: {
      email: "test@example.com",
    },
  };
}

describe("Office365CalendarService - getMainTimeZone", () => {
  let service: Office365CalendarService;
  let mockFetcher: any;

  beforeEach(() => {
    vi.clearAllMocks();
    const credential = createMockCredential();
    service = new Office365CalendarService(credential as any);

    mockFetcher = vi.fn();
    (service as any).fetcher = mockFetcher;
    (service as any).getUserEndpoint = vi.fn().mockResolvedValue("/me");
  });

  describe("Response format handling", () => {
    test("should handle new Graph API format with 'value' field and convert Windows timezone to IANA", async () => {
      const mockResponse = {
        json: vi.fn(),
        ok: true,
        status: 200,
      } as any;

      mockFetcher.mockResolvedValue(mockResponse);
      vi.mocked(handleErrorsJson).mockResolvedValue({ value: "GMT Standard Time" });

      const result = await service.getMainTimeZone();

      expect(result).toBe("Europe/London");
      expect(mockFetcher).toHaveBeenCalledWith("/me/mailboxSettings/timeZone");
    });

    test("should handle object format with 'name' field and convert Windows timezone to IANA", async () => {
      const mockResponse = {
        json: vi.fn(),
        ok: true,
        status: 200,
      } as any;

      mockFetcher.mockResolvedValue(mockResponse);
      vi.mocked(handleErrorsJson).mockResolvedValue({ name: "Pacific Standard Time" });

      const result = await service.getMainTimeZone();

      expect(result).toBe("America/Los_Angeles");
      expect(mockFetcher).toHaveBeenCalledWith("/me/mailboxSettings/timeZone");
    });

    test("should handle legacy direct string format and convert Windows timezone to IANA", async () => {
      const mockResponse = {
        json: vi.fn(),
        ok: true,
        status: 200,
      } as any;

      mockFetcher.mockResolvedValue(mockResponse);
      vi.mocked(handleErrorsJson).mockResolvedValue("Eastern Standard Time");

      const result = await service.getMainTimeZone();

      expect(result).toBe("America/New_York");
      expect(mockFetcher).toHaveBeenCalledWith("/me/mailboxSettings/timeZone");
    });
  });

  describe("Windows to IANA timezone conversion", () => {
    test("should convert 'GMT Standard Time' to 'Europe/London'", async () => {
      const mockResponse = {
        json: vi.fn(),
        ok: true,
        status: 200,
      } as any;

      mockFetcher.mockResolvedValue(mockResponse);
      vi.mocked(handleErrorsJson).mockResolvedValue("GMT Standard Time");

      const result = await service.getMainTimeZone();

      expect(result).toBe("Europe/London");
    });

    test("should convert 'Central Standard Time' to 'America/Chicago'", async () => {
      const mockResponse = {
        json: vi.fn(),
        ok: true,
        status: 200,
      } as any;

      mockFetcher.mockResolvedValue(mockResponse);
      vi.mocked(handleErrorsJson).mockResolvedValue("Central Standard Time");

      const result = await service.getMainTimeZone();

      expect(result).toBe("America/Chicago");
    });

    test("should convert 'Mountain Standard Time' to 'America/Denver'", async () => {
      const mockResponse = {
        json: vi.fn(),
        ok: true,
        status: 200,
      } as any;

      mockFetcher.mockResolvedValue(mockResponse);
      vi.mocked(handleErrorsJson).mockResolvedValue("Mountain Standard Time");

      const result = await service.getMainTimeZone();

      expect(result).toBe("America/Denver");
    });

    test("should handle IANA timezone that doesn't need conversion", async () => {
      const mockResponse = {
        json: vi.fn(),
        ok: true,
        status: 200,
      } as any;

      mockFetcher.mockResolvedValue(mockResponse);
      vi.mocked(handleErrorsJson).mockResolvedValue("America/New_York");

      const result = await service.getMainTimeZone();

      expect(result).toBe("America/New_York");
    });
  });

  describe("Fallback behavior", () => {
    test("should fallback to original timezone if conversion fails", async () => {
      const mockResponse = {
        json: vi.fn(),
        ok: true,
        status: 200,
      } as any;

      mockFetcher.mockResolvedValue(mockResponse);
      vi.mocked(handleErrorsJson).mockResolvedValue("Unknown Timezone");

      const result = await service.getMainTimeZone();

      expect(result).toBe("Unknown Timezone");
    });

    test("should fallback to Europe/London if no timezone is found (null response)", async () => {
      const mockResponse = {
        json: vi.fn(),
        ok: true,
        status: 200,
      } as any;

      mockFetcher.mockResolvedValue(mockResponse);
      vi.mocked(handleErrorsJson).mockResolvedValue(null);

      const result = await service.getMainTimeZone();

      expect(result).toBe("Europe/London");
    });

    test("should fallback to Europe/London if no timezone is found (empty object)", async () => {
      const mockResponse = {
        json: vi.fn(),
        ok: true,
        status: 200,
      } as any;

      mockFetcher.mockResolvedValue(mockResponse);
      vi.mocked(handleErrorsJson).mockResolvedValue({});

      const result = await service.getMainTimeZone();

      expect(result).toBe("Europe/London");
    });
  });

  describe("Error handling", () => {
    test("should throw error when API request fails", async () => {
      const mockError = new Error("API request failed");
      mockFetcher.mockRejectedValue(mockError);

      await expect(service.getMainTimeZone()).rejects.toThrow("API request failed");
    });

    test("should throw error when handleErrorsJson fails", async () => {
      const mockResponse = {
        json: vi.fn(),
        ok: true,
        status: 200,
      } as any;

      const mockError = new Error("Failed to parse JSON");
      mockFetcher.mockResolvedValue(mockResponse);
      vi.mocked(handleErrorsJson).mockRejectedValue(mockError);

      await expect(service.getMainTimeZone()).rejects.toThrow("Failed to parse JSON");
    });
  });
});
