export default class ErrorService {

  // Generic message for UI
   // eslint-disable-next-line @typescript-eslint/no-explicit-any
  public static getUserMessage(error: any): string {

    if (!error) {
      return "Unexpected error occurred.";
    }

    // Network issue
    if (error?.status === 0) {
      return "Network error. Please check your internet connection.";
    }

    // Unauthorized
    if (error?.status === 401 || error?.status === 403) {
      return "You are not authorized to perform this action.";
    }

    // Not found
    if (error?.status === 404) {
      return "Requested resource not found.";
    }

    // SharePoint throttling
    if (error?.status === 429) {
      return "Too many requests. Please try again later.";
    }

    // Server error
    if (error?.status >= 500) {
      return "Server error occurred. Please contact administrator.";
    }

    // Default
    return "Something went wrong. Please try again.";
  }

  // Internal secure logging
   // eslint-disable-next-line @typescript-eslint/no-explicit-any
  public static logError(location: string, error: any): void {

    const sanitizedError = {
      location,
      message: error?.message || "Unknown error",
      status: error?.status || "N/A",
      time: new Date().toISOString()
    };

    console.error("Application Error:", sanitizedError);
  }
}