export const canAccessScreen = (screenKey) => {
  try {
    const rawPermissions = sessionStorage.getItem("userRolePermissions"); // ✅ sessionStorage
    console.log("Raw Permissions from sessionStorage:", rawPermissions);

    if (!rawPermissions) return false;

    const rolePermissions = JSON.parse(rawPermissions);

    // Normalize keys to lowercase to avoid mismatch
    const normalizedKey = screenKey?.toLowerCase();
    const normalizedPermissions = Object.fromEntries(
      Object.entries(rolePermissions).map(([k, v]) => [k.toLowerCase(), v])
    );

    console.log("Parsed Permissions:", normalizedPermissions);
    console.log("Checking access for:", normalizedKey, "=", normalizedPermissions[normalizedKey]);

    return normalizedPermissions[normalizedKey] === true;
  } catch (err) {
    console.error("Error in canAccessScreen:", err);
    return false;
  }
};
