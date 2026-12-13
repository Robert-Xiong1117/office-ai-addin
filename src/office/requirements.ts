export type RequirementCheck = (name: string, version: string) => boolean;
export const isSetSupported: RequirementCheck = (name, version) => {
  try { return Office.context.requirements.isSetSupported(name, version); } catch { return false; }
};
