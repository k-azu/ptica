// The validation of a model, for extensions. ModelValidation is what a model gives the editor to check its documents and
// operations, and coreValidation is the one of the basic elements. A model that replaces core types, such as the drawing
// form of the Office extension, builds its own with makeCheckSchemas and createSchemaWriter. checkValue checks extension
// data and inputs against a schema. validateDeck and validateOperations of @ptica/core/app-api check with a ModelValidation.
export { checkValue, coreValidation, type ModelValidation, makeCheckSchemas } from "./check-schemas.ts";
export { commonSchemaNames, createSchemaWriter } from "./json-schema.ts";
