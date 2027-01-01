/** Draft-7 structural keywords used by the shared round-trip fixture; no dependency. */
export function schemaErrors(value: any, rule: any, root = rule, path = '$'): string[] {
  if (rule.$ref) return schemaErrors(value, rule.$ref.slice(2).split('/').reduce((v: any, k: string) => v[k], root), root, path);
  const errors: string[] = [];
  for (const key of ['oneOf', 'anyOf']) if (rule[key]) {
    const matches = rule[key].filter((r: any) => schemaErrors(value, r, root, path).length === 0).length;
    if (key === 'oneOf' ? matches !== 1 : matches === 0) errors.push(path + ':' + key);
  }
  const types = rule.type ? (Array.isArray(rule.type) ? rule.type : [rule.type]) : [];
  const is = (t: string) => t === 'object' ? value !== null && typeof value === 'object' && !Array.isArray(value)
    : t === 'array' ? Array.isArray(value) : t === 'null' ? value === null
      : t === 'integer' ? Number.isInteger(value) : typeof value === t;
  if (types.length && !types.some(is)) return [...errors, path + ':type'];
  if (rule.enum && !rule.enum.includes(value)) errors.push(path + ':enum');
  if (typeof value === 'number' && ((rule.minimum !== undefined && value < rule.minimum) || (rule.maximum !== undefined && value > rule.maximum))) errors.push(path + ':bounds');
  if (Array.isArray(value)) {
    if (rule.minItems !== undefined && value.length < rule.minItems) errors.push(path + ':minItems');
    if (rule.items) value.forEach((v, i) => errors.push(...schemaErrors(v, rule.items, root, `${path}[${i}]`)));
  } else if (value && typeof value === 'object') {
    for (const key of rule.required ?? []) if (!(key in value)) errors.push(path + '.' + key + ':required');
    for (const [key, v] of Object.entries(value)) {
      const child = rule.properties?.[key];
      if (child) errors.push(...schemaErrors(v, child, root, path + '.' + key));
      else if (rule.additionalProperties === false) errors.push(path + '.' + key + ':additional');
      else if (typeof rule.additionalProperties === 'object') errors.push(...schemaErrors(v, rule.additionalProperties, root, path + '.' + key));
    }
  }
  return errors;
}
