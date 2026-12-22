/** what the host calls the signature entries (vound:signatureMenu), in its language; insert is null for a reviewer
 *  who may not sign */
export type SignatureNames = { insert: string | null; remove: string }

let names: SignatureNames | null = null
export const setSignatureNames = (next: SignatureNames) => {
  names = next
}
/** null until a host that knows the entries has named them */
export const signatureNames = () => names
