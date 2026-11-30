# Security Specification — `envios_estoque`

## 1. Data Invariants
- Every document in `/envios_estoque/{envioId}` MUST belong to an authenticated user with verified email (`request.auth.token.email_verified == true`), and `ownerId == request.auth.uid`.
- Only metadata (`grupo`, `quantidadeImagens`, `quantidadeSucesso`, `quantidadeFalha`, `modo`, `usuario`, `ownerId`, `createdAt`, `updatedAt`) may be stored; image blobs or base64 payloads are strictly rejected by `hasOnly(...)` and string size caps (`<= 120`).
- Server timestamps (`createdAt == request.time`, `updatedAt == request.time`) are mandatory on creation.
- List queries MUST enforce `resource.data.ownerId == request.auth.uid` on the server rules side.
- History records are immutable audit logs (updates and deletes denied from client SDKs).

## 2. Dirty Dozen Payloads (All MUST return PERMISSION_DENIED)
1. Unauthenticated create (`auth == null`).
2. Unverified email create (`auth.token.email_verified == false`).
3. Spoofed `ownerId != request.auth.uid`.
4. Extra ghost field (`isAdmin: true` or `imagemBase64: "..."`) violating `hasOnly`.
5. Missing required field (`grupo` or `quantidadeImagens`).
6. Oversized `grupo` string (`> 120` chars) — Denial-of-Wallet guard.
7. Oversized `usuario` string (`> 120` chars).
8. Negative `quantidadeSucesso` (`-1`) or `quantidadeImagens == 0`.
9. `quantidadeSucesso + quantidadeFalha > quantidadeImagens`.
10. Client-forged `createdAt` not equal to `request.time`.
11. Unauthenticated or cross-user `list` query without `ownerId == auth.uid`.
12. Invalid `envioId` path variable (`> 128` chars or special chars).
