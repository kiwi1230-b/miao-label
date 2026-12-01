// 质检入口密码（SHA-256 摘要，不是明文）。这是“初始密码”，第一次进入质检时会要求改成自己的密码。修改初始密码：node tools/set-qc-password.cjs 新密码
// 留空表示不需要密码。
globalThis.MiaoQcConfig = { passwordHash:"f6e0a1e2ac41945a9aa7ff8a8aaa0cebc12a3bcc981a929ad5cf810a090e11ae" };
