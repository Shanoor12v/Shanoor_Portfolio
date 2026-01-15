using System;
using System.Data;
using System.Data.SqlClient;

public class ImportSnmp
{
    private readonly CounterMgr _cm;
    private readonly Import _import;
    private readonly string _connStr;

    public ImportSnmp(CounterMgr cm, Import import, string connStr)
    {
        _cm = cm ?? throw new ArgumentNullException(nameof(cm));
        _import = import ?? throw new ArgumentNullException(nameof(import));
        _connStr = connStr ?? throw new ArgumentNullException(nameof(connStr));
    }

    // Full workflow: open spreadsheet -> read each line string -> parse snmp key=value -> update credentials
    public void ImportCredentials(string filename, int wb, int tab)
    {
        counter imc = _cm.addCounter("import.credentials.snmp");

        int matched = 0, updated = 0, inserted = 0, failed = 0;

        // Your existing spreadsheet open (no OleDb / no external excel libs)
        var ws = _import.OpenSpreadsheet(filename, wb, tab);

        using (var db = new SqlConnection(_connStr))
        {
            db.Open();

            // Update full key in credentials; insert if missing (optional but usually helpful)
            using (var updateCmd = new SqlCommand(
                "UPDATE mst_config.credentials SET credential_value=@v WHERE credential_key=@k", db))
            using (var insertCmd = new SqlCommand(
                "INSERT INTO mst_config.credentials (credential_key, credential_value) VALUES (@k, @v)", db))
            {
                updateCmd.Parameters.Add("@k", SqlDbType.NVarChar, 255);
                updateCmd.Parameters.Add("@v", SqlDbType.NVarChar, -1);

                insertCmd.Parameters.Add("@k", SqlDbType.NVarChar, 255);
                insertCmd.Parameters.Add("@v", SqlDbType.NVarChar, -1);

                // IMPORTANT:
                // This assumes your ws object supports "while(ws.Next())" and "ws.ToString()" yields the current cell/line.
                // If your existing import uses different names (e.g., ws.Read(), ws.GetLine(), ws.Current, etc.),
                // replace ONLY these two lines:
                //   while (ws.Next())
                //   string line = ws.ToString();
                while (ws.Next())
                {
                    string line = ws.ToString(); // <-- replace with your current string extraction if needed
                    if (string.IsNullOrWhiteSpace(line)) continue;

                    try
                    {
                        // quick filter (your current behavior)
                        if (!line.Contains("snmp", StringComparison.OrdinalIgnoreCase))
                            continue;

                        // must be key=value
                        int eq = line.IndexOf('=');
                        if (eq <= 0) continue;

                        string key = line.Substring(0, eq).Trim();
                        string val = line.Substring(eq + 1).Trim();

                        // keep only keys starting with snmp (first 4 chars)
                        if (!key.StartsWith("snmp", StringComparison.OrdinalIgnoreCase))
                            continue;

                        matched++;

                        // normalize to match DB keys like snmptest/snmppass
                        key = key.ToLowerInvariant();

                        // UPDATE credentials where key matches fully
                        updateCmd.Parameters["@k"].Value = key;
                        updateCmd.Parameters["@v"].Value = val;

                        int affected = updateCmd.ExecuteNonQuery();
                        if (affected > 0)
                        {
                            updated++;
                        }
                        else
                        {
                            // insert if missing
                            insertCmd.Parameters["@k"].Value = key;
                            insertCmd.Parameters["@v"].Value = val;
                            insertCmd.ExecuteNonQuery();
                            inserted++;
                        }

                        imc.increment();
                    }
                    catch
                    {
                        failed++;
                    }
                }
            }
        }

        Console.WriteLine($"SNMP import done. matched={matched}, updated={updated}, inserted={inserted}, failed={failed}");
    }
}





This is a [Next.js](https://nextjs.org/) project bootstrapped with [`create-next-app`](https://github.com/vercel/next.js/tree/canary/packages/create-next-app).

## Getting Started

First, run the development server:

```bash
npm run dev
# or
yarn dev
# or
pnpm dev
# or
bun dev
```

Open [http://localhost:3000](http://localhost:3000) with your browser to see the result.

You can start editing the page by modifying `app/page.tsx`. The page auto-updates as you edit the file.

This project uses [`next/font`](https://nextjs.org/docs/basic-features/font-optimization) to automatically optimize and load Inter, a custom Google Font.

## Learn More

To learn more about Next.js, take a look at the following resources:

- [Next.js Documentation](https://nextjs.org/docs) - learn about Next.js features and API.
- [Learn Next.js](https://nextjs.org/learn) - an interactive Next.js tutorial.

You can check out [the Next.js GitHub repository](https://github.com/vercel/next.js/) - your feedback and contributions are welcome!

## Deploy on Vercel

The easiest way to deploy your Next.js app is to use the [Vercel Platform](https://vercel.com/new?utm_medium=default-template&filter=next.js&utm_source=create-next-app&utm_campaign=create-next-app-readme) from the creators of Next.js.

Check out our [Next.js deployment documentation](https://nextjs.org/docs/deployment) for more details.
