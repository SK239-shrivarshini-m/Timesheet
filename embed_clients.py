"""
embed_clients.py â€” One-time script to embed distinct client_name AND site values
                   from employee_master.

Run once:
    python embed_clients.py

SQL â€” run once first:
    ALTER TABLE employee_master ADD COLUMN IF NOT EXISTS client_name_embedding vector(1024);
    ALTER TABLE employee_master ADD COLUMN IF NOT EXISTS site_embedding vector(1024);
"""

import os
import boto3
import psycopg2
from langchain_aws import BedrockEmbeddings

DB_CONFIG = {
    "host":     os.environ.get("PG_HOST",     "localhost"),
    "port":     int(os.environ.get("PG_PORT", "5432")),
    "dbname":   os.environ.get("PG_DB",       "timesheet"),
    "user":     os.environ.get("PG_USER",     "postgres"),
    "password": os.environ.get("PG_PASSWORD", ""),
    "options":  f"-c search_path={os.environ.get('PG_SCHEMA', 'dev')}",
}

embeddings = BedrockEmbeddings(
    client=boto3.client("bedrock-runtime", region_name="us-east-1"),
    model_id="amazon.titan-embed-text-v2:0",
    model_kwargs={"dimensions": 1024, "normalize": True},
)

conn = psycopg2.connect(**DB_CONFIG)
cur  = conn.cursor()

# â”€â”€ Status check â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
cur.execute(
    """
    SELECT COUNT(DISTINCT client_name)                                              AS total_clients,
           COUNT(DISTINCT client_name) FILTER (WHERE client_name_embedding IS NOT NULL) AS embedded_clients,
           COUNT(DISTINCT site)                                                     AS total_sites,
           COUNT(DISTINCT site)        FILTER (WHERE site_embedding IS NOT NULL)    AS embedded_sites
    FROM employee_master
    WHERE client_name IS NOT NULL
    """
)
tc, ec, ts, es = cur.fetchone()
print(f"client_name: {ec}/{tc} embedded   |   site: {es}/{ts} embedded")

# â”€â”€ Embed client_name â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
cur.execute(
    """
    SELECT DISTINCT client_name
    FROM   employee_master
    WHERE  client_name IS NOT NULL
      AND  client_name_embedding IS NULL
    """
)
client_names = [row[0] for row in cur.fetchall()]
print(f"\nEmbedding {len(client_names)} client name(s)â€¦")

for client_name in client_names:
    vec     = embeddings.embed_query(client_name)
    vec_str = "[" + ",".join(str(v) for v in vec) + "]"
    cur.execute(
        "UPDATE employee_master SET client_name_embedding = %s::vector WHERE client_name = %s",
        (vec_str, client_name),
    )
    print(f"  client: {client_name!r}  ({cur.rowcount} rows)")

# â”€â”€ Embed site â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
cur.execute(
    """
    SELECT DISTINCT site
    FROM   employee_master
    WHERE  site IS NOT NULL
      AND  site <> ''
      AND  site_embedding IS NULL
    """
)
sites = [row[0] for row in cur.fetchall()]
print(f"\nEmbedding {len(sites)} site(s)â€¦")

for site in sites:
    vec     = embeddings.embed_query(site)
    vec_str = "[" + ",".join(str(v) for v in vec) + "]"
    cur.execute(
        "UPDATE employee_master SET site_embedding = %s::vector WHERE site = %s",
        (vec_str, site),
    )
    print(f"  site: {site!r}  ({cur.rowcount} rows)")

conn.commit()
cur.close()
conn.close()
print("\nDone.")
