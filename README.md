# 🔐 IAM Automation — Azure AD + M365 Agent

AI-powered agent to automate **onboarding and offboarding** of users in **Azure Active Directory** and **Microsoft 365**, driven by Claude (Anthropic).

> Portfolio project — built as part of an IAM automation initiative using AI agents.

---

## What does this agent do?

Reads a CSV file with employee data and automatically executes the full provisioning or deprovisioning flow in the corporate directory.

### Onboarding
- Generates the corporate email (`j.garcia@company.com`)
- Creates the user in Azure AD with a temporary password
- Creates the department group if it does not exist
- Assigns the user to the corresponding group
- Assigns a **Microsoft 365 Business Basic** license (email, Teams, Office)
- Sends a welcome email to the new employee

### Offboarding
- Disables the account in Azure AD
- Revokes all active sessions
- Removes M365 licenses
- Notifies the administrator by email

---

## Architecture

```
Employee CSV
      │
      ▼
┌─────────────────────────────────────┐
│         Claude Agent (LLM)          │
│    Reasoning + decision making      │
└──────────────┬──────────────────────┘
               │
       ┌───────▼────────┐
       │   Microsoft    │
       │   Graph API    │
       └───────┬────────┘
               │
   ┌───────────┼───────────┐
   ▼           ▼           ▼
 Users       Groups     Licenses
Azure AD    Azure AD      M365
```

---

## Requirements

| Requirement | Details |
|---|---|
| Docker | To run the agent without installing local dependencies |
| Azure Account | With App Registration and Graph API permissions |
| M365 Business Basic Licenses | Available in the tenant |
| Anthropic API Key | With available credits — [console.anthropic.com](https://console.anthropic.com) |

---

## Setup

### 1. Clone the repository

```bash
git clone https://github.com/your-username/iam-automation.git
cd iam-automation
```

### 2. Create an App Registration in Azure

In **portal.azure.com** → Microsoft Entra ID → App registrations → New registration:

- **Name**: `iam-automation`
- **Supported account types**: Accounts in this organizational directory only

Then in the created app:

**Certificates & secrets** → New client secret → copy the value immediately

**API permissions** → Add a permission → Microsoft Graph → Application permissions:

| Permission | Purpose |
|---|---|
| `User.ReadWrite.All` | Create and disable users |
| `Group.ReadWrite.All` | Create and assign groups |
| `Directory.ReadWrite.All` | Directory access |
| `Organization.Read.All` | Query available licenses |
| `Mail.Send` | Send email notifications |

Click **Grant admin consent**.

### 3. Configure credentials

```bash
cp .env.example .env
nano .env
```

```env
AZURE_TENANT_ID=xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx
AZURE_CLIENT_ID=xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx
AZURE_CLIENT_SECRET=your-client-secret
CORPORATE_DOMAIN=yourcompany.com
ADMIN_EMAIL=admin@yourcompany.com
ANTHROPIC_API_KEY=sk-ant-...
```

> ⚠️ The `.env` file is listed in `.gitignore` — it is never pushed to the repository.

### 4. Build the Docker image

```bash
sudo docker compose build
```

---

## Usage

### CSV Format

```csv
first_name,last_name,email,department,job_title,start_date,type
John,Smith,,Technology,Developer,2026-04-01,onboarding
Mary,Johnson,,Human Resources,HR Analyst,2026-04-01,onboarding
Charles,Brown,c.brown@company.com,Finance,Accountant,2026-04-01,offboarding
```

**Rules:**
- `type` accepts: `onboarding` or `offboarding`
- **Onboarding**: leave `email` empty — the agent generates it automatically
- **Offboarding**: `email` is required — used to locate the user in Azure AD

Save the CSV file inside the `data/` folder.

### Run

```bash
# Normal execution
sudo docker compose run agente-azure-ad --csv data/employees.csv

# First run or to reconfigure credentials
sudo docker compose run agente-azure-ad --csv data/employees.csv --setup
```

### View logs

```bash
cat data/iam_azure.log
```

---

## Project Structure

```
iam-automation/
├── Dockerfile
├── docker-compose.yml
├── requirements.txt
├── .env.example              # Configuration template
├── .gitignore
├── employees_example.csv     # Example CSV
├── data/                     # Input CSVs and output logs (gitignored)
├── agents/
│   └── azure_ad_agent.py     # Main agent — Claude loop + tools
└── tools/
    └── azure_tools.py        # Microsoft Graph API calls
```

---

## Troubleshooting

| Error | Cause | Solution |
|---|---|---|
| `credit balance is too low` | No Anthropic credits | Add credits at console.anthropic.com |
| `Error retrieving token` | Wrong Azure credentials | Check values in `.env` |
| `email is required for offboarding` | Malformed CSV | Add the user's email in the offboarding row |
| `missing columns` | Incorrect CSV headers | Verify all 7 required columns are present |
| `No M365 license found` | No licenses in tenant | Purchase licenses in the Microsoft 365 portal |

---

## Tech Stack

- **Python 3.12**
- **Claude Sonnet** (Anthropic) — agent reasoning engine
- **Microsoft Graph API** — Azure AD and M365 integration
- **MSAL** — Azure authentication
- **Docker** — packaging and distribution

---

## Roadmap

- [x] Azure AD Agent — Onboarding/Offboarding
- [ ] AWS IAM Agent — Onboarding/Offboarding
- [ ] Multi-agent orchestrator (Azure + AWS in parallel)

---

## License

MIT
