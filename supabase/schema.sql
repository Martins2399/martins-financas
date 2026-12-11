-- =====================================================================
-- MARTINS FINANÇAS  |  Martins Tecnologia
-- Cole este arquivo INTEIRO em: Supabase > SQL Editor > New query > Run
-- Pode rodar de novo sem medo (é idempotente).
-- =====================================================================

-- ---------- TABELAS ----------------------------------------------------
create table if not exists public.incomes (
  id              uuid primary key default gen_random_uuid(),
  user_id         uuid not null references auth.users(id) on delete cascade,
  month           text not null check (month ~ '^\d{4}-\d{2}$'),
  salary          numeric(12,2) not null default 0,
  extra_income    numeric(12,2) not null default 0,
  extra_label     text not null default 'Renda Extra',
  savings_goal    numeric(12,2) not null default 0,
  investment_goal numeric(12,2) not null default 10000,
  created_at      timestamptz not null default now(),
  unique (user_id, month)
);

create table if not exists public.bills (
  id             uuid primary key default gen_random_uuid(),
  user_id        uuid not null references auth.users(id) on delete cascade,
  month          text not null check (month ~ '^\d{4}-\d{2}$'),
  name           text not null,
  amount         numeric(12,2) not null default 0,
  due_day        int  not null check (due_day between 1 and 31),
  payment_method text not null default 'Boleto',
  confirmed      boolean not null default false,
  is_recurring   boolean not null default true,
  notes          text not null default '',
  created_at     timestamptz not null default now()
);

create table if not exists public.card_forecasts (
  id             uuid primary key default gen_random_uuid(),
  user_id        uuid not null references auth.users(id) on delete cascade,
  month          text not null check (month ~ '^\d{4}-\d{2}$'),
  label          text not null,
  amount         numeric(12,2) not null default 0,
  reference_note text not null default '',
  created_at     timestamptz not null default now(),
  unique (user_id, month)
);

create table if not exists public.investments (
  id            uuid primary key default gen_random_uuid(),
  user_id       uuid not null references auth.users(id) on delete cascade,
  label         text not null,
  amount        numeric(12,2) not null check (amount > 0),
  category      text not null default 'Reserva',
  invested_date date not null default current_date,
  notes         text not null default '',
  created_at    timestamptz not null default now()
);

create index if not exists bills_user_month_idx on public.bills (user_id, month);
create index if not exists inv_user_idx         on public.investments (user_id);

-- ---------- ADMINS MASTER ---------------------------------------------
-- Lista de e-mails que podem VER os dados de todos os usuários.
create table if not exists public.master_admins (email text primary key);
alter table public.master_admins enable row level security;  -- sem policy = ninguém acessa pela API

create or replace function public.is_master()
returns boolean
language sql stable security definer
set search_path = public
as $$
  select exists (
    select 1 from public.master_admins
    where lower(email) = lower(coalesce(auth.jwt() ->> 'email', ''))
  );
$$;

-- >>> TROQUE pelo SEU e-mail (o mesmo do MASTER_ADMIN_EMAILS no .env) <<<
insert into public.master_admins (email) values ('seu-email@exemplo.com')
on conflict do nothing;

-- ---------- SEGURANÇA (RLS): cada um só vê o que é seu ----------------
do $$
declare t text;
begin
  foreach t in array array['incomes','bills','card_forecasts','investments'] loop
    execute format('alter table public.%I enable row level security', t);
    execute format('drop policy if exists "dono_total" on public.%I', t);
    execute format('drop policy if exists "master_le"  on public.%I', t);
    execute format($p$create policy "dono_total" on public.%I
                      for all to authenticated
                      using (user_id = auth.uid())
                      with check (user_id = auth.uid())$p$, t);
    execute format($p$create policy "master_le" on public.%I
                      for select to authenticated
                      using (public.is_master())$p$, t);
  end loop;
end $$;
```[cite: 4]

---

## 3. Backend — `main.py`

```python
from datetime import date
from io import BytesIO
import os
from pathlib import Path
from typing import Optional

from dotenv import load_dotenv
from fastapi import Cookie, FastAPI, File, HTTPException, Query, Request, Response, UploadFile
from fastapi.responses import FileResponse, JSONResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from pydantic import BaseModel, Field
from supabase import Client, create_client

load_dotenv()

SUPABASE_URL = os.getenv("SUPABASE_URL", "").strip()
SUPABASE_KEY = os.getenv("SUPABASE_KEY", "").strip()
MASTER_EMAILS = {
    e.strip().lower()
    for e in os.getenv("MASTER_ADMIN_EMAILS", "").split(",")
    if e.strip()
}

if not SUPABASE_URL or not SUPABASE_KEY:
    raise RuntimeError("Configure SUPABASE_URL e SUPABASE_KEY no arquivo .env")

BASE_DIR = Path(__file__).resolve().parent
STATIC_DIR = BASE_DIR / "static"
APP_NAME = "Martins Finanças"

app = FastAPI(title=APP_NAME)
app.mount("/static", StaticFiles(directory=STATIC_DIR), name="static")

MONTH_NAMES_PT = {
    "JANEIRO": 1, "FEVEREIRO": 2, "MARCO": 3, "MARÇO": 3, "ABRIL": 4,
    "MAIO": 5, "JUNHO": 6, "JULHO": 7, "AGOSTO": 8, "SETEMBRO": 9,
    "OUTUBRO": 10, "NOVEMBRO": 11, "DEZEMBRO": 12,
}


SW_JS = """self.addEventListener("install", () => self.skipWaiting());
self.addEventListener("activate", (e) => e.waitUntil(self.clients.claim()));
self.addEventListener("fetch", (e) => {
  if (e.request.url.includes("/api/")) return;
  e.respondWith(fetch(e.request).catch(() => caches.match(e.request)));
});
"""


class AuthPayload(BaseModel):
    email: str
    password: str = Field(min_length=6)


class IncomePayload(BaseModel):
    month: str = Field(pattern=r"^\d{4}-\d{2}$")
    salary: float = Field(ge=0)
    extra_income: float = Field(ge=0, default=0)
    extra_label: str = Field(default="Renda Extra", max_length=60)
    savings_goal: float = Field(ge=0, default=0)
    investment_goal: float = Field(ge=0, default=10000)


class BillPayload(BaseModel):
    month: str = Field(pattern=r"^\d{4}-\d{2}$")
    name: str = Field(min_length=1, max_length=120)
    amount: float = Field(ge=0)
    due_day: int = Field(ge=1, le=31)
    payment_method: str = Field(default="Boleto", max_length=40)
    confirmed: bool = False
    is_recurring: bool = True
    notes: str = ""


class CardForecastPayload(BaseModel):
    month: str = Field(pattern=r"^\d{4}-\d{2}$")
    label: str = Field(min_length=1, max_length=40)
    amount: float = Field(ge=0)
    reference_note: str = ""


class InvestmentPayload(BaseModel):
    label: str = Field(min_length=1, max_length=100)
    amount: float = Field(gt=0)
    category: str = Field(default="Reserva", max_length=50)
    invested_date: str
    notes: str = ""


def is_master_user(email: Optional[str]) -> bool:
    if not email:
        return False
    return email.strip().lower() in MASTER_EMAILS


def set_cookies(request: Request, response: Response, access_token: str, refresh_token: Optional[str]):
    is_https = request.headers.get("x-forwarded-proto", request.url.scheme) == "https"
    opts = dict(httponly=True, secure=is_https, samesite="lax", max_age=60 * 60 * 24 * 30)
    response.set_cookie(key="access_token", value=access_token, **opts)
    if refresh_token:
        response.set_cookie(key="refresh_token", value=refresh_token, **opts)


def get_session(
    request: Request,
    access_token: Optional[str],
    refresh_token: Optional[str] = None,
    response: Optional[Response] = None,
):
    if not access_token and not refresh_token:
        raise HTTPException(status_code=401, detail="Faça login para continuar.")
    client: Client = create_client(SUPABASE_URL, SUPABASE_KEY)

    if access_token:
        try:
            u = client.auth.get_user(access_token)
            if u and u.user:
                client.postgrest.auth(access_token)
                return client, u.user
        except Exception:
            pass

    if refresh_token:
        try:
            ref = client.auth.refresh_session(refresh_token)
            if ref and ref.session and ref.user:
                if response is not None:
                    set_cookies(request, response, ref.session.access_token, ref.session.refresh_token)
                client.postgrest.auth(ref.session.access_token)
                return client, ref.user
        except Exception:
            pass

    raise HTTPException(status_code=401, detail="Sessão expirada. Entre novamente.")


def norm_month(m: Optional[str]) -> str:
    if not m:
        t = date.today()
        return f"{t.year:04d}-{t.month:02d}"
    return m


def prev_month(m: str) -> str:
    y, mo = map(int, m.split("-"))
    return f"{y - 1:04d}-12" if mo == 1 else f"{y:04d}-{mo - 1:02d}"


def fmt_brl(v: float) -> str:
    return "R$ " + f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


@app.get("/")
def home():
    return FileResponse(BASE_DIR / "index.html", media_type="text/html; charset=utf-8", headers={"Cache-Control": "no-cache"})


@app.get("/health")
def health():
    return {"status": "ok"}


@app.get("/manifest.json")
def manifest():
    return JSONResponse(
        {
            "name": "Martins Finanças",
            "short_name": "Finanças",
            "description": "Controle financeiro pessoal by Martins Tecnologia",
            "start_url": "/",
            "scope": "/",
            "display": "standalone",
            "orientation": "portrait",
            "lang": "pt-BR",
            "background_color": "#070b14",
            "theme_color": "#070b14",
            "icons": [
                {"src": "/static/icon-192.png", "sizes": "192x192", "type": "image/png", "purpose": "any"},
                {"src": "/static/icon-512.png", "sizes": "512x512", "type": "image/png", "purpose": "any"},
                {"src": "/static/icon-maskable-512.png", "sizes": "512x512", "type": "image/png", "purpose": "maskable"},
            ],
        },
        media_type="application/manifest+json",
        headers={"Cache-Control": "no-cache"},
    )


@app.get("/sw.js")
def sw():
    return Response(content=SW_JS, media_type="application/javascript", headers={"Cache-Control": "no-cache"})


@app.get("/apple-touch-icon.png")
def apple_icon():
    return FileResponse(STATIC_DIR / "apple-touch-icon.png", media_type="image/png", headers={"Cache-Control": "public, max-age=86400"})


@app.get("/favicon.ico")
@app.get("/icon.png")
def favicon():
    return FileResponse(STATIC_DIR / "favicon-32.png", media_type="image/png", headers={"Cache-Control": "public, max-age=86400"})


@app.post("/api/auth/register")
def register(payload: AuthPayload, request: Request, response: Response):
    client = create_client(SUPABASE_URL, SUPABASE_KEY)
    try:
        res = client.auth.sign_up({"email": payload.email.strip(), "password": payload.password})
        if not res.user:
            raise HTTPException(status_code=400, detail="Não foi possível criar a conta.")
        if res.session:
            set_cookies(request, response, res.session.access_token, res.session.refresh_token)
            return {"status": "ok", "logged_in": True, "email": res.user.email}
        return {"status": "ok", "logged_in": False, "message": "Confirme seu e-mail para entrar."}
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"Erro ao cadastrar: {e}")


@app.post("/api/auth/login")
def login(payload: AuthPayload, request: Request, response: Response):
    client = create_client(SUPABASE_URL, SUPABASE_KEY)
    try:
        res = client.auth.sign_in_with_password({"email": payload.email.strip(), "password": payload.password})
        if not res.session or not res.user:
            raise HTTPException(status_code=401, detail="E-mail ou senha incorretos.")
        set_cookies(request, response, res.session.access_token, res.session.refresh_token)
        return {"status": "ok", "email": res.user.email}
    except HTTPException:
        raise
    except Exception:
        raise HTTPException(status_code=401, detail="E-mail ou senha incorretos.")


@app.post("/api/auth/logout")
def logout(response: Response):
    response.delete_cookie("access_token")
    response.delete_cookie("refresh_token")
    return {"status": "ok"}


@app.get("/api/auth/me")
def me(request: Request, response: Response, access_token: Optional[str] = Cookie(default=None), refresh_token: Optional[str] = Cookie(default=None)):
    _, user = get_session(request, access_token, refresh_token, response)
    return {"id": user.id, "email": user.email, "is_master": is_master_user(user.email)}


@app.get("/api/overview")
def overview(
    request: Request,
    response: Response,
    month: Optional[str] = Query(default=None),
    target_user_id: Optional[str] = Query(default=None),
    access_token: Optional[str] = Cookie(default=None),
    refresh_token: Optional[str] = Cookie(default=None),
):
    client, user = get_session(request, access_token, refresh_token, response)
    master = is_master_user(user.email)
    mkey = norm_month(month)

    inc_q = client.table("incomes").select("*").eq("month", mkey)
    bills_q = client.table("bills").select("*").eq("month", mkey).order("due_day").order("name")
    fc_q = client.table("card_forecasts").select("*").order("month")
    inv_q = client.table("investments").select("*").order("invested_date", desc=True).order("created_at", desc=True)

    if master and target_user_id:
        inc_q = inc_q.eq("user_id", target_user_id)
        bills_q = bills_q.eq("user_id", target_user_id)
        fc_q = fc_q.eq("user_id", target_user_id)
        inv_q = inv_q.eq("user_id", target_user_id)
    elif not master:
        inc_q = inc_q.eq("user_id", user.id)
        bills_q = bills_q.eq("user_id", user.id)
        fc_q = fc_q.eq("user_id", user.id)
        inv_q = inv_q.eq("user_id", user.id)

    inc_rows = inc_q.limit(1).execute().data or []
    inc = inc_rows[0] if inc_rows else {}
    salary = float(inc.get("salary", 0.0))
    extra = float(inc.get("extra_income", 0.0))
    extra_label = inc.get("extra_label", "Renda Extra")
    sav_goal = float(inc.get("savings_goal", 0.0))
    inv_goal = float(inc.get("investment_goal", 10000.0))
    total_income = round(salary + extra, 2)

    bills = bills_q.execute().data or []
    total_bills = paid_total = pending_total = overdue_total = 0.0
    paid_count = overdue_count = soon_count = 0
    by_method, enriched = {}, []
    today = date.today()
    sy, sm = map(int, mkey.split("-"))

    for b in bills:
        val = float(b["amount"])
        total_bills += val
        if b["confirmed"]:
            paid_total += val
            paid_count += 1
            st = "pago"
        else:
            pending_total += val
            if (sy, sm) < (today.year, today.month) or ((sy, sm) == (today.year, today.month) and b["due_day"] < today.day):
                st = "vencido"
                overdue_count += 1
                overdue_total += val
            elif (sy, sm) == (today.year, today.month) and b["due_day"] == today.day:
                st = "hoje"
                soon_count += 1
            elif (sy, sm) == (today.year, today.month) and b["due_day"] <= today.day + 3:
                st = "proximo"
                soon_count += 1
            else:
                st = "aberto"
        pm = b["payment_method"] or "Outros"
        by_method[pm] = round(by_method.get(pm, 0.0) + val, 2)
        enriched.append({**b, "amount": val, "due_status": st})

    saldo = round(total_income - total_bills, 2)
    comp = round((total_bills / total_income) * 100, 1) if total_income > 0 else (100.0 if total_bills > 0 else 0.0)
    paid_pct = round((paid_total / total_bills) * 100, 1) if total_bills > 0 else 0.0

    forecasts = [{**c, "amount": float(c["amount"])} for c in (fc_q.execute().data or [])]
    invs = [{**i, "amount": float(i["amount"])} for i in (inv_q.execute().data or [])]
    total_inv = round(sum(i["amount"] for i in invs), 2)
    inv_pct = round(min((total_inv / inv_goal) * 100, 100.0), 1) if inv_goal > 0 else 0.0

    inv_cat = {}
    for i in invs:
        c = i.get("category") or "Reserva"
        inv_cat[c] = round(inv_cat.get(c, 0.0) + i["amount"], 2)

    known_users = []
    if master:
        seen = {}
        for row in bills + invs + inc_rows:
            uid = row.get("user_id")
            if uid and uid not in seen:
                seen[uid] = uid
        known_users = [{"id": uid, "label": f"Usuário {uid[:8]}..."} for uid in seen]

    alerts = []
    if overdue_count:
        alerts.append({"level": "danger", "title": f"{overdue_count} conta(s) vencida(s)", "detail": f"Em atraso: {fmt_brl(overdue_total)}."})
    if soon_count:
        alerts.append({"level": "warn", "title": f"{soon_count} conta(s) vencendo em breve", "detail": "Vence hoje ou nos próximos 3 dias."})
    if total_income == 0 and total_bills == 0:
        alerts.append({"level": "info", "title": "Configure seu mês", "detail": "Informe seu salário ou importe sua planilha na aba Planilha."})
    elif total_income == 0:
        alerts.append({"level": "warn", "title": "Salário não informado", "detail": "Toque em Salário e Metas para calcular o Saldo Livre."})
    elif saldo < 0:
        alerts.append({"level": "danger", "title": "Gasto excessivo / Orçamento no vermelho", "detail": f"Contas superam a renda em {fmt_brl(abs(saldo))}."})
    elif comp <= 65:
        alerts.append({"level": "ok", "title": f"Mês equilibrado ({comp}% comprometido)", "detail": f"Sobra livre de {fmt_brl(saldo)}."})
    elif comp <= 85:
        alerts.append({"level": "warn", "title": f"Atenção a gasto excessivo ({comp}% comprometido)", "detail": "Evite novas parcelas neste mês."})
    else:
        alerts.append({"level": "danger", "title": f"Gasto excessivo ({comp}% comprometido)", "detail": "Mais de 85% da renda comprometida com contas."})

    if sav_goal > 0 and total_income > 0:
        if saldo >= sav_goal:
            alerts.append({"level": "ok", "title": "Meta de economia batida!", "detail": f"Saldo livre acima da meta de {fmt_brl(sav_goal)}."})
        else:
            alerts.append({"level": "warn", "title": "Meta de economia pendente", "detail": f"Faltam {fmt_brl(round(sav_goal - saldo, 2))} para atingir {fmt_brl(sav_goal)}."})

    if len(forecasts) >= 2:
        idx = next((i for i, f in enumerate(forecasts) if f["month"] == mkey), len(forecasts) - 2)
        idx = min(idx, len(forecasts) - 2)
        c1, c2 = forecasts[idx], forecasts[idx + 1]
        if c1["amount"] > 0:
            diff = round(c2["amount"] - c1["amount"], 2)
            pct = round((diff / c1["amount"]) * 100, 1)
            if diff > 0:
                alerts.append({"level": "warn", "title": f"Cartão sobe +{pct}% em {c2['label']}", "detail": f"De {fmt_brl(c1['amount'])} para {fmt_brl(c2['amount'])}."})
            elif diff < 0:
                alerts.append({"level": "ok", "title": f"Cartão cai {pct}% em {c2['label']}", "detail": f"De {fmt_brl(c1['amount'])} para {fmt_brl(c2['amount'])}."})

    if enriched and paid_count == len(enriched):
        alerts.append({"level": "ok", "title": "Todas as contas do mês estão pagas!", "detail": f"{paid_count} de {paid_count} confirmadas."})

    return {
        "month": mkey,
        "user_email": user.email,
        "is_master": master,
        "known_users": known_users,
        "selected_target_user_id": target_user_id or "",
        "income": {"salary": round(salary, 2), "extra_income": round(extra, 2), "extra_label": extra_label, "savings_goal": round(sav_goal, 2), "investment_goal": round(inv_goal, 2), "total": total_income},
        "summary": {"total_bills": round(total_bills, 2), "paid_total": round(paid_total, 2), "pending_total": round(pending_total, 2), "paid_count": paid_count, "total_count": len(enriched), "paid_pct": paid_pct, "saldo_livre": saldo, "comprometimento": comp, "total_invested": total_inv, "inv_goal_pct": inv_pct},
        "alerts": alerts,
        "by_payment_method": [{"method": k, "total": v} for k, v in sorted(by_method.items(), key=lambda x: x[1], reverse=True)],
        "bills": enriched,
        "card_forecasts": forecasts,
        "investments": invs,
        "investments_by_category": [{"category": k, "total": v} for k, v in sorted(inv_cat.items(), key=lambda x: x[1], reverse=True)],
    }


@app.put("/api/income")
def save_income(payload: IncomePayload, request: Request, response: Response, access_token: Optional[str] = Cookie(default=None), refresh_token: Optional[str] = Cookie(default=None)):
    client, user = get_session(request, access_token, refresh_token, response)
    full = {"user_id": user.id, "month": payload.month, "salary": round(payload.salary, 2), "extra_income": round(payload.extra_income, 2), "extra_label": payload.extra_label.strip() or "Renda Extra", "savings_goal": round(payload.savings_goal, 2), "investment_goal": round(payload.investment_goal, 2)}
    res = client.table("incomes").upsert(full, on_conflict="user_id,month").execute()
    return {"status": "ok", "data": res.data}


@app.post("/api/bills")
def create_bill(payload: BillPayload, request: Request, response: Response, access_token: Optional[str] = Cookie(default=None), refresh_token: Optional[str] = Cookie(default=None)):
    client, user = get_session(request, access_token, refresh_token, response)
    row = {"user_id": user.id, "month": payload.month, "name": payload.name.strip(), "amount": round(payload.amount, 2), "due_day": payload.due_day, "payment_method": payload.payment_method.strip() or "Boleto", "confirmed": payload.confirmed, "is_recurring": payload.is_recurring, "notes": payload.notes.strip()}
    return {"status": "ok", "data": client.table("bills").insert(row).execute().data}


@app.put("/api/bills/{bill_id}")
def update_bill(bill_id: str, payload: BillPayload, request: Request, response: Response, access_token: Optional[str] = Cookie(default=None), refresh_token: Optional[str] = Cookie(default=None)):
    client, user = get_session(request, access_token, refresh_token, response)
    row = {"month": payload.month, "name": payload.name.strip(), "amount": round(payload.amount, 2), "due_day": payload.due_day, "payment_method": payload.payment_method.strip() or "Boleto", "confirmed": payload.confirmed, "is_recurring": payload.is_recurring, "notes": payload.notes.strip()}
    return {"status": "ok", "data": client.table("bills").update(row).eq("id", bill_id).eq("user_id", user.id).execute().data}


@app.patch("/api/bills/{bill_id}/toggle")
def toggle_bill(bill_id: str, request: Request, response: Response, access_token: Optional[str] = Cookie(default=None), refresh_token: Optional[str] = Cookie(default=None)):
    client, user = get_session(request, access_token, refresh_token, response)
    cur = client.table("bills").select("confirmed").eq("id", bill_id).eq("user_id", user.id).limit(1).execute().data
    if not cur:
        raise HTTPException(status_code=404, detail="Conta não encontrada.")
    nv = not bool(cur[0]["confirmed"])
    client.table("bills").update({"confirmed": nv}).eq("id", bill_id).eq("user_id", user.id).execute()
    return {"status": "ok", "confirmed": nv}


@app.delete("/api/bills/{bill_id}")
def delete_bill(bill_id: str, request: Request, response: Response, access_token: Optional[str] = Cookie(default=None), refresh_token: Optional[str] = Cookie(default=None)):
    client, user = get_session(request, access_token, refresh_token, response)
    client.table("bills").delete().eq("id", bill_id).eq("user_id", user.id).execute()
    return {"status": "ok"}


@app.post("/api/bills/copy-previous")
def copy_prev_bills(request: Request, response: Response, month: str = Query(..., pattern=r"^\d{4}-\d{2}$"), access_token: Optional[str] = Cookie(default=None), refresh_token: Optional[str] = Cookie(default=None)):
    client, user = get_session(request, access_token, refresh_token, response)
    pm = prev_month(month)
    prev_rows = client.table("bills").select("*").eq("month", pm).eq("is_recurring", True).eq("user_id", user.id).execute().data or []
    if not prev_rows:
        raise HTTPException(status_code=404, detail=f"Nenhuma conta fixa em {pm}.")
    cur = client.table("bills").select("name,due_day").eq("month", month).eq("user_id", user.id).execute().data or []
    keys = {(e["name"].strip().lower(), int(e["due_day"])) for e in cur}
    add = [{"user_id": user.id, "month": month, "name": b["name"], "amount": b["amount"], "due_day": b["due_day"], "payment_method": b["payment_method"], "confirmed": False, "is_recurring": True, "notes": b.get("notes", "")} for b in prev_rows if (b["name"].strip().lower(), int(b["due_day"])) not in keys]
    if add:
        client.table("bills").insert(add).execute()
    return {"status": "ok", "copied": len(add)}


@app.post("/api/card-forecasts")
def save_forecast(payload: CardForecastPayload, request: Request, response: Response, access_token: Optional[str] = Cookie(default=None), refresh_token: Optional[str] = Cookie(default=None)):
    client, user = get_session(request, access_token, refresh_token, response)
    row = {"user_id": user.id, "month": payload.month, "label": payload.label.strip(), "amount": round(payload.amount, 2), "reference_note": payload.reference_note.strip()}
    return {"status": "ok", "data": client.table("card_forecasts").upsert(row, on_conflict="user_id,month").execute().data}


@app.delete("/api/card-forecasts/{fid}")
def del_forecast(fid: str, request: Request, response: Response, access_token: Optional[str] = Cookie(default=None), refresh_token: Optional[str] = Cookie(default=None)):
    client, user = get_session(request, access_token, refresh_token, response)
    client.table("card_forecasts").delete().eq("id", fid).eq("user_id", user.id).execute()
    return {"status": "ok"}


@app.post("/api/investments")
def create_inv(payload: InvestmentPayload, request: Request, response: Response, access_token: Optional[str] = Cookie(default=None), refresh_token: Optional[str] = Cookie(default=None)):
    client, user = get_session(request, access_token, refresh_token, response)
    row = {"user_id": user.id, "label": payload.label.strip(), "amount": round(payload.amount, 2), "category": payload.category.strip() or "Reserva", "invested_date": payload.invested_date, "notes": payload.notes.strip()}
    return {"status": "ok", "data": client.table("investments").insert(row).execute().data}


@app.put("/api/investments/{iid}")
def update_inv(iid: str, payload: InvestmentPayload, request: Request, response: Response, access_token: Optional[str] = Cookie(default=None), refresh_token: Optional[str] = Cookie(default=None)):
    client, user = get_session(request, access_token, refresh_token, response)
    row = {"label": payload.label.strip(), "amount": round(payload.amount, 2), "category": payload.category.strip() or "Reserva", "invested_date": payload.invested_date, "notes": payload.notes.strip()}
    return {"status": "ok", "data": client.table("investments").update(row).eq("id", iid).eq("user_id", user.id).execute().data}


@app.delete("/api/investments/{iid}")
def del_inv(iid: str, request: Request, response: Response, access_token: Optional[str] = Cookie(default=None), refresh_token: Optional[str] = Cookie(default=None)):
    client, user = get_session(request, access_token, refresh_token, response)
    client.table("investments").delete().eq("id", iid).eq("user_id", user.id).execute()
    return {"status": "ok"}


@app.post("/api/import-excel")
async def import_excel(request: Request, response: Response, month: str = Query(..., pattern=r"^\d{4}-\d{2}$"), file: UploadFile = File(...), access_token: Optional[str] = Cookie(default=None), refresh_token: Optional[str] = Cookie(default=None)):
    client, user = get_session(request, access_token, refresh_token, response)
    if not file.filename.lower().endswith(".xlsx"):
        raise HTTPException(status_code=400, detail="Envie um arquivo .xlsx válido.")
    wb = load_workbook(BytesIO(await file.read()), data_only=True)
    ib = ifc = ii = 0

    if "GASTOS" in wb.sheetnames:
        ws = wb["GASTOS"]
        cur = client.table("bills").select("name,due_day").eq("month", month).eq("user_id", user.id).execute().data or []
        keys = {(e["name"].strip().lower(), int(e["due_day"])) for e in cur}
        add = []
        for r in range(3, ws.max_row + 1):
            it, v = ws.cell(r, 1).value, ws.cell(r, 2).value
            if not it or str(it).strip().upper() == "TOTAL":
                continue
            try:
                amt = round(float(v), 2)
            except (TypeError, ValueError):
                continue
            dr = ws.cell(r, 3).value
            dd = int(dr) if isinstance(dr, (int, float)) and 1 <= int(dr) <= 31 else 10
            name = str(it).strip()
            if (name.lower(), dd) in keys:
                continue
            conf = str(ws.cell(r, 5).value or "").strip().lower() in {"sim", "s", "ok", "pago", "x", "true", "1"}
            add.append({"user_id": user.id, "month": month, "name": name, "amount": amt, "due_day": dd, "payment_method": str(ws.cell(r, 4).value or "Boleto").strip(), "confirmed": conf, "is_recurring": True})
        if add:
            client.table("bills").insert(add).execute()
            ib = len(add)

        ref = str(ws.cell(3, 6).value or "").strip()
        cy, pmn = int(month.split("-")[0]), None
        for col in range(7, ws.max_column + 1):
            h, fv = ws.cell(2, col).value, ws.cell(3, col).value
            if not h or fv is None:
                continue
            hc = str(h).strip().upper()
            if hc in MONTH_NAMES_PT:
                mn = MONTH_NAMES_PT[hc]
                if pmn is not None and mn < pmn:
                    cy += 1
                pmn = mn
                try:
                    amt = round(float(fv), 2)
                except (TypeError, ValueError):
                    continue
                client.table("card_forecasts").upsert({"user_id": user.id, "month": f"{cy:04d}-{mn:02d}", "label": str(h).strip().capitalize(), "amount": amt, "reference_note": ref}, on_conflict="user_id,month").execute()
                ifc += 1

    if "INVESTIMENTOS" in wb.sheetnames:
        ws_i = wb["INVESTIMENTOS"]
        cur_i = client.table("investments").select("label,amount").eq("user_id", user.id).execute().data or []
        ik = {(e["label"].strip().lower(), round(float(e["amount"]), 2)) for e in cur_i}
        add_i, today_s = [], date.today().isoformat()
        for r in range(2, ws_i.max_row + 1):
            lb, v = ws_i.cell(r, 1).value, ws_i.cell(r, 2).value
            if not lb or str(lb).strip().upper() == "TOTAL":
                continue
            try:
                amt = round(float(v), 2)
            except (TypeError, ValueError):
                continue
            lbs = str(lb).strip()
            if amt <= 0 or (lbs.lower(), amt) in ik:
                continue
            cat = "Empréstimo" if "empr" in lbs.lower() else ("13º / Bônus" if "13" in lbs else "Reserva")
            add_i.append({"user_id": user.id, "label": lbs, "amount": amt, "category": cat, "invested_date": today_s})
        if add_i:
            client.table("investments").insert(add_i).execute()
            ii = len(add_i)

    return {"status": "ok", "imported_bills": ib, "imported_forecasts": ifc, "imported_investments": ii}


@app.get("/api/export-excel")
def export_excel(request: Request, month: Optional[str] = Query(default=None), target_user_id: Optional[str] = Query(default=None), access_token: Optional[str] = Cookie(default=None), refresh_token: Optional[str] = Cookie(default=None)):
    data = overview(request=request, response=Response(), month=month, target_user_id=target_user_id, access_token=access_token, refresh_token=refresh_token)
    wb = Workbook()
    fill, font = PatternFill("solid", fgColor="0F172A"), Font(bold=True, color="FFFFFF")

    ws1 = wb.active
    ws1.title = "GASTOS"
    ws1.append([f"PLANEJAMENTO MENSAL ({data['month']})"])
    ws1["A1"].font = Font(bold=True, size=13)
    ws1.append(["SALÁRIO", data["income"]["salary"], data["income"]["extra_label"].upper(), data["income"]["extra_income"], "SALDO LIVRE", data["summary"]["saldo_livre"]])
    ws1.append([])
    ws1.append(["ITENS", "VALOR", "DATA VENC.", "FORMA DE PAGAMENTO", "CONFIRMADO"])
    for c in range(1, 6):
        cell = ws1.cell(4, c)
        cell.fill, cell.font, cell.alignment = fill, font, Alignment(horizontal="center")
    for b in data["bills"]:
        ws1.append([b["name"], b["amount"], b["due_day"], b["payment_method"], "SIM" if b["confirmed"] else "NÃO"])
    ws1.append(["TOTAL", data["summary"]["total_bills"]])

    ws2 = wb.create_sheet("INVESTIMENTOS")
    ws2.append(["MÊS / ORIGEM", "VALOR", "CATEGORIA", "DATA"])
    for c in range(1, 5):
        ws2.cell(1, c).fill, ws2.cell(1, c).font = fill, font
    for inv in data["investments"]:
        ws2.append([inv["label"], inv["amount"], inv["category"], inv["invested_date"]])
    ws2.append(["TOTAL", data["summary"]["total_invested"]])

    out = BytesIO()
    wb.save(out)
    out.seek(0)
    return StreamingResponse(out, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", headers={"Content-Disposition": f'attachment; filename="PLANEJAMENTO_{data["month"]}.xlsx"'})
```[cite: 4]

---

## 4. Interface PWA — `index.html`

```html
<!DOCTYPE html>
<html lang="pt-BR">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0, viewport-fit=cover" />
  <title>Martins Finanças</title>
  <link rel="manifest" href="/manifest.json" />
  <meta name="theme-color" content="#070b14" />
  <meta name="mobile-web-app-capable" content="yes" />
  <meta name="apple-mobile-web-app-capable" content="yes" />
  <meta name="apple-mobile-web-app-status-bar-style" content="black-translucent" />
  <meta name="apple-mobile-web-app-title" content="Finanças" />
  <link rel="icon" type="image/png" sizes="32x32" href="/static/favicon-32.png" />
  <link rel="apple-touch-icon" sizes="180x180" href="/apple-touch-icon.png" />
  <script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.3/dist/chart.umd.min.js"></script>
  <style>
    :root{--bg:#070b14;--surface:#0f172a;--s2:#162033;--b:rgba(148,163,184,.16);--txt:#f8fafc;--mut:#94a3b8;--acc:#6366f1;--blu:#3b82f6;--grn:#10b981;--red:#f43f5e;--wrn:#f59e0b;--cyn:#22d3ee;--r:18px}
    *{box-sizing:border-box;margin:0;padding:0;font-family:-apple-system,BlinkMacSystemFont,"SF Pro Display","Segoe UI",Roboto,sans-serif;-webkit-tap-highlight-color:transparent}
    body{background:radial-gradient(circle at top right,#172554 0%,var(--bg) 42%);background-attachment:fixed;color:var(--txt);min-height:100vh;padding-bottom:calc(86px + env(safe-area-inset-bottom))}
    .hidden{display:none!important}.muted{color:var(--mut)}.small{font-size:.85rem;line-height:1.4}.tiny{font-size:.75rem}.eyebrow{font-size:.7rem;text-transform:uppercase;letter-spacing:.08em;color:var(--mut);font-weight:700}
    .text-green{color:var(--grn)}.text-red{color:var(--red)}.text-warn{color:var(--wrn)}.text-cyan{color:var(--cyn)}
    .glass{background:rgba(15,23,42,.82);backdrop-filter:blur(18px);-webkit-backdrop-filter:blur(18px);border:1px solid var(--b)}
    .auth-wrap{min-height:100vh;display:flex;align-items:center;justify-content:center;padding:20px}
    .auth-card{width:100%;max-width:400px;border-radius:24px;padding:28px 24px;text-align:center}
    .orb{width:58px;height:58px;margin:0 auto 12px;border-radius:18px;background:linear-gradient(135deg,var(--acc),var(--cyn));display:grid;place-items:center;font-weight:900;font-size:1.35rem;box-shadow:0 10px 28px rgba(99,102,241,.35)}
    .seg{display:grid;grid-template-columns:1fr 1fr;gap:6px;background:rgba(255,255,255,.05);padding:4px;border-radius:12px;margin:16px 0}
    .seg button{background:transparent;border:none;color:var(--mut);padding:10px;border-radius:9px;font-weight:700;cursor:pointer}.seg button.active{background:var(--acc);color:#fff}
    form{display:flex;flex-direction:column;gap:11px;text-align:left}label{display:flex;flex-direction:column;gap:5px;font-size:.83rem;color:var(--mut)}
    label.chk{flex-direction:row;align-items:center;gap:10px;color:var(--txt);cursor:pointer}label.chk input{width:18px;height:18px;accent-color:var(--grn)}
    input,select{background:var(--s2);color:var(--txt);border:1px solid var(--b);border-radius:12px;padding:11px 12px;font-size:.95rem;outline:none}input:focus,select:focus{border-color:var(--acc)}
    .btn-primary{background:linear-gradient(135deg,var(--acc),var(--blu));color:#fff;border:none;padding:11px 15px;border-radius:12px;font-weight:700;cursor:pointer;font-size:.88rem}
    .btn-soft{background:rgba(255,255,255,.07);color:var(--txt);border:1px solid var(--b);padding:8px 12px;border-radius:11px;font-weight:600;cursor:pointer;font-size:.82rem}
    .btn-danger{background:rgba(244,63,94,.14);color:#fda4af;border:1px solid rgba(244,63,94,.35);padding:11px 15px;border-radius:12px;font-weight:700;cursor:pointer}
    .full{width:100%}.row-2{display:grid;grid-template-columns:1fr 1fr;gap:10px}.btn-group{display:flex;gap:8px;flex-wrap:wrap}.form-msg{font-size:.83rem;color:#fda4af;min-height:18px}
    .topbar{position:sticky;top:0;z-index:20;background:rgba(7,11,20,.86);backdrop-filter:blur(16px);border-bottom:1px solid var(--b);padding:calc(12px + env(safe-area-inset-top)) 14px 12px;display:flex;align-items:center;justify-content:space-between;gap:8px}
    .brand{display:flex;align-items:center;gap:9px;min-width:0}.mini-orb{width:34px;height:34px;border-radius:10px;background:linear-gradient(135deg,var(--acc),var(--cyn));display:grid;place-items:center;font-weight:900;font-size:.88rem;flex-shrink:0}
    .top-right{display:flex;align-items:center;gap:6px;flex-wrap:wrap}.month-pill{padding:7px 9px;border-radius:999px;font-size:.8rem;font-weight:600}
    .eye-btn{width:36px;height:36px;border-radius:50%;border:1px solid var(--b);background:var(--s2);color:var(--txt);cursor:pointer;display:grid;place-items:center;font-size:1rem}
    .container{max-width:960px;margin:0 auto;padding:14px;display:flex;flex-direction:column;gap:13px}.view{display:none;flex-direction:column;gap:13px}.view.active{display:flex}.stack{display:flex;flex-direction:column;gap:10px}
    .card{background:var(--surface);border:1px solid var(--b);border-radius:var(--r);padding:15px}.card h3{font-size:.96rem;margin-bottom:10px}
    .card-head{display:flex;justify-content:space-between;align-items:center;gap:10px;margin-bottom:10px}.card-head h3{margin-bottom:0}
    .alerts-stack{display:flex;flex-direction:column;gap:8px}.alert-card{border-radius:14px;padding:12px 14px;display:flex;align-items:flex-start;gap:10px;border:1px solid var(--b);background:var(--surface)}
    .alert-card.ok{background:rgba(16,185,129,.12);border-color:rgba(16,185,129,.38)}.alert-card.warn{background:rgba(245,158,11,.13);border-color:rgba(245,158,11,.4)}
    .alert-card.danger{background:rgba(244,63,94,.14);border-color:rgba(244,63,94,.42)}.alert-card.info{background:rgba(59,130,246,.13);border-color:rgba(59,130,246,.38)}
    .dot{width:10px;height:10px;border-radius:50%;margin-top:5px;flex-shrink:0}.ok .dot{background:var(--grn)}.warn .dot{background:var(--wrn)}.danger .dot{background:var(--red)}.info .dot{background:var(--blu)}
    .income-card{background:linear-gradient(135deg,rgba(99,102,241,.22),rgba(15,23,42,.92));border-color:rgba(99,102,241,.42)}.income-card h3{font-size:1.6rem;margin-top:2px}
    .income-split{display:grid;grid-template-columns:1fr 1fr;gap:9px;margin-top:11px}.mini-stat{background:rgba(7,11,20,.45);border:1px solid var(--b);border-radius:12px;padding:9px 11px;display:flex;flex-direction:column;gap:2px}
    .kpi-grid{display:grid;grid-template-columns:repeat(4,1fr);gap:10px}.kpi{display:flex;flex-direction:column;gap:4px}.kpi-val{font-size:1.18rem;font-weight:800}.hi-inv{border-color:rgba(34,211,238,.35);background:rgba(34,211,238,.06)}
    .track{width:100%;height:9px;background:var(--s2);border-radius:999px;overflow:hidden;margin-top:6px}.fill{height:100%;background:linear-gradient(90deg,var(--grn),var(--cyn));border-radius:999px;transition:width .35s ease}
    .charts-grid{display:grid;grid-template-columns:repeat(2,1fr);gap:12px}.chart-box{position:relative;height:215px}.bars-stack{display:flex;flex-direction:column;gap:10px}.bar-meta{display:flex;justify-content:space-between;font-size:.86rem}
    .filters{display:flex;gap:6px;flex-wrap:wrap;align-items:center}.chip{background:var(--surface);border:1px solid var(--b);color:var(--mut);padding:7px 12px;border-radius:999px;font-size:.8rem;font-weight:600;cursor:pointer}.chip.active{background:var(--acc);border-color:var(--acc);color:#fff}
    .bill-item{background:var(--surface);border:1px solid var(--b);border-radius:16px;padding:12px 13px;display:flex;justify-content:space-between;align-items:center;gap:10px}.bill-item.is-paid{opacity:.72;border-color:rgba(16,185,129,.3)}
    .bill-left{display:flex;align-items:center;gap:11px;min-width:0}.chk-btn{width:28px;height:28px;border-radius:50%;flex-shrink:0;border:2px solid var(--mut);background:transparent;color:#fff;display:grid;place-items:center;cursor:pointer;font-weight:900}.chk-btn.checked{background:var(--grn);border-color:var(--grn)}
    .bill-title{font-weight:700;font-size:.94rem}.bill-item.is-paid .bill-title{text-decoration:line-through}.tags{display:flex;gap:5px;flex-wrap:wrap;margin-top:4px}
    .tag{font-size:.71rem;padding:3px 8px;border-radius:999px;background:var(--s2);color:var(--mut);font-weight:600}.tag.pago{background:rgba(16,185,129,.18);color:#6ee7b7}.tag.vencido{background:rgba(244,63,94,.2);color:#fda4af}.tag.hoje,.tag.proximo{background:rgba(245,158,11,.2);color:#fcd34d}
    .bill-right{display:flex;flex-direction:column;align-items:flex-end;gap:5px;flex-shrink:0}.icon-btn{background:var(--s2);border:1px solid var(--b);color:var(--mut);border-radius:8px;padding:4px 8px;font-size:.75rem;cursor:pointer}
    .fc-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(130px,1fr));gap:9px;margin-top:8px}.fc-card{background:var(--s2);border:1px solid var(--b);border-radius:13px;padding:11px;display:flex;flex-direction:column;gap:3px;position:relative}
    .fc-del{position:absolute;top:7px;right:7px;background:transparent;border:none;color:var(--mut);cursor:pointer}
    .inv-hero{background:linear-gradient(135deg,rgba(34,211,238,.18),rgba(99,102,241,.18));border-color:rgba(34,211,238,.35)}.inv-hero h2{font-size:1.7rem;margin:3px 0}
    .bottom-nav{position:fixed;left:0;right:0;bottom:0;z-index:30;background:rgba(11,17,32,.94);backdrop-filter:blur(18px);border-top:1px solid var(--b);display:grid;grid-template-columns:repeat(4,1fr);padding:8px 6px calc(8px + env(safe-area-inset-bottom))}
    .nav-btn{background:transparent;border:none;color:var(--mut);display:flex;flex-direction:column;align-items:center;gap:4px;padding:6px;border-radius:12px;font-size:.72rem;font-weight:600;cursor:pointer}.nav-btn.active{color:#a5b4fc;background:rgba(99,102,241,.15)}
    .modal{position:fixed;inset:0;z-index:50;background:rgba(0,0,0,.74);display:flex;align-items:center;justify-content:center;padding:16px}.modal-card{width:100%;max-width:430px;border-radius:20px;padding:20px;max-height:92vh;overflow-y:auto}.modal-head{display:flex;justify-content:space-between;align-items:center;margin-bottom:13px}
    @media(max-width:760px){.kpi-grid{grid-template-columns:repeat(2,1fr)}.charts-grid{grid-template-columns:1fr}}
    img.orb{display:block;background:none;box-shadow:0 10px 28px rgba(99,102,241,.35);object-fit:cover}img.mini-orb{display:block;background:none;object-fit:cover}
    .by{margin-top:18px;font-size:.72rem;letter-spacing:.14em;text-transform:uppercase;color:var(--mut)}.by b{color:var(--cyn)}
  </style>
</head>
<body>
  <section id="auth-screen" class="auth-wrap hidden">
    <div class="auth-card glass">
      <img class="orb" src="/static/icon-192.png" alt="Martins Tecnologia" />
      <h1>Martins Finanças</h1>
      <p class="muted small">Dados isolados por usuário • iOS e Android</p>
      <div class="seg">
        <button id="tab-login" class="active" type="button">Entrar</button>
        <button id="tab-register" type="button">Criar conta</button>
      </div>
      <form id="auth-form">
        <label>E-mail<input type="email" id="auth-email" required placeholder="seu@email.com" /></label>
        <label>Senha (mínimo 6 caracteres)<input type="password" id="auth-password" required minlength="6" placeholder="••••••••" /></label>
        <p id="auth-msg" class="form-msg"></p>
        <button type="submit" id="auth-submit" class="btn-primary full">Entrar</button>
      </form>
      <p class="by">by <b>Martins</b> Tecnologia</p>
    </div>
  </section>

  <div id="app-shell" class="hidden">
    <header class="topbar">
      <div class="brand">
        <img class="mini-orb" src="/static/icon-192.png" alt="" />
        <div style="min-width:0">
          <h2 style="font-size:1.05rem">Martins Finanças</h2>
          <div id="user-email-label" class="muted tiny" style="overflow:hidden;text-overflow:ellipsis;white-space:nowrap"></div>
        </div>
      </div>
      <div class="top-right">
        <select id="master-user-select" class="month-pill hidden" aria-label="Filtrar usuário ADM Master"></select>
        <button id="btn-privacy" class="eye-btn" type="button" title="Ocultar/mostrar valores">👁️</button>
        <input type="month" id="month-picker" class="month-pill" aria-label="Mês" />
      </div>
    </header>

    <main class="container">
      <section id="view-dashboard" class="view active">
        <div id="alerts-box" class="alerts-stack"></div>
        <div class="card glass income-card">
          <div class="card-head">
            <div><span class="eyebrow">Renda do Mês</span><h3 id="inc-total">R$ 0,00</h3></div>
            <button id="btn-edit-income" class="btn-soft" type="button">Salário e Metas</button>
          </div>
          <div class="income-split">
            <div class="mini-stat"><span class="muted tiny">Salário Fixo</span><strong id="inc-salary">R$ 0,00</strong></div>
            <div class="mini-stat"><span id="inc-extra-lbl" class="muted tiny">Renda Extra</span><strong id="inc-extra">R$ 0,00</strong></div>
          </div>
        </div>
        <div class="kpi-grid">
          <div class="card kpi"><span class="muted tiny">Saldo Livre</span><strong id="kpi-saldo" class="kpi-val">R$ 0,00</strong><span class="tiny muted">Renda - Contas</span></div>
          <div class="card kpi"><span class="muted tiny">Total em Contas</span><strong id="kpi-contas" class="kpi-val text-red">R$ 0,00</strong><span id="kpi-contas-sub" class="tiny muted">0/0 pagas</span></div>
          <div class="card kpi"><span class="muted tiny">Falta Pagar</span><strong id="kpi-pendente" class="kpi-val text-warn">R$ 0,00</strong><span id="kpi-pago-sub" class="tiny muted">Pago: R$ 0,00</span></div>
          <div class="card kpi hi-inv"><span class="muted tiny">Investimentos</span><strong id="kpi-invest" class="kpi-val text-cyan">R$ 0,00</strong><span id="kpi-inv-sub" class="tiny muted">0% da meta</span></div>
        </div>
        <div class="card">
          <div class="card-head"><h3>Progresso das Contas Pagas</h3><strong id="paid-pct-lbl" class="text-green">0%</strong></div>
          <div class="track"><div id="paid-fill" class="fill" style="width:0%"></div></div>
        </div>
        <div class="charts-grid">
          <div class="card"><h3>Distribuição da Renda</h3><div class="chart-box"><canvas id="salaryChart"></canvas></div></div>
          <div class="card"><h3>Faturas do Cartão (Mês a Mês)</h3><div class="chart-box"><canvas id="cardChart"></canvas></div></div>
        </div>
        <div class="card"><h3>Contas por Forma de Pagamento</h3><div id="method-bars" class="bars-stack"></div></div>
      </section>

      <section id="view-bills" class="view">
        <div class="card-head" style="flex-wrap:wrap">
          <div><h3>Contas do Mês</h3><span id="bills-sub" class="muted tiny"></span></div>
          <div class="btn-group">
            <button id="btn-copy-prev" class="btn-soft" type="button">Copiar mês ant.</button>
            <button id="btn-new-bill" class="btn-primary" type="button">+ Conta</button>
          </div>
        </div>
        <div class="filters">
          <button class="chip active" data-filter="todas" type="button">Todas</button>
          <button class="chip" data-filter="pendentes" type="button">Pendentes</button>
          <button class="chip" data-filter="pagas" type="button">Pagas</button>
          <button class="chip" data-filter="vencidas" type="button">Vencidas</button>
          <input type="search" id="bill-search" placeholder="Buscar conta..." style="flex:1;min-width:140px;padding:7px 11px;font-size:.84rem" />
        </div>
        <div id="bills-list" class="stack"></div>
        <div class="card">
          <div class="card-head">
            <div><h3>Projeção de Faturas do Cartão</h3><span class="muted tiny">Acompanhe os próximos meses</span></div>
            <button id="btn-new-fc" class="btn-soft" type="button">+ Fatura</button>
          </div>
          <div id="fc-list" class="fc-grid"></div>
        </div>
      </section>

      <section id="view-investments" class="view">
        <div class="card glass inv-hero">
          <div class="card-head">
            <div><span class="eyebrow">Patrimônio & Aportes</span><h2 id="inv-total">R$ 0,00</h2><span id="inv-sub" class="muted tiny"></span></div>
            <button id="btn-new-inv" class="btn-primary" type="button">+ Aporte</button>
          </div>
          <div class="track"><div id="inv-goal-fill" class="fill" style="width:0%"></div></div>
        </div>
        <div class="card"><h3>Distribuição dos Investimentos</h3><div class="chart-box"><canvas id="invChart"></canvas></div></div>
        <div id="inv-list" class="stack"></div>
      </section>

      <section id="view-tools" class="view">
        <div class="card">
          <h3>Importar Planilha (.xlsx)</h3>
          <p class="muted small" style="margin-bottom:10px">Carrega automaticamente contas (GASTOS), faturas do cartão e investimentos (INVESTIMENTOS) sem duplicar.</p>
          <input type="file" id="excel-file" accept=".xlsx" class="full" style="padding:9px;font-size:.84rem" />
          <button id="btn-import" class="btn-primary full" style="margin-top:10px" type="button">Importar Planilha (.xlsx)</button>
          <p id="import-msg" class="small" style="margin-top:8px"></p>
        </div>
        <div class="card">
          <h3>Backup em Excel</h3>
          <p class="muted small" style="margin-bottom:10px">Baixe seus dados em <code>.xlsx</code> com as abas GASTOS e INVESTIMENTOS.</p>
          <button id="btn-export" class="btn-soft full" type="button">Baixar Planilha Atualizada (.xlsx)</button>
        </div>
        <div class="card">
          <h3>Instalar no Celular como App (iOS e Android)</h3>
          <p class="muted small">Não precisa de arquivo <code>.apk</code> nem loja de apps: o site funciona como PWA direto no navegador.<br><br>
          <strong>iPhone / iPad (Safari):</strong> abra o link <code>https://...</code> no <strong>Safari</strong> → toque em <strong>Compartilhar</strong> (seta para cima) → <strong>Adicionar à Tela de Início</strong> → <strong>Adicionar</strong>.<br>
          <strong>Android (Chrome):</strong> abra o link no <strong>Chrome</strong> → toque nos <strong>3 pontinhos (⋮)</strong> → <strong>Instalar aplicativo</strong> (ou <strong>Adicionar à tela inicial</strong>).</p>
          <button id="btn-logout" class="btn-danger full" style="margin-top:14px" type="button">Sair da Conta</button>
        </div>
      </section>
    </main>

    <nav class="bottom-nav">
      <button class="nav-btn active" data-view="dashboard"><svg viewBox="0 0 24 24" width="20" height="20" fill="none" stroke="currentColor" stroke-width="2"><rect x="3" y="3" width="7" height="9" rx="2"/><rect x="14" y="3" width="7" height="5" rx="2"/><rect x="14" y="12" width="7" height="9" rx="2"/><rect x="3" y="16" width="7" height="5" rx="2"/></svg><span>Resumo</span></button>
      <button class="nav-btn" data-view="bills"><svg viewBox="0 0 24 24" width="20" height="20" fill="none" stroke="currentColor" stroke-width="2"><path d="M9 5H7a2 2 0 0 0-2 2v12a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V7a2 2 0 0 0-2-2h-2"/><rect x="9" y="3" width="6" height="4" rx="1"/><path d="M9 14l2 2 4-4"/></svg><span>Contas</span></button>
      <button class="nav-btn" data-view="investments"><svg viewBox="0 0 24 24" width="20" height="20" fill="none" stroke="currentColor" stroke-width="2"><path d="M3 17l6-6 4 4 8-8"/><path d="M17 7h4v4"/></svg><span>Investir</span></button>
      <button class="nav-btn" data-view="tools"><svg viewBox="0 0 24 24" width="20" height="20" fill="none" stroke="currentColor" stroke-width="2"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/></svg><span>Planilha</span></button>
    </nav>
  </div>

  <div id="income-modal" class="modal hidden">
    <div class="modal-card glass">
      <div class="modal-head"><h3>Salário, Renda Extra e Metas</h3><button class="btn-soft close-modal" data-close="income-modal" type="button">✕</button></div>
      <form id="income-form">
        <label>Salário Fixo (R$)<input type="number" id="in-salary" step="0.01" min="0" required /></label>
        <div class="row-2">
          <label>Nome Renda Extra<input type="text" id="in-extra-lbl" placeholder="Ex: 13º, Bônus" /></label>
          <label>Valor Extra (R$)<input type="number" id="in-extra" step="0.01" min="0" value="0" /></label>
        </div>
        <div class="row-2">
          <label>Meta Economia/Mês (R$)<input type="number" id="in-sav-goal" step="0.01" min="0" value="0" /></label>
          <label>Meta Investimentos (R$)<input type="number" id="in-inv-goal" step="0.01" min="0" value="10000" /></label>
        </div>
        <button type="submit" class="btn-primary full">Salvar e Recalcular</button>
      </form>
    </div>
  </div>

  <div id="bill-modal" class="modal hidden">
    <div class="modal-card glass">
      <div class="modal-head"><h3 id="bill-modal-title">Nova Conta</h3><button class="btn-soft close-modal" data-close="bill-modal" type="button">✕</button></div>
      <form id="bill-form">
        <input type="hidden" id="bill-id" />
        <label>Item / Conta<input type="text" id="bill-name" required placeholder="Ex: Cartão de crédito, Claro..." /></label>
        <div class="row-2">
          <label>Valor (R$)<input type="number" id="bill-amount" step="0.01" min="0" required /></label>
          <label>Dia Venc. (1-31)<input type="number" id="bill-due" min="1" max="31" required /></label>
        </div>
        <label>Forma de Pagamento
          <select id="bill-method"><option value="Boleto">Boleto</option><option value="Itaú">Itaú</option><option value="Pix">Pix</option><option value="Cartão de Crédito">Cartão de Crédito</option><option value="Débito Automático">Débito Automático</option><option value="Dinheiro">Dinheiro</option></select>
        </label>
        <label class="chk"><input type="checkbox" id="bill-confirmed" /><span>Confirmado (já está paga)</span></label>
        <label class="chk"><input type="checkbox" id="bill-recurring" checked /><span>Conta fixa (copiar nos próximos meses)</span></label>
        <button type="submit" class="btn-primary full">Salvar Conta</button>
      </form>
    </div>
  </div>

  <div id="fc-modal" class="modal hidden">
    <div class="modal-card glass">
      <div class="modal-head"><h3>Projeção de Fatura do Cartão</h3><button class="btn-soft close-modal" data-close="fc-modal" type="button">✕</button></div>
      <form id="fc-form">
        <div class="row-2"><label>Mês<input type="month" id="fc-month" required /></label><label>Rótulo<input type="text" id="fc-label" required placeholder="Ex: Janeiro" /></label></div>
        <label>Valor Previsto (R$)<input type="number" id="fc-amount" step="0.01" min="0" required /></label>
        <label>Observação<input type="text" id="fc-note" placeholder="Ex: Dia 09/12" /></label>
        <button type="submit" class="btn-primary full">Salvar Fatura</button>
      </form>
    </div>
  </div>

  <div id="inv-modal" class="modal hidden">
    <div class="modal-card glass">
      <div class="modal-head"><h3 id="inv-modal-title">Novo Investimento</h3><button class="btn-soft close-modal" data-close="inv-modal" type="button">✕</button></div>
      <form id="inv-form">
        <input type="hidden" id="inv-id" />
        <label>Mês / Origem<input type="text" id="inv-label" required placeholder="Ex: Dezembro, 13º Salário..." /></label>
        <div class="row-2"><label>Valor (R$)<input type="number" id="inv-amount" step="0.01" min="0.01" required /></label><label>Data<input type="date" id="inv-date" required /></label></div>
        <label>Categoria
          <select id="inv-category"><option value="Reserva">Reserva</option><option value="Renda Fixa / CDB">Renda Fixa / CDB</option><option value="13º / Bônus">13º / Bônus</option><option value="Empréstimo">Empréstimo</option><option value="Ações / FIIs">Ações / FIIs</option><option value="Outros">Outros</option></select>
        </label>
        <label>Observações<input type="text" id="inv-notes" placeholder="Ex: Caixinha Itaú..." /></label>
        <button type="submit" class="btn-primary full">Salvar Investimento</button>
      </form>
    </div>
  </div>

  <script>
    let authMode = "login", state = null, billFilter = "todas";
    let hideValues = localStorage.getItem("hideValues") === "1";
    let salaryChart = null, cardChart = null, invChart = null;
    const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;" }[c]));
    const fmtBRL = (v) => hideValues ? "R$ •••••" : Number(v || 0).toLocaleString("pt-BR", { style: "currency", currency: "BRL" });
    const todayISO = () => new Date().toISOString().slice(0, 10);
    const currentMonthISO = () => new Date().toISOString().slice(0, 7);

    if ("serviceWorker" in navigator) navigator.serviceWorker.register("/sw.js").catch(() => {});

    document.addEventListener("DOMContentLoaded", () => {
      const picker = document.getElementById("month-picker");
      picker.value = currentMonthISO();
      picker.addEventListener("change", loadOverview);
      const masterSel = document.getElementById("master-user-select");
      masterSel.addEventListener("change", loadOverview);
      const eye = document.getElementById("btn-privacy");
      eye.textContent = hideValues ? "🙈" : "👁️";
      eye.onclick = () => { hideValues = !hideValues; localStorage.setItem("hideValues", hideValues ? "1" : "0"); eye.textContent = hideValues ? "🙈" : "👁️"; if (state) renderAll(); };
      setupAuth(); setupNav(); setupFilters(); setupModals(); setupTools(); checkSession();
    });

    async function checkSession() {
      const r = await fetch("/api/auth/me");
      if (r.ok) { showApp(); await loadOverview(); } else { showAuth(); }
    }
    const showAuth = () => { document.getElementById("auth-screen").classList.remove("hidden"); document.getElementById("app-shell").classList.add("hidden"); };
    const showApp = () => { document.getElementById("auth-screen").classList.add("hidden"); document.getElementById("app-shell").classList.remove("hidden"); };

    function setupAuth() {
      const tL = document.getElementById("tab-login"), tR = document.getElementById("tab-register"), btn = document.getElementById("auth-submit"), msg = document.getElementById("auth-msg");
      tL.onclick = () => { authMode = "login"; tL.classList.add("active"); tR.classList.remove("active"); btn.textContent = "Entrar"; msg.textContent = ""; };
      tR.onclick = () => { authMode = "register"; tR.classList.add("active"); tL.classList.remove("active"); btn.textContent = "Criar minha conta"; msg.textContent = ""; };
      document.getElementById("auth-form").onsubmit = async (e) => {
        e.preventDefault(); msg.textContent = "Conectando...";
        const r = await fetch(authMode === "login" ? "/api/auth/login" : "/api/auth/register", {
          method: "POST", headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ email: document.getElementById("auth-email").value.trim(), password: document.getElementById("auth-password").value }),
        });
        const d = await r.json();
        if (!r.ok) { msg.textContent = d.detail || "Falha ao entrar."; return; }
        if (authMode === "register" && d.logged_in === false) { msg.textContent = d.message; return; }
        msg.textContent = ""; showApp(); await loadOverview();
      };
    }

    function setupNav() {
      document.querySelectorAll(".nav-btn").forEach((b) => {
        b.onclick = () => {
          document.querySelectorAll(".nav-btn").forEach((x) => x.classList.remove("active"));
          document.querySelectorAll(".view").forEach((v) => v.classList.remove("active"));
          b.classList.add("active"); document.getElementById(`view-${b.dataset.view}`).classList.add("active");
        };
      });
    }

    function setupFilters() {
      document.querySelectorAll(".chip").forEach((c) => {
        c.onclick = () => { document.querySelectorAll(".chip").forEach((x) => x.classList.remove("active")); c.classList.add("active"); billFilter = c.dataset.filter; if (state) renderBills(); };
      });
      document.getElementById("bill-search").addEventListener("input", () => { if (state) renderBills(); });
    }

    function currentTargetUserQuery() {
      const sel = document.getElementById("master-user-select");
      if (!sel || sel.classList.contains("hidden") || !sel.value) return "";
      return `&target_user_id=${encodeURIComponent(sel.value)}`;
    }

    async function loadOverview() {
      const m = document.getElementById("month-picker").value;
      const r = await fetch(`/api/overview?month=${encodeURIComponent(m)}${currentTargetUserQuery()}`);
      if (r.status === 401) return showAuth();
      state = await r.json();
      document.getElementById("user-email-label").textContent = state.user_email + (state.is_master ? " • ADM Master" : "");

      const sel = document.getElementById("master-user-select");
      if (state.is_master) {
        const prevVal = sel.value;
        sel.classList.remove("hidden");
        sel.innerHTML = `<option value="">Todos os usuários</option>` + (state.known_users || []).map((u) => `<option value="${esc(u.id)}">${esc(u.label)}</option>`).join("");
        if (prevVal) sel.value = prevVal;
      } else {
        sel.classList.add("hidden");
        sel.value = "";
      }
      renderAll();
    }

    function renderAll() { renderDashboard(); renderBills(); renderForecasts(); renderInvestments(); }

    function renderDashboard() {
      const { income, summary, alerts, by_payment_method } = state;
      document.getElementById("alerts-box").innerHTML = alerts.map((a) => `<div class="alert-card ${esc(a.level)}"><span class="dot"></span><div><strong style="font-size:.9rem">${esc(a.title)}</strong><p class="small muted">${hideValues ? "Modo privacidade ativo" : esc(a.detail)}</p></div></div>`).join("");
      document.getElementById("inc-total").textContent = fmtBRL(income.total);
      document.getElementById("inc-salary").textContent = fmtBRL(income.salary);
      document.getElementById("inc-extra-lbl").textContent = income.extra_label;
      document.getElementById("inc-extra").textContent = fmtBRL(income.extra_income);

      const sEl = document.getElementById("kpi-saldo");
      sEl.textContent = fmtBRL(summary.saldo_livre); sEl.className = "kpi-val " + (summary.saldo_livre >= 0 ? "text-green" : "text-red");
      document.getElementById("kpi-contas").textContent = fmtBRL(summary.total_bills);
      document.getElementById("kpi-contas-sub").textContent = `${summary.paid_count}/${summary.total_count} pagas`;
      document.getElementById("kpi-pendente").textContent = fmtBRL(summary.pending_total);
      document.getElementById("kpi-pago-sub").textContent = `Pago: ${fmtBRL(summary.paid_total)}`;
      document.getElementById("kpi-invest").textContent = fmtBRL(summary.total_invested);
      document.getElementById("kpi-inv-sub").textContent = `${summary.inv_goal_pct}% da meta`;
      document.getElementById("paid-pct-lbl").textContent = `${summary.paid_pct}%`;
      document.getElementById("paid-fill").style.width = `${summary.paid_pct}%`;

      if (salaryChart) salaryChart.destroy();
      const hasD = summary.paid_total + summary.pending_total + Math.max(summary.saldo_livre, 0) > 0;
      salaryChart = new Chart(document.getElementById("salaryChart"), {
        type: "doughnut",
        data: { labels: hasD ? ["Pagas", "Falta Pagar", "Saldo Livre"] : ["Sem dados"], datasets: [{ data: hasD ? [summary.paid_total, summary.pending_total, Math.max(summary.saldo_livre, 0)] : [1], backgroundColor: hasD ? ["#10b981", "#f43f5e", "#6366f1"] : ["#1e293b"], borderWidth: 0 }] },
        options: { responsive: true, maintainAspectRatio: false, cutout: "66%", plugins: { legend: { position: "bottom", labels: { color: "#cbd5e1", boxWidth: 12 } } } },
      });

      if (cardChart) cardChart.destroy();
      const fc = state.card_forecasts;
      cardChart = new Chart(document.getElementById("cardChart"), {
        type: "bar",
        data: { labels: fc.length ? fc.map((f) => f.label) : ["Sem projeção"], datasets: [{ label: "Fatura (R$)", data: fc.length ? fc.map((f) => f.amount) : [0], backgroundColor: "#3b82f6", borderRadius: 8 }] },
        options: { responsive: true, maintainAspectRatio: false, plugins: { legend: { display: false } }, scales: { x: { ticks: { color: "#cbd5e1" }, grid: { display: false } }, y: { ticks: { color: "#94a3b8" }, grid: { color: "rgba(148,163,184,.1)" } } } },
      });

      const mBox = document.getElementById("method-bars");
      mBox.innerHTML = !by_payment_method.length ? `<p class="muted small">Nenhuma conta neste mês.</p>` : by_payment_method.map((m) => {
        const pct = summary.total_bills > 0 ? Math.round((m.total / summary.total_bills) * 100) : 0;
        return `<div><div class="bar-meta"><span>${esc(m.method)}</span><strong>${fmtBRL(m.total)} (${pct}%)</strong></div><div class="track"><div class="fill" style="width:${pct}%"></div></div></div>`;
      }).join("");
    }

    function renderBills() {
      const q = document.getElementById("bill-search").value.trim().toLowerCase();
      document.getElementById("bills-sub").textContent = `${state.summary.paid_count}/${state.summary.total_count} pagas • Total ${fmtBRL(state.summary.total_bills)}`;
      const items = state.bills.filter((b) => {
        if (billFilter === "pendentes" && b.confirmed) return false;
        if (billFilter === "pagas" && !b.confirmed) return false;
        if (billFilter === "vencidas" && b.due_status !== "vencido") return false;
        if (q && !b.name.toLowerCase().includes(q) && !b.payment_method.toLowerCase().includes(q)) return false;
        return true;
      });
      const list = document.getElementById("bills-list");
      if (!items.length) { list.innerHTML = `<div class="card muted small">Nenhuma conta encontrada neste filtro.</div>`; return; }
      const badge = { pago: "Confirmado", vencido: "Vencido", hoje: "Vence hoje", proximo: "Em breve", aberto: "Pendente" };
      list.innerHTML = items.map((b) => `
        <div class="bill-item ${b.confirmed ? "is-paid" : ""}">
          <div class="bill-left">
            <button class="chk-btn ${b.confirmed ? "checked" : ""}" onclick="toggleBill('${esc(b.id)}')">${b.confirmed ? "✓" : ""}</button>
            <div><div class="bill-title">${esc(b.name)}</div><div class="tags"><span class="tag ${esc(b.due_status)}">${badge[b.due_status] || "Pendente"}</span><span class="tag">Dia ${b.due_day}</span><span class="tag">${esc(b.payment_method)}</span></div></div>
          </div>
          <div class="bill-right"><strong>${fmtBRL(b.amount)}</strong><div class="btn-group"><button class="icon-btn" onclick="openEditBill('${esc(b.id)}')">Editar</button><button class="icon-btn" onclick="deleteBill('${esc(b.id)}')">✕</button></div></div>
        </div>`).join("");
    }

    function renderForecasts() {
      const g = document.getElementById("fc-list");
      g.innerHTML = !state.card_forecasts.length ? `<p class="muted small">Adicione suas faturas futuras do cartão.</p>` : state.card_forecasts.map((f) => `<div class="fc-card"><button class="fc-del" onclick="deleteForecast('${esc(f.id)}')">✕</button><span class="muted tiny">${esc(f.label)}</span><strong>${fmtBRL(f.amount)}</strong><span class="tiny muted">${esc(f.reference_note || f.month)}</span></div>`).join("");
    }

    function renderInvestments() {
      document.getElementById("inv-total").textContent = fmtBRL(state.summary.total_invested);
      document.getElementById("inv-sub").textContent = `${state.investments.length} lançamentos • ${state.summary.inv_goal_pct}% da meta de ${fmtBRL(state.income.investment_goal)}`;
      document.getElementById("inv-goal-fill").style.width = `${state.summary.inv_goal_pct}%`;
      if (invChart) invChart.destroy();
      const byC = state.investments_by_category, pal = ["#22d3ee", "#6366f1", "#10b981", "#f59e0b", "#ec4899", "#94a3b8"];
      invChart = new Chart(document.getElementById("invChart"), {
        type: "doughnut",
        data: { labels: byC.length ? byC.map((c) => c.category) : ["Sem aportes"], datasets: [{ data: byC.length ? byC.map((c) => c.total) : [1], backgroundColor: byC.length ? byC.map((_, i) => pal[i % pal.length]) : ["#1e293b"], borderWidth: 0 }] },
        options: { responsive: true, maintainAspectRatio: false, cutout: "62%", plugins: { legend: { position: "bottom", labels: { color: "#cbd5e1", boxWidth: 12 } } } },
      });
      const list = document.getElementById("inv-list");
      list.innerHTML = !state.investments.length ? `<div class="card muted small">Nenhum investimento cadastrado ainda.</div>` : state.investments.map((i) => `<div class="bill-item"><div class="bill-left"><div><div class="bill-title">${esc(i.label)}</div><div class="tags"><span class="tag">${esc(i.category)}</span><span class="tag">${esc(i.invested_date.split("-").reverse().join("/"))}</span></div></div></div><div class="bill-right"><strong class="text-cyan">${fmtBRL(i.amount)}</strong><div class="btn-group"><button class="icon-btn" onclick="openEditInv('${esc(i.id)}')">Editar</button><button class="icon-btn" onclick="deleteInv('${esc(i.id)}')">✕</button></div></div></div>`).join("");
    }

    function setupModals() {
      document.querySelectorAll(".close-modal").forEach((b) => { b.onclick = () => document.getElementById(b.dataset.close).classList.add("hidden"); });
      document.getElementById("btn-edit-income").onclick = () => {
        document.getElementById("in-salary").value = state?.income.salary || "";
        document.getElementById("in-extra-lbl").value = state?.income.extra_label || "Renda Extra";
        document.getElementById("in-extra").value = state?.income.extra_income || 0;
        document.getElementById("in-sav-goal").value = state?.income.savings_goal || 0;
        document.getElementById("in-inv-goal").value = state?.income.investment_goal || 10000;
        document.getElementById("income-modal").classList.remove("hidden");
      };
      document.getElementById("income-form").onsubmit = async (e) => {
        e.preventDefault();
        const r = await fetch("/api/income", { method: "PUT", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ month: document.getElementById("month-picker").value, salary: parseFloat(document.getElementById("in-salary").value || 0), extra_label: document.getElementById("in-extra-lbl").value || "Renda Extra", extra_income: parseFloat(document.getElementById("in-extra").value || 0), savings_goal: parseFloat(document.getElementById("in-sav-goal").value || 0), investment_goal: parseFloat(document.getElementById("in-inv-goal").value || 10000) }) });
        if (r.ok) { document.getElementById("income-modal").classList.add("hidden"); await loadOverview(); }
      };
      document.getElementById("btn-new-bill").onclick = () => {
        document.getElementById("bill-modal-title").textContent = "Nova Conta"; document.getElementById("bill-id").value = ""; document.getElementById("bill-name").value = "";
        document.getElementById("bill-amount").value = ""; document.getElementById("bill-due").value = "10"; document.getElementById("bill-method").value = "Boleto";
        document.getElementById("bill-confirmed").checked = false; document.getElementById("bill-recurring").checked = true; document.getElementById("bill-modal").classList.remove("hidden");
      };
      document.getElementById("bill-form").onsubmit = async (e) => {
        e.preventDefault(); const id = document.getElementById("bill-id").value;
        const r = await fetch(id ? `/api/bills/${id}` : "/api/bills", { method: id ? "PUT" : "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ month: document.getElementById("month-picker").value, name: document.getElementById("bill-name").value, amount: parseFloat(document.getElementById("bill-amount").value), due_day: parseInt(document.getElementById("bill-due").value, 10), payment_method: document.getElementById("bill-method").value, confirmed: document.getElementById("bill-confirmed").checked, is_recurring: document.getElementById("bill-recurring").checked }) });
        if (r.ok) { document.getElementById("bill-modal").classList.add("hidden"); await loadOverview(); }
      };
      document.getElementById("btn-copy-prev").onclick = async () => {
        const r = await fetch(`/api/bills/copy-previous?month=${encodeURIComponent(document.getElementById("month-picker").value)}`, { method: "POST" });
        const d = await r.json(); if (!r.ok) return alert(d.detail || "Sem contas fixas no mês anterior."); await loadOverview();
      };
      document.getElementById("btn-new-fc").onclick = () => {
        document.getElementById("fc-month").value = document.getElementById("month-picker").value; document.getElementById("fc-label").value = ""; document.getElementById("fc-amount").value = ""; document.getElementById("fc-note").value = ""; document.getElementById("fc-modal").classList.remove("hidden");
      };
      document.getElementById("fc-form").onsubmit = async (e) => {
        e.preventDefault();
        const r = await fetch("/api/card-forecasts", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ month: document.getElementById("fc-month").value, label: document.getElementById("fc-label").value, amount: parseFloat(document.getElementById("fc-amount").value), reference_note: document.getElementById("fc-note").value }) });
        if (r.ok) { document.getElementById("fc-modal").classList.add("hidden"); await loadOverview(); }
      };
      document.getElementById("btn-new-inv").onclick = () => {
        document.getElementById("inv-modal-title").textContent = "Novo Investimento"; document.getElementById("inv-id").value = ""; document.getElementById("inv-label").value = "";
        document.getElementById("inv-amount").value = ""; document.getElementById("inv-date").value = todayISO(); document.getElementById("inv-category").value = "Reserva"; document.getElementById("inv-notes").value = ""; document.getElementById("inv-modal").classList.remove("hidden");
      };
      document.getElementById("inv-form").onsubmit = async (e) => {
        e.preventDefault(); const id = document.getElementById("inv-id").value;
        const r = await fetch(id ? `/api/investments/${id}` : "/api/investments", { method: id ? "PUT" : "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ label: document.getElementById("inv-label").value, amount: parseFloat(document.getElementById("inv-amount").value), invested_date: document.getElementById("inv-date").value, category: document.getElementById("inv-category").value, notes: document.getElementById("inv-notes").value }) });
        if (r.ok) { document.getElementById("inv-modal").classList.add("hidden"); await loadOverview(); }
      };
    }

    window.toggleBill = async (id) => { const r = await fetch(`/api/bills/${id}/toggle`, { method: "PATCH" }); if (r.ok) await loadOverview(); };
    window.openEditBill = (id) => {
      const b = state.bills.find((x) => x.id === id); if (!b) return;
      document.getElementById("bill-modal-title").textContent = "Editar Conta"; document.getElementById("bill-id").value = b.id; document.getElementById("bill-name").value = b.name;
      document.getElementById("bill-amount").value = b.amount; document.getElementById("bill-due").value = b.due_day; document.getElementById("bill-method").value = b.payment_method;
      document.getElementById("bill-confirmed").checked = !!b.confirmed; document.getElementById("bill-recurring").checked = !!b.is_recurring; document.getElementById("bill-modal").classList.remove("hidden");
    };
    window.deleteBill = async (id) => { if (!confirm("Excluir esta conta?")) return; const r = await fetch(`/api/bills/${id}`, { method: "DELETE" }); if (r.ok) await loadOverview(); };
    window.deleteForecast = async (id) => { const r = await fetch(`/api/card-forecasts/${id}`, { method: "DELETE" }); if (r.ok) await loadOverview(); };
    window.openEditInv = (id) => {
      const i = state.investments.find((x) => x.id === id); if (!i) return;
      document.getElementById("inv-modal-title").textContent = "Editar Investimento"; document.getElementById("inv-id").value = i.id; document.getElementById("inv-label").value = i.label;
      document.getElementById("inv-amount").value = i.amount; document.getElementById("inv-date").value = i.invested_date; document.getElementById("inv-category").value = i.category;
      document.getElementById("inv-notes").value = i.notes || ""; document.getElementById("inv-modal").classList.remove("hidden");
    };
    window.deleteInv = async (id) => { if (!confirm("Remover este investimento?")) return; const r = await fetch(`/api/investments/${id}`, { method: "DELETE" }); if (r.ok) await loadOverview(); };

    function setupTools() {
      document.getElementById("btn-import").onclick = async () => {
        const fi = document.getElementById("excel-file"), msg = document.getElementById("import-msg");
        if (!fi.files.length) { msg.textContent = "Selecione a planilha .xlsx primeiro."; return; }
        msg.textContent = "Importando..."; const fd = new FormData(); fd.append("file", fi.files[0]);
        const r = await fetch(`/api/import-excel?month=${encodeURIComponent(document.getElementById("month-picker").value)}`, { method: "POST", body: fd });
        const d = await r.json(); if (!r.ok) { msg.textContent = d.detail || "Erro ao importar."; return; }
        msg.textContent = `Pronto! ${d.imported_bills} contas, ${d.imported_forecasts} faturas e ${d.imported_investments} investimentos importados.`; await loadOverview();
      };
      document.getElementById("btn-export").onclick = () => { window.location.href = `/api/export-excel?month=${encodeURIComponent(document.getElementById("month-picker").value)}${currentTargetUserQuery()}`; };
      document.getElementById("btn-logout").onclick = async () => { await fetch("/api/auth/logout", { method: "POST" }); showAuth(); };
    }
  </script>
</body>
</html>
```[cite: 4]

---

## 5. Arquivos de configuração (`requirements.txt`, `render.yaml`, `.env.example`, `.gitignore`, `.vscode/launch.json`)

**`requirements.txt`**
```text
fastapi
uvicorn[standard]
python-multipart
supabase>=2.15.0
python-dotenv
openpyxl