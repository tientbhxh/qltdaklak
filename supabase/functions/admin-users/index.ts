import "jsr:@supabase/functions-js/edge-runtime.d.ts";
import { createClient } from "jsr:@supabase/supabase-js@2";

const corsHeaders = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Headers": "authorization, x-client-info, apikey, content-type",
  "Access-Control-Allow-Methods": "POST, OPTIONS",
};

function jsonResponse(body: unknown, status = 200) {
  return new Response(JSON.stringify(body), {
    status,
    headers: { ...corsHeaders, "Content-Type": "application/json" },
  });
}

function usernameToEmail(username: string): string {
  return `${username.trim().toLowerCase()}@qltdaklak.internal`;
}

Deno.serve(async (req: Request) => {
  if (req.method === "OPTIONS") {
    return new Response("ok", { status: 200, headers: corsHeaders });
  }
  if (req.method !== "POST") {
    return jsonResponse({ error: "Method not allowed" }, 405);
  }

  try {
    const supabaseUrl = Deno.env.get("SUPABASE_URL") ?? "";
    const serviceKey = Deno.env.get("SUPABASE_SERVICE_ROLE_KEY") ?? "";
    if (!supabaseUrl || !serviceKey) {
      return jsonResponse({ error: "Missing Supabase service configuration" }, 500);
    }

    const authHeader = req.headers.get("Authorization") ?? "";
    const token = authHeader.replace(/^Bearer\s+/i, "").trim();
    if (!token) {
      return jsonResponse({ error: "Thiếu phiên đăng nhập hợp lệ." }, 401);
    }

    const adminClient = createClient(supabaseUrl, serviceKey, {
      auth: { autoRefreshToken: false, persistSession: false },
    });

    const { data: callerAuth, error: callerAuthErr } = await adminClient.auth.getUser(token);
    if (callerAuthErr || !callerAuth?.user) {
      return jsonResponse({ error: "Phiên đăng nhập hết hạn hoặc không hợp lệ." }, 401);
    }

    const callerId = callerAuth.user.id;
    const { data: callerProfile, error: callerProfErr } = await adminClient
      .from("core_profiles")
      .select("id, username, role, is_active")
      .eq("id", callerId)
      .maybeSingle();

    if (
      callerProfErr ||
      !callerProfile ||
      callerProfile.role !== "admin" ||
      !callerProfile.is_active
    ) {
      return jsonResponse({ error: "Chỉ Admin đang hoạt động mới có quyền quản trị tài khoản." }, 403);
    }

    const body = (await req.json()) as Record<string, unknown>;
    const action = String(body.action ?? "");

    if (action === "create") {
      const username = String(body.username ?? "").trim();
      const fullName = String(body.fullName ?? "").trim() || username;
      const role = String(body.role ?? "specialist");
      const password = String(body.password ?? "");

      if (!username || !/^[a-zA-Z0-9._-]{2,40}$/.test(username)) {
        return jsonResponse({
          error: "Username chỉ gồm chữ, số, dấu chấm, gạch dưới hoặc gạch ngang (tối thiểu 2 ký tự).",
        }, 400);
      }
      if (!["admin", "leader", "specialist"].includes(role)) {
        return jsonResponse({ error: "Vai trò không hợp lệ." }, 400);
      }
      if (password.length < 6) {
        return jsonResponse({ error: "Mật khẩu ban đầu tối thiểu 6 ký tự." }, 400);
      }

      const { data: existing } = await adminClient
        .from("core_profiles")
        .select("id")
        .ilike("username", username)
        .maybeSingle();
      if (existing) {
        return jsonResponse({ error: `Username "${username}" đã tồn tại.` }, 409);
      }

      const created = await adminClient.auth.admin.createUser({
        email: usernameToEmail(username),
        password,
        email_confirm: true,
        app_metadata: { role, username },
        user_metadata: { full_name: fullName },
      });
      if (created.error || !created.data.user) {
        return jsonResponse({
          error: created.error?.message ?? "Không tạo được tài khoản trên Supabase Auth.",
        }, 400);
      }

      const newUid = created.data.user.id;
      const { error: profErr } = await adminClient.from("core_profiles").insert({
        id: newUid,
        username,
        full_name: fullName,
        role,
        must_change_password: true,
        is_active: true,
      });
      if (profErr) {
        await adminClient.auth.admin.deleteUser(newUid);
        return jsonResponse({ error: profErr.message }, 500);
      }

      return jsonResponse({
        ok: true,
        profile: {
          id: newUid,
          username,
          fullName,
          role,
          mustChangePassword: true,
          isActive: true,
        },
      });
    }

    if (action === "reset_password") {
      const userId = String(body.userId ?? "");
      const newPassword = String(body.newPassword ?? "");
      if (!userId || newPassword.length < 6) {
        return jsonResponse({ error: "Mật khẩu mới tối thiểu 6 ký tự." }, 400);
      }

      const upd = await adminClient.auth.admin.updateUserById(userId, { password: newPassword });
      if (upd.error) {
        return jsonResponse({ error: upd.error.message }, 400);
      }
      await adminClient
        .from("core_profiles")
        .update({ must_change_password: true, updated_at: new Date().toISOString() })
        .eq("id", userId);

      return jsonResponse({ ok: true });
    }

    if (action === "toggle_active") {
      const userId = String(body.userId ?? "");
      const { data: target } = await adminClient
        .from("core_profiles")
        .select("id, username, role, is_active")
        .eq("id", userId)
        .maybeSingle();
      if (!target) {
        return jsonResponse({ error: "Không tìm thấy tài khoản." }, 404);
      }
      if (target.id === callerId || target.username.toLowerCase() === "admin") {
        return jsonResponse({ error: "Không thể khóa tài khoản Admin mặc định hoặc chính bạn." }, 400);
      }

      const nextActive = !target.is_active;
      const upd = await adminClient.auth.admin.updateUserById(userId, {
        ban_duration: nextActive ? "none" : "876000h",
      });
      if (upd.error) {
        return jsonResponse({ error: upd.error.message }, 400);
      }
      await adminClient
        .from("core_profiles")
        .update({ is_active: nextActive, updated_at: new Date().toISOString() })
        .eq("id", userId);

      return jsonResponse({ ok: true, isActive: nextActive });
    }

    if (action === "update_role") {
      const userId = String(body.userId ?? "");
      const newRole = String(body.newRole ?? "");
      if (!["admin", "leader", "specialist"].includes(newRole)) {
        return jsonResponse({ error: "Vai trò không hợp lệ." }, 400);
      }
      const { data: target } = await adminClient
        .from("core_profiles")
        .select("id, username, role")
        .eq("id", userId)
        .maybeSingle();
      if (!target) {
        return jsonResponse({ error: "Không tìm thấy tài khoản." }, 404);
      }
      if (target.id === callerId || target.username.toLowerCase() === "admin") {
        return jsonResponse({
          error: "Không thể thay đổi vai trò của tài khoản admin mặc định hoặc chính bạn.",
        }, 400);
      }

      const upd = await adminClient.auth.admin.updateUserById(userId, {
        app_metadata: { role: newRole, username: target.username },
      });
      if (upd.error) {
        return jsonResponse({ error: upd.error.message }, 400);
      }
      await adminClient
        .from("core_profiles")
        .update({ role: newRole, updated_at: new Date().toISOString() })
        .eq("id", userId);

      return jsonResponse({ ok: true });
    }

    if (action === "delete") {
      const userId = String(body.userId ?? "");
      const { data: target } = await adminClient
        .from("core_profiles")
        .select("id, username, role")
        .eq("id", userId)
        .maybeSingle();
      if (!target) {
        return jsonResponse({ error: "Không tìm thấy tài khoản." }, 404);
      }
      if (
        target.role === "admin" ||
        target.username.toLowerCase() === "admin" ||
        target.id === callerId
      ) {
        return jsonResponse({ error: "Không thể xóa tài khoản Admin." }, 400);
      }

      const del = await adminClient.auth.admin.deleteUser(userId);
      if (del.error) {
        return jsonResponse({ error: del.error.message }, 400);
      }

      return jsonResponse({ ok: true });
    }

    return jsonResponse({ error: `Hành động không hợp lệ: ${action}` }, 400);
  } catch (err) {
    return jsonResponse({ error: err instanceof Error ? err.message : String(err) }, 500);
  }
});
